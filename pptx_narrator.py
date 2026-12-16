                      
"""Turn a PowerPoint deck into narrated video.

Pipeline:
  1. Extract slide text, tables, chart labels, SmartArt text, and speaker notes.
  2. Rewrite each slide for spoken delivery with OpenRouter or Ollama.
  3. Generate one audio track per slide with an OpenAI-compatible TTS API or Piper.
  4. Render the original slides and combine them with their audio into an MP4.

The hosted and local backends can be selected independently. See README.md.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import textwrap
import wave
from pathlib import Path
from typing import Any, Iterable
from xml.etree import ElementTree as ET

import requests
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn

DEFAULT_REWRITE_INSTRUCTIONS = """You are preparing narration for a presentation.
Rewrite the supplied slide content as clear, natural spoken language for text-to-speech.
Write all narration in {language}. Keep technical terms and proper names as written when appropriate.

Rules:
- Preserve every material fact, number, name, qualification, relationship, and conclusion.
- Do not add facts, examples, opinions, or claims that are absent from the source.
- Keep the order and logic of the slide. Make lists and tables understandable when spoken.
- Expand ambiguous abbreviations only when the source makes their meaning clear.
- Read symbols, dates, units, percentages, and formulas in a natural spoken form.
- Remove layout-only Markdown syntax, but retain the information it represents.
- Do not say "on this slide" or describe visual elements that have no text.
- Use short paragraphs and sentences. Avoid headings unless they help the listener.
- If the source contains speaker notes, use them as context but do not contradict slide text.
- Return only the narration text. Do not include an explanation or a preamble.
"""


def rewrite_instructions(language: str) -> str:
    return DEFAULT_REWRITE_INSTRUCTIONS.format(language=language)


def log(message: str) -> None:
    print(message, flush=True)


def load_env_file(path: Path | None) -> None:
    """Load KEY=VALUE pairs without requiring python-dotenv."""
    if not path:
        return
    if not path.exists():
        raise FileNotFoundError(f"Environment file not found: {path}")
    for raw in path.read_text(encoding="utf-8").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        os.environ.setdefault(key, value)


def clean_text(value: str | None) -> str:
    if value is None:
        return ""
    return value.replace("\x0b", "\n").replace("\x0c", "\n").strip()


def markdown_escape_table_cell(text: str) -> str:
    return clean_text(text).replace("|", "\\|").replace("\n", "<br>")


def _run_text(run: Any) -> str:
    text = run.text or ""
    if not text:
        return ""

    font = run.font
                                                                       
    if getattr(font, "bold", None) is True:
        text = f"**{text}**"
    if getattr(font, "italic", None) is True:
        text = f"*{text}*"
    if getattr(font, "underline", None) is True:
        text = f"<u>{text}</u>"
    try:
        if getattr(font, "strike", None):
            text = f"~~{text}~~"
    except Exception:
        pass
    try:
        if getattr(font, "superscript", None):
            text = f"<sup>{text}</sup>"
        elif getattr(font, "subscript", None):
            text = f"<sub>{text}</sub>"
    except Exception:
        pass

    try:
        hyperlink = run.hyperlink.address
        if hyperlink:
            text = f"[{text}]({hyperlink})"
    except Exception:
        pass
    return text


def _paragraph_is_bullet(paragraph: Any) -> bool:
    try:
        p_pr = paragraph._p.pPr
        if p_pr is not None:
            if p_pr.find(qn("a:buChar")) is not None or p_pr.find(qn("a:buAutoNum")) is not None:
                return True
            if p_pr.find(qn("a:buNone")) is not None:
                return False
                                                                               
        lvl = getattr(paragraph, "level", 0) or 0
        return lvl > 0
    except Exception:
        return False


def _color_metadata(font: Any) -> dict[str, Any] | None:
    try:
        color = font.color
        if color is None:
            return None
        result: dict[str, Any] = {}
        if color.type is not None:
            result["type"] = str(color.type)
        try:
            if color.rgb is not None:
                result["rgb"] = str(color.rgb)
        except Exception:
            pass
        try:
            if color.theme_color is not None:
                result["theme_color"] = str(color.theme_color)
        except Exception:
            pass
        return result or None
    except Exception:
        return None


def describe_text_frame(text_frame: Any) -> list[dict[str, Any]]:
    """Return run-level style metadata so unsupported Markdown styling is not lost in JSON."""
    paragraphs: list[dict[str, Any]] = []
    for paragraph in text_frame.paragraphs:
        run_items: list[dict[str, Any]] = []
        for run in paragraph.runs:
            font = run.font
            item: dict[str, Any] = {
                "text": run.text,
                "bold": font.bold,
                "italic": font.italic,
                "underline": font.underline,
                "font_name": font.name,
                "font_size_pt": round(font.size.pt, 2) if font.size else None,
                "color": _color_metadata(font),
            }
            for attr in ("strike", "superscript", "subscript"):
                try:
                    item[attr] = getattr(font, attr)
                except Exception:
                    pass
            try:
                item["hyperlink"] = run.hyperlink.address or None
            except Exception:
                item["hyperlink"] = None
            run_items.append(item)
        alignment = getattr(paragraph, "alignment", None)
        paragraphs.append({
            "text": clean_text(paragraph.text),
            "level": getattr(paragraph, "level", 0),
            "bullet": _paragraph_is_bullet(paragraph),
            "alignment": str(alignment) if alignment is not None else None,
            "runs": run_items,
        })
    return paragraphs


def extract_text_frame(text_frame: Any) -> str:
    rendered: list[str] = []
    for paragraph in text_frame.paragraphs:
        pieces = [_run_text(run) for run in paragraph.runs]
        text = "".join(pieces).strip()
        if not text:
            continue
        if _paragraph_is_bullet(paragraph):
            level = getattr(paragraph, "level", 0) or 0
            text = f"{'  ' * level}- {text}"
        rendered.append(text)
    return "\n".join(rendered).strip()


def _placeholder_label(shape: Any) -> str | None:
    try:
        if shape.is_placeholder:
            ptype = shape.placeholder_format.type
                                                                                 
            if "TITLE" in str(ptype) or "CENTER_TITLE" in str(ptype):
                return "title"
    except Exception:
        pass
    return None


def extract_table(shape: Any) -> tuple[str, dict[str, Any]]:
    table = shape.table
    rows: list[list[str]] = []
    raw_rows: list[list[str]] = []
    for row in table.rows:
        cells: list[str] = []
        raw: list[str] = []
        for cell in row.cells:
            cell_text = extract_text_frame(cell.text_frame)
            if not cell_text:
                cell_text = clean_text(cell.text)
            raw.append(cell_text)
            cells.append(markdown_escape_table_cell(cell_text))
        rows.append(cells)
        raw_rows.append(raw)
    if not rows:
        return "", {"rows": []}
    width = max(len(row) for row in rows)
    rows = [row + [""] * (width - len(row)) for row in rows]
    lines = ["| " + " | ".join(rows[0]) + " |", "| " + " | ".join(["---"] * width) + " |"]
    for row in rows[1:]:
        lines.append("| " + " | ".join(row) + " |")
    return "\n".join(lines), {"rows": raw_rows}


def _chart_category_labels(chart: Any) -> list[str]:
    try:
        cats = chart.plots[0].categories
        labels: list[str] = []
        for item in cats:
            label = getattr(item, "label", None)
            labels.append(str(label if label is not None else item))
        return labels
    except Exception:
        return []


def extract_chart(shape: Any) -> tuple[str, dict[str, Any]]:
    chart = shape.chart
    title = ""
    try:
        if chart.has_title:
            title = clean_text(chart.chart_title.text_frame.text)
    except Exception:
        pass

    series_data: list[dict[str, Any]] = []
    for series in chart.series:
        try:
            name = str(series.name or f"Series {len(series_data) + 1}")
        except Exception:
            name = f"Series {len(series_data) + 1}"
        try:
            values = [None if v is None else float(v) for v in series.values]
        except Exception:
            values = []
        series_data.append({"name": name, "values": values})

    categories = _chart_category_labels(chart)
    lines: list[str] = []
    if title:
        lines.append(f"**Chart: {title}**")
    if series_data:
        width = max([len(categories)] + [len(s["values"]) for s in series_data])
        headers = categories[:width] if categories else [f"Item {i + 1}" for i in range(width)]
        if len(headers) < width:
            headers += [f"Item {i + 1}" for i in range(len(headers), width)]
        lines.append("| Series | " + " | ".join(markdown_escape_table_cell(x) for x in headers) + " |")
        lines.append("| --- | " + " | ".join(["---"] * width) + " |")
        for series in series_data:
            values = ["" if v is None else str(v) for v in series["values"]]
            values += [""] * (width - len(values))
            lines.append("| " + markdown_escape_table_cell(series["name"]) + " | " + " | ".join(values[:width]) + " |")
    return "\n".join(lines), {"title": title, "categories": categories, "series": series_data}


def extract_shape(shape: Any) -> list[dict[str, Any]]:
    """Extract a shape and recurse through groups in their XML order."""
    name = getattr(shape, "name", "")
    shape_type = str(getattr(shape, "shape_type", "unknown"))
    results: list[dict[str, Any]] = []

                                                      
    if getattr(shape, "shape_type", None) == MSO_SHAPE_TYPE.GROUP:
        children: list[dict[str, Any]] = []
        for child in shape.shapes:
            children.extend(extract_shape(child))
        results.append({"name": name, "type": shape_type, "kind": "group", "children": children})
        return results

    try:
        if getattr(shape, "has_table", False):
            md, data = extract_table(shape)
            if md:
                results.append({"name": name, "type": shape_type, "kind": "table", "markdown": md, "data": data})
            return results
    except Exception:
        pass

    try:
        if getattr(shape, "has_chart", False):
            md, data = extract_chart(shape)
            if md:
                results.append({"name": name, "type": shape_type, "kind": "chart", "markdown": md, "data": data})
            return results
    except Exception as exc:
        results.append({"name": name, "type": shape_type, "kind": "chart_error", "error": str(exc)})

    try:
        if getattr(shape, "has_text_frame", False):
            md = extract_text_frame(shape.text_frame)
            if md:
                results.append({
                    "name": name,
                    "type": shape_type,
                    "kind": "text",
                    "role": _placeholder_label(shape),
                    "markdown": md,
                    "text": clean_text(shape.text_frame.text),
                    "paragraphs": describe_text_frame(shape.text_frame),
                })
                return results
    except Exception:
        pass

                                                                            
    try:
        descr = getattr(shape, "alternative_text", None)
        if descr and str(descr).strip():
            results.append({"name": name, "type": shape_type, "kind": "alt_text", "markdown": str(descr).strip()})
    except Exception:
        pass
    return results


def _related_diagram_text(slide: Any) -> list[str]:
    """Read text stored in related SmartArt diagram parts when present."""
    ns_a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    found: list[str] = []
    seen: set[str] = set()
    try:
        relationships = list(slide.part.rels.values())
    except Exception:
        return found
    for rel in relationships:
        if "diagram" not in getattr(rel, "reltype", "").lower():
            continue
        try:
            root = ET.fromstring(rel.target_part.blob)
            for node in root.iter(f"{{{ns_a}}}t"):
                value = (node.text or "").strip()
                if value and value not in seen:
                    seen.add(value)
                    found.append(value)
        except Exception:
            continue
    return found


def extract_notes(slide: Any) -> str:
    try:
        if not slide.has_notes_slide:
            return ""
        frame = slide.notes_slide.notes_text_frame
        text = clean_text(frame.text)
                                                                                  
        return text
    except Exception:
        return ""


def _flatten_shape_records(records: Iterable[dict[str, Any]]) -> Iterable[dict[str, Any]]:
    for record in records:
        if record.get("kind") == "group":
            yield from _flatten_shape_records(record.get("children", []))
        else:
            yield record


def extract_presentation(pptx_path: Path, include_notes: bool = True) -> list[dict[str, Any]]:
    presentation = Presentation(str(pptx_path))
    slides: list[dict[str, Any]] = []
    for index, slide in enumerate(presentation.slides, start=1):
        shape_records: list[dict[str, Any]] = []
        markdown_blocks: list[str] = []
        for shape in slide.shapes:
            records = extract_shape(shape)
            shape_records.extend(records)
            for record in _flatten_shape_records(records):
                md = record.get("markdown", "")
                if md:
                    if record.get("role") == "title":
                        markdown_blocks.append(f"### {md}")
                    else:
                        markdown_blocks.append(md)

        diagram_text = _related_diagram_text(slide)
        if diagram_text:
            diagram_md = "\n".join(f"- {item}" for item in diagram_text)
            markdown_blocks.append("**Diagram text**\n\n" + diagram_md)
            shape_records.append({"kind": "diagram_text", "text": diagram_text, "markdown": diagram_md})

        notes = extract_notes(slide) if include_notes else ""
        if notes:
            markdown_blocks.append("**Speaker notes**\n\n" + notes)

        slide_md = "\n\n".join(block for block in markdown_blocks if block.strip()).strip()
        slides.append({
            "slide_number": index,
            "hidden": bool(getattr(slide, "_element", None) is not None and slide._element.get("show") == "0"),
            "shapes": shape_records,
            "speaker_notes": notes,
            "markdown": slide_md,
        })
    return slides


def openrouter_rewrite(text: str, args: argparse.Namespace) -> str:
    api_key = os.getenv("OPENROUTER_API_KEY", "").strip()
    if not api_key:
        raise RuntimeError("OPENROUTER_API_KEY is not set. Add it to the environment or .env file.")
    url = os.getenv("OPENROUTER_BASE_URL", "https://openrouter.ai/api/v1").rstrip("/") + "/chat/completions"
    model = args.openrouter_model or os.getenv("OPENROUTER_MODEL", "openai/gpt-4o-mini")
    headers = {"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"}
    referer = os.getenv("OPENROUTER_SITE_URL")
    title = os.getenv("OPENROUTER_APP_NAME", "PowerPoint Narrator")
    if referer:
        headers["HTTP-Referer"] = referer
    if title:
        headers["X-Title"] = title
    body = {
        "model": model,
        "temperature": args.temperature,
        "messages": [
            {"role": "system", "content": rewrite_instructions(args.language)},
            {"role": "user", "content": text},
        ],
    }
    response = requests.post(url, headers=headers, json=body, timeout=args.api_timeout)
    response.raise_for_status()
    data = response.json()
    content = data["choices"][0]["message"]["content"]
    if isinstance(content, list):
        content = "\n".join(str(item.get("text", "")) for item in content if isinstance(item, dict))
    return str(content).strip()


def ollama_rewrite(text: str, args: argparse.Namespace) -> str:
    base = (args.ollama_url or os.getenv("OLLAMA_BASE_URL", "http://localhost:11434")).rstrip("/")
    model = args.ollama_model or os.getenv("OLLAMA_MODEL", "qwen2.5:3b")
    response = requests.post(
        base + "/api/chat",
        json={
            "model": model,
            "stream": False,
            "messages": [
                {"role": "system", "content": rewrite_instructions(args.language)},
                {"role": "user", "content": text},
            ],
            "options": {"temperature": args.temperature},
        },
        timeout=args.api_timeout,
    )
    response.raise_for_status()
    return str(response.json().get("message", {}).get("content", "")).strip()


def split_for_tts(text: str, max_chars: int) -> list[str]:
    text = text.strip()
    if len(text) <= max_chars:
        return [text] if text else []
                                                                               
    paragraphs = re.split(r"\n\s*\n", text)
    chunks: list[str] = []
    current = ""
    for paragraph in paragraphs:
        paragraph = paragraph.strip()
        if not paragraph:
            continue
        units = re.split(r"(?<=[.!?])\s+", paragraph)
        for unit in units:
            if len(unit) > max_chars:
                if current:
                    chunks.append(current.strip())
                    current = ""
                chunks.extend(textwrap.wrap(unit, width=max_chars, break_long_words=True, break_on_hyphens=False))
                continue
            candidate = (current + " " + unit).strip()
            if len(candidate) > max_chars and current:
                chunks.append(current.strip())
                current = unit
            else:
                current = candidate
        if current:
            chunks.append(current.strip())
            current = ""
    return [chunk for chunk in chunks if chunk]


def api_tts(text: str, output_path: Path, args: argparse.Namespace) -> None:
    api_key = (args.tts_api_key or os.getenv("TTS_API_KEY") or os.getenv("OPENROUTER_API_KEY") or os.getenv("OPENAI_API_KEY") or "").strip()
    if not api_key:
        raise RuntimeError("TTS_API_KEY, OPENROUTER_API_KEY, or OPENAI_API_KEY is not set.")
    base = (args.tts_base_url or os.getenv("TTS_BASE_URL", "https://openrouter.ai/api/v1")).rstrip("/")
    endpoint = args.tts_url or os.getenv("TTS_API_URL") or (base + "/audio/speech")
    model = args.tts_model or os.getenv("TTS_MODEL", "qwen/qwen3-tts-1.7b")
    voice = args.tts_voice or os.getenv("TTS_VOICE", "ryan")
    audio_format = args.tts_format or os.getenv("TTS_FORMAT", "mp3")
    response = requests.post(
        endpoint,
        headers={"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"},
        json={"model": model, "voice": voice, "input": text, "response_format": audio_format},
        timeout=args.tts_timeout,
    )
    response.raise_for_status()
    output_path.write_bytes(response.content)


def piper_tts(text: str, output_path: Path, args: argparse.Namespace) -> None:
    piper = args.piper_executable or os.getenv("PIPER_EXECUTABLE", "piper")
    model = args.piper_model or os.getenv("PIPER_MODEL", "")
    if not model:
        raise RuntimeError("Set --piper-model or PIPER_MODEL to a Piper .onnx voice model.")
    if not shutil.which(piper) and not Path(piper).exists():
        raise RuntimeError(f"Piper executable not found: {piper}")
    command = [piper, "--model", model, "--output_file", str(output_path)]
    completed = subprocess.run(command, input=text, text=True, capture_output=True)
    if completed.returncode != 0:
        raise RuntimeError(f"Piper failed: {completed.stderr.strip() or completed.stdout.strip()}")
    if not output_path.exists() or output_path.stat().st_size == 0:
        raise RuntimeError("Piper did not create an audio file.")


def locate_ffmpeg() -> str:
    exe = shutil.which("ffmpeg")
    if not exe:
        raise RuntimeError("ffmpeg was not found on PATH. Install ffmpeg to create the MP4 video.")
    return exe


def combine_audio_chunks(chunks: list[Path], destination: Path, ffmpeg: str) -> None:
    if len(chunks) == 1:
        shutil.move(str(chunks[0]), str(destination))
        return
    if all(path.suffix.lower() == ".wav" for path in chunks):
        with wave.open(str(chunks[0]), "rb") as first:
            params = first.getparams()
            frames = [first.readframes(first.getnframes())]
        for path in chunks[1:]:
            with wave.open(str(path), "rb") as wav_file:
                if wav_file.getparams()[:4] != params[:4]:
                    raise RuntimeError("Piper returned WAV chunks with incompatible audio formats.")
                frames.append(wav_file.readframes(wav_file.getnframes()))
        with wave.open(str(destination), "wb") as out:
            out.setparams(params)
            for part in frames:
                out.writeframes(part)
        return

    file_list = destination.parent / (destination.stem + "_concat.txt")
    file_list.write_text("".join("file '" + str(p.resolve()).replace("'", "'\\''") + "'\n" for p in chunks), encoding="utf-8")
    try:
        subprocess.run([ffmpeg, "-hide_banner", "-loglevel", "error", "-f", "concat", "-safe", "0", "-i", str(file_list), "-c", "copy", "-y", str(destination)], check=True)
    finally:
        file_list.unlink(missing_ok=True)


def create_silence(path: Path, seconds: float = 2.0, sample_rate: int = 22050) -> None:
    frames = int(seconds * sample_rate)
    with wave.open(str(path), "wb") as wav_file:
        wav_file.setnchannels(1)
        wav_file.setsampwidth(2)
        wav_file.setframerate(sample_rate)
        wav_file.writeframes(b"\x00\x00" * frames)


def make_slide_audio(text: str, destination: Path, args: argparse.Namespace, mode: str, ffmpeg: str | None) -> str:
    """Create a slide's audio. In auto mode, retry with Piper if API TTS fails."""
    text = text.strip()
    if not text:
        create_silence(destination)
        return "silence"

    max_chars = args.tts_max_chars
    parts = split_for_tts(text, max_chars)
    destination.parent.mkdir(parents=True, exist_ok=True)
    work_dir = Path(tempfile.mkdtemp(prefix="tts_parts_", dir=str(destination.parent)))
    try:
        provider_used = "api" if mode in {"api", "auto"} else "piper"
        for index, part in enumerate(parts, start=1):
            ext = (args.tts_format or os.getenv("TTS_FORMAT", "mp3")) if provider_used == "api" else "wav"
            ext = (ext or "mp3").lower()
            chunk_path = work_dir / f"part_{index:03d}.{ext}"
            try:
                if provider_used == "api":
                    api_tts(part, chunk_path, args)
                else:
                    piper_tts(part, chunk_path, args)
            except Exception:
                if mode != "auto" or provider_used != "api":
                    raise
                log("  API TTS failed; switching this slide to Piper.")
                provider_used = "piper"
                                                                                      
                for old in work_dir.iterdir():
                    old.unlink(missing_ok=True)
                for index2, part2 in enumerate(parts, start=1):
                    p = work_dir / f"part_{index2:03d}.wav"
                    piper_tts(part2, p, args)
                break
        if provider_used == "api":
            extension = (args.tts_format or os.getenv("TTS_FORMAT", "mp3")).lower()
            destination = destination.with_suffix("." + extension)
        else:
            destination = destination.with_suffix(".wav")
        if len(parts) == 1:
            source = next(work_dir.iterdir())
            shutil.move(str(source), str(destination))
        else:
            if not ffmpeg and any(path.suffix.lower() != ".wav" for path in work_dir.glob("part_*")):
                ffmpeg = locate_ffmpeg()
            if not ffmpeg:
                raise RuntimeError("Multiple TTS chunks require ffmpeg to join. Install ffmpeg or raise --tts-max-chars.")
            chunk_files = sorted(work_dir.glob("part_*"))
            combine_audio_chunks(chunk_files, destination, ffmpeg)
        return provider_used
    finally:
        shutil.rmtree(work_dir, ignore_errors=True)


def render_slides(pptx_path: Path, render_dir: Path, slide_count: int, dpi: int = 150) -> list[Path]:
    office = shutil.which("libreoffice") or shutil.which("soffice")
    if not office:
        raise RuntimeError("LibreOffice was not found. Install LibreOffice to render PowerPoint slides to images.")
    render_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = render_dir / (pptx_path.stem + ".pdf")
    subprocess.run(
        [office, "--headless", "--convert-to", "pdf", "--outdir", str(render_dir), str(pptx_path)],
        check=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    if not pdf_path.exists():
        raise RuntimeError(f"LibreOffice did not create the expected PDF: {pdf_path}")

    prefix = render_dir / "slide"
    pdftoppm = shutil.which("pdftoppm")
    if pdftoppm:
        subprocess.run([pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(prefix)], check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        images = sorted(render_dir.glob("slide-*.png"), key=lambda p: int(re.search(r"-(\d+)\.png$", p.name).group(1)))
    else:
        mutool = shutil.which("mutool")
        if not mutool:
            raise RuntimeError("Install Poppler (pdftoppm) or MuPDF (mutool) to convert the rendered PDF to images.")
        pattern = str(render_dir / "slide-%d.png")
        subprocess.run([mutool, "draw", "-q", "-r", str(dpi), "-o", pattern, str(pdf_path)], check=True)
        images = sorted(render_dir.glob("slide-*.png"), key=lambda p: int(re.search(r"-(\d+)\.png$", p.name).group(1)))
    if len(images) != slide_count:
        raise RuntimeError(f"Rendered {len(images)} slides, but the presentation contains {slide_count}. Check whether the deck has unsupported or hidden slides.")
    return images


def create_video(slide_images: list[Path], slide_audio: list[Path], output_video: Path, work_dir: Path) -> None:
    ffmpeg = locate_ffmpeg()
    work_dir.mkdir(parents=True, exist_ok=True)
    clips: list[Path] = []
    for index, (image_path, audio_path) in enumerate(zip(slide_images, slide_audio), start=1):
        clip = work_dir / f"clip_{index:04d}.mp4"
        command = [
            ffmpeg, "-hide_banner", "-loglevel", "error", "-loop", "1", "-framerate", "30",
            "-i", str(image_path), "-i", str(audio_path),
            "-vf", "scale=trunc(iw/2)*2:trunc(ih/2)*2,format=yuv420p",
            "-c:v", "libx264", "-preset", "medium", "-tune", "stillimage", "-r", "30",
            "-c:a", "aac", "-b:a", "192k", "-shortest", "-movflags", "+faststart", "-y", str(clip),
        ]
        subprocess.run(command, check=True)
        clips.append(clip)

    concat_file = work_dir / "clips.txt"
    concat_file.write_text("".join("file '" + str(clip.resolve()).replace("'", "'\\''") + "'\n" for clip in clips), encoding="utf-8")
    output_video.parent.mkdir(parents=True, exist_ok=True)
    subprocess.run([
        ffmpeg, "-hide_banner", "-loglevel", "error", "-f", "concat", "-safe", "0", "-i", str(concat_file),
        "-c", "copy", "-movflags", "+faststart", "-y", str(output_video),
    ], check=True)


def write_markdown(slides: list[dict[str, Any]], destination: Path) -> None:
    blocks: list[str] = []
    for slide in slides:
        blocks.append(f"## Slide {slide['slide_number']}\n\n{slide.get('markdown', '')}".strip())
    destination.write_text("\n\n---\n\n".join(blocks) + "\n", encoding="utf-8")


def resolve_modes(args: argparse.Namespace) -> tuple[str, str]:
    if args.mode == "local":
        return "ollama", "piper"
    if args.mode in {"api", "auto"}:
        return "openrouter", "api"
    return args.llm_backend, args.tts_backend


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract, narrate, and make a narrated video from a PowerPoint deck.")
    parser.add_argument("pptx", type=Path, help="Input .pptx file")
    parser.add_argument("-o", "--output", type=Path, default=Path("narrated_output"), help="Output folder")
    parser.add_argument("--mode", choices=["api", "local", "auto", "custom"], default="api", help="api = OpenRouter + API TTS; local = Ollama + Piper; auto = API first, local fallback; custom = select each backend")
    parser.add_argument("--llm-backend", choices=["openrouter", "ollama"], default="openrouter", help="Used when --mode is not api/local/auto")
    parser.add_argument("--tts-backend", choices=["api", "piper"], default="api", help="Used when --mode is not api/local/auto")
    parser.add_argument("--env-file", type=Path, help="Optional KEY=VALUE environment file")
    parser.add_argument("--no-notes", action="store_true", help="Do not extract or narrate speaker notes")
    parser.add_argument("--skip-video", action="store_true", help="Extract and create audio, but do not render or combine video")
    parser.add_argument("--keep-temp", action="store_true", help="Keep intermediate rendered slides and video clips")
    parser.add_argument("--openrouter-model", default=None)
    parser.add_argument("--ollama-model", default=None)
    parser.add_argument("--ollama-url", default=None)
    parser.add_argument("--tts-base-url", default=None, help="OpenAI-compatible TTS base URL, e.g. https://api.openai.com/v1")
    parser.add_argument("--tts-url", default=None, help="Full TTS endpoint URL; overrides base URL")
    parser.add_argument("--tts-api-key", default=None)
    parser.add_argument("--tts-model", default=None)
    parser.add_argument("--tts-voice", default=None)
    parser.add_argument("--tts-format", default=None, help="API TTS output format, commonly mp3 or wav")
    parser.add_argument("--tts-max-chars", type=int, default=3500, help="Maximum characters per TTS request")
    parser.add_argument("--piper-executable", default=None)
    parser.add_argument("--piper-model", default=None, help="Path to a Piper .onnx voice model")
    parser.add_argument("--temperature", type=float, default=0.25)
    parser.add_argument("--language", default="Russian", help="Language for generated narration (default: Russian)")
    parser.add_argument("--api-timeout", type=int, default=180)
    parser.add_argument("--tts-timeout", type=int, default=180)
    parser.add_argument("--render-dpi", type=int, default=150)
    args = parser.parse_args()

    try:
        load_env_file(args.env_file)
        pptx_path = args.pptx.expanduser().resolve()
        output_dir = args.output.expanduser().resolve()
        if not pptx_path.exists() or pptx_path.suffix.lower() != ".pptx":
            raise FileNotFoundError(f"Input must be an existing .pptx file: {pptx_path}")
        if args.tts_max_chars < 200:
            raise ValueError("--tts-max-chars must be at least 200.")
        output_dir.mkdir(parents=True, exist_ok=True)
        audio_dir = output_dir / "audio"
        audio_dir.mkdir(exist_ok=True)

        llm_backend, tts_backend = resolve_modes(args)
        if args.mode == "auto":
            llm_backend, tts_backend = "openrouter", "api"

        log(f"[1/5] Extracting text from {pptx_path.name}...")
        slides = extract_presentation(pptx_path, include_notes=not args.no_notes)
        (output_dir / "extracted.json").write_text(json.dumps(slides, ensure_ascii=False, indent=2), encoding="utf-8")
        write_markdown(slides, output_dir / "extracted.md")
        log(f"      Extracted {len(slides)} slides. Markdown and JSON saved.")

        ffmpeg = None
        if not args.skip_video:
            ffmpeg = locate_ffmpeg()

        log("[2/5] Rewriting slide text for narration...")
        narration_items: list[dict[str, Any]] = []
        actual_llm_by_slide: list[str] = []
        for slide in slides:
            source_text = slide.get("markdown", "").strip()
            if not source_text:
                narration = ""
                used = "none"
            else:
                try:
                    if llm_backend == "ollama":
                        narration = ollama_rewrite(source_text, args)
                        used = "ollama"
                    else:
                        narration = openrouter_rewrite(source_text, args)
                        used = "openrouter"
                except Exception as exc:
                    if args.mode != "auto" or llm_backend != "openrouter":
                        raise
                    log(f"      OpenRouter failed on slide {slide['slide_number']}: {exc}")
                    log("      Switching to Ollama for this and following slides.")
                    llm_backend = "ollama"
                    narration = ollama_rewrite(source_text, args)
                    used = "ollama"
                if not narration:
                    narration = source_text
                    used += " (source fallback: empty LLM response)"
            slide["narration"] = narration
            slide["llm_backend"] = used
            actual_llm_by_slide.append(used)
            narration_items.append({"slide_number": slide["slide_number"], "narration": narration, "llm_backend": used})
            log(f"      Slide {slide['slide_number']}/{len(slides)}: {used}")

        (output_dir / "narration.json").write_text(json.dumps(narration_items, ensure_ascii=False, indent=2), encoding="utf-8")
        narration_md = "\n\n".join(f"## Slide {item['slide_number']}\n\n{item['narration']}" for item in narration_items)
        (output_dir / "narration.md").write_text(narration_md + "\n", encoding="utf-8")

        log("[3/5] Generating slide audio...")
        audio_paths: list[Path] = []
        actual_tts_by_slide: list[str] = []
        for slide in slides:
            n = slide["slide_number"]
            initial_ext = (args.tts_format or os.getenv("TTS_FORMAT", "mp3")).lower() if tts_backend == "api" else "wav"
            target = audio_dir / f"slide_{n:03d}.{initial_ext}"
            selected_mode = "api" if tts_backend == "api" else "local"
            if args.mode == "auto":
                selected_mode = "auto"
            used = make_slide_audio(slide.get("narration", ""), target, args, selected_mode, ffmpeg)
            actual_path = target
            if not actual_path.exists():
                candidates = sorted(audio_dir.glob(f"slide_{n:03d}.*"))
                if not candidates:
                    raise RuntimeError(f"No audio file was created for slide {n}.")
                actual_path = candidates[0]
            audio_paths.append(actual_path)
            actual_tts_by_slide.append(used)
            slide["audio_file"] = str(actual_path.relative_to(output_dir))
            slide["tts_backend"] = used
            log(f"      Slide {n}/{len(slides)}: {used}")

        (output_dir / "extracted.json").write_text(json.dumps(slides, ensure_ascii=False, indent=2), encoding="utf-8")
        log("[4/5] Rendering original slides...")
        slide_images: list[Path] = []
        render_dir = output_dir / "rendered_slides"
        work_dir = output_dir / "video_work"
        if not args.skip_video:
            slide_images = render_slides(pptx_path, render_dir, len(slides), dpi=args.render_dpi)
            log("[5/5] Combining slides and narration into MP4...")
            create_video(slide_images, audio_paths, output_dir / "narrated_presentation.mp4", work_dir)
        else:
            log("      Video rendering skipped by request.")

        if not args.keep_temp:
            shutil.rmtree(work_dir, ignore_errors=True)
                                                                                

        log("\nFinished. Output files:")
        for name in ["extracted.md", "extracted.json", "narration.md", "narration.json", "narrated_presentation.mp4"]:
            path = output_dir / name
            if path.exists():
                log(f"  {path}")
        log(f"  {audio_dir}")
        return 0
    except subprocess.CalledProcessError as exc:
        print(f"ERROR: External command failed (exit {exc.returncode}): {exc}", file=sys.stderr)
        return 2
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
