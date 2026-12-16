# Озвучивание презентаций PowerPoint

Скрипт извлекает текст из презентации, готовит текст для чтения вслух, создаёт аудиозапись для каждого слайда и собирает видео MP4 с исходными слайдами.

На вход принимается файл `.pptx`. Файлы `.ppt` сначала нужно открыть в LibreOffice или PowerPoint и сохранить в формате `.pptx`.

## Что потребуется

- Python 3.10 или новее.
- LibreOffice — преобразует слайды в изображения.
- FFmpeg — собирает изображения и аудио в видео.
- Poppler (`pdftoppm`) или MuPDF (`mutool`) — преобразует PDF со слайдами в изображения.

Для работы с API нужен ключ OpenRouter. В локальном режиме понадобятся запущенный Ollama, модель для него, а также Piper и голосовая модель Piper в формате `.onnx`.

## Установка

Создайте виртуальное окружение и установите зависимости:

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
```

В Windows команды для виртуального окружения выглядят так:

```powershell
py -m venv .venv
.venv\Scripts\python -m pip install -r requirements.txt
```

Установите системные программы из списка выше и убедитесь, что они доступны из командной строки.

## Запуск через OpenRouter

Скопируйте `.env.example` в `.env` и укажите ключ в строке `OPENROUTER_API_KEY`. Не добавляйте настоящий ключ в исходный код и не отправляйте файл `.env` в GitHub.

Запустите скрипт, указав презентацию:

```bash
.venv/bin/python pptx_narrator.py presentation.pptx --env-file .env
```

В Windows:

```powershell
.venv\Scripts\python pptx_narrator.py presentation.pptx --env-file .env
```

По умолчанию текст для озвучивания создаётся на русском языке. Для речи используется OpenRouter TTS с моделью `qwen/qwen3-tts-1.7b` и мужским голосом `ryan`. Эти параметры и формат аудио можно изменить в `.env`:

```env
TTS_MODEL=qwen/qwen3-tts-1.7b
TTS_VOICE=ryan
TTS_FORMAT=mp3
```

Чтобы выбрать другой язык текста озвучивания, передайте его явно:

```bash
.venv/bin/python pptx_narrator.py presentation.pptx --env-file .env --language English
```

Запросы к OpenRouter используют ваш API-ключ и могут тарифицироваться согласно условиям аккаунта.

## Локальный режим

Локальный режим использует Ollama для подготовки текста и Piper для озвучивания. Установите и запустите обе программы, загрузите модель Ollama и укажите пути к моделям в `.env`:

```env
OLLAMA_MODEL=qwen2.5:3b
PIPER_MODEL=/путь/к/голосу.onnx
```

Запуск:

```bash
.venv/bin/python pptx_narrator.py presentation.pptx --env-file .env --mode local
```

Результат зависит от выбранных моделей и доступных голосов Piper.

## Режим с резервным вариантом

Режим `auto` сначала обращается к OpenRouter. Если API не отвечает, скрипт использует Ollama для текста или Piper для аудио. Для такого запуска должны быть настроены и API, и локальные программы:

```bash
.venv/bin/python pptx_narrator.py presentation.pptx --env-file .env --mode auto
```

В режиме `custom` можно выбрать отдельно источник текста и озвучивания:

```bash
.venv/bin/python pptx_narrator.py presentation.pptx \
  --mode custom --llm-backend openrouter --tts-backend api \
  --env-file .env
```

`--llm-backend` принимает `openrouter` или `ollama`; `--tts-backend` — `api` или `piper`.

## Результаты

По умолчанию файлы сохраняются в каталоге `narrated_output/`:

- `extracted.md` и `extracted.json` — извлечённое содержимое слайдов;
- `narration.md` и `narration.json` — подготовленный текст озвучивания;
- `audio/` — отдельная аудиозапись для каждого слайда;
- `rendered_slides/` — изображения исходных слайдов;
- `narrated_presentation.mp4` — итоговое видео.

Текст извлекается из надписей, таблиц и ряда элементов диаграмм; заметки докладчика включены по умолчанию. Некоторые данные, например содержимое встроенных объектов или отдельных расширений PowerPoint, извлечь не удаётся. Видео сохраняет внешний вид слайдов, но не включает анимацию и переходы. Субтитры не создаются.

## Полезные параметры

```bash
# Сохранить результат в другом каталоге
.venv/bin/python pptx_narrator.py presentation.pptx -o build/result --env-file .env

# Не учитывать заметки докладчика
.venv/bin/python pptx_narrator.py presentation.pptx --no-notes --env-file .env

# Создать текст и аудио, но не собирать видео
.venv/bin/python pptx_narrator.py presentation.pptx --skip-video --env-file .env

# Сохранить временные файлы сборки видео
.venv/bin/python pptx_narrator.py presentation.pptx --keep-temp --env-file .env
```

Полный список параметров можно посмотреть командой:

```bash
.venv/bin/python pptx_narrator.py --help
```
