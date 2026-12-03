# Doc → PDF Telegram Bot

Send a document to the bot, get a PDF back. Powered by **LibreOffice headless**,
so layout, fonts, tables, images and slide decks come out the way they look in
the original.

## Sending several files at once

Forward or send a group of files and the bot treats them as one job: it waits
`BATCH_WINDOW` seconds (2.5 by default) after the last file, converts everything
in parallel, then replies with **one ZIP** containing all the PDFs (or the PDFs
individually if the ZIP would exceed Telegram's 50 MB upload cap). A single file
still comes back as a plain PDF. Up to `MAX_FILES_PER_BATCH` files per group; two
inputs with the same name become `name.pdf` and `name (2).pdf` inside the ZIP.

## Supported input

| Kind | Extensions |
| --- | --- |
| Documents | `.doc` `.docx` `.docm` `.dot` `.dotx` `.odt` `.ott` `.rtf` `.txt` `.md` `.wpd` `.wps` |
| Spreadsheets | `.xls` `.xlsx` `.xlsm` `.xlsb` `.xlt` `.xltx` `.ods` `.ots` `.csv` `.tsv` |
| Presentations | `.ppt` `.pptx` `.pptm` `.pps` `.ppsx` `.pot` `.potx` `.odp` `.otp` |
| Other | `.html` `.htm` `.xml` `.fodt` `.fods` `.fodp` `.odg` `.otg` `.vsd` `.vsdx` `.pub` |

`.pdf` input is passed over with a friendly note (it's already a PDF).

## Requirements

1. **Python 3.10+**
2. **LibreOffice** — the conversion engine. On Windows:
   `winget install --id TheDocumentFoundation.LibreOffice -e`
   (or install it manually from libreoffice.org). macOS/Linux equivalents work too.
   If it lives somewhere unusual, set `SOFFICE_PATH` in `.env`.

### This machine

LibreOffice 26.8.3 is already unpacked at `_engine/extract/program/soffice.exe`
because the normal installer needs an administrator prompt. `_engine/` is
gitignored and `converter.py` finds it automatically, so no configuration is
needed. Two caveats:

* The MSVC runtime DLLs that LibreOffice needs (`msvcp140*.dll`,
  `vcruntime140*.dll`) were copied next to `soffice.exe` from apps already on the
  machine. That works, but a proper `vc_redist.x64` install is cleaner.
* An unpacked copy has no Start-menu entry or auto-updates. If you later run the
  normal LibreOffice installer, delete `_engine/` and this setup is ignored.

## Setup

```bash
python -m venv .venv
.venv/Scripts/activate        # Windows;  source .venv/bin/activate on macOS/Linux
pip install -r requirements.txt
```

Put the bot token in `.env` (already done for this checkout):

```
BOT_TOKEN=123456:ABC...
```

Then run it:

```bash
python bot.py
```

Or double-click / run `start_bot.bat` on Windows, which activates the venv, installs
missing dependencies and starts polling.

`python bot.py` also works from a plain shell: if the interpreter you call does not
have the dependencies, the script re-launches itself with `.venv\Scripts\python.exe`.

## Deploying on a server

A plain cloud image does not ship LibreOffice, so the bot starts but answers
"The PDF engine (LibreOffice) is not installed on the server". Install it on the
host, or use the included `Dockerfile`, which installs it for you.

### Docker (works on Render, Railway, Fly.io, Koyeb, a VPS, ...)

```bash
docker build -t doc2pdf-bot .
docker run -d --restart unless-stopped --name doc2pdf \
  -e BOT_TOKEN=123456:ABC... doc2pdf-bot
```

On a hosting platform, pick **Docker** as the environment and add `BOT_TOKEN`
(plus any other setting from the table below) as an environment variable in its
dashboard — `.env` is deliberately not in the image or the repo. Deploy it as a
**worker / background service**, not a web service: the bot long-polls Telegram
and never listens on a port.

`_engine/` is a Windows build and is excluded from the image; the container uses
the LibreOffice installed from apt, which `converter.py` finds on `PATH`.

### Plain Linux VM

```bash
sudo apt-get update
sudo apt-get install -y libreoffice-writer libreoffice-calc libreoffice-impress \
  fonts-liberation fonts-dejavu-core
```

Then run `python bot.py` under `tmux`/`screen` or a systemd unit. The startup log
should read `PDF engine: /usr/bin/soffice`; if LibreOffice lives elsewhere, point
`SOFFICE_PATH` at the binary.

## Configuration

| Variable | Default | Meaning |
| --- | --- | --- |
| `BOT_TOKEN` | — | Token from [@BotFather](https://t.me/BotFather), required |
| `MAX_DOWNLOAD_MB` | `50` | Reject files bigger than this. Capped at 20 unless a local API server is used |
| `CONVERT_TIMEOUT` | `240` | Seconds before a single conversion is aborted |
| `MAX_CONCURRENT_CONVERSIONS` | `2` | How many LibreOffice jobs may run at once |
| `BATCH_WINDOW` | `2.5` | Quiet seconds after the last file before a group is converted |
| `MAX_FILES_PER_BATCH` | `15` | Convert a group immediately once it reaches this many files |
| `TELEGRAM_API_URL` | none | Local Bot API server, e.g. `http://127.0.0.1:8081`; lifts the 20 MB download cap |
| `SOFFICE_PATH` | auto | Explicit path to `soffice.exe` |
| `TELEGRAM_PROXY` | none | Proxy URL for the Bot API, e.g. `http://127.0.0.1:8080` (or set `HTTPS_PROXY`) |

## How it works

1. `bot.py` checks each incoming document's type and size, then adds it to that
   chat's pending group. Each new file restarts a short timer.
2. When the timer expires (or the group hits `MAX_FILES_PER_BATCH`), the group is
   downloaded to one temp dir; files arriving afterwards start a new group.
3. `converter.py` converts all files of the group with a single
   `soffice --headless --convert-to pdf` invocation (one LibreOffice process
   for the whole group, which is much faster than one process per file). User
   profiles are pooled and reused, so warm conversions are quick. If one
   file is bad and makes the whole batch fail, the bot falls back to
   converting the files individually, so the rest still arrive.
4. Successful PDFs go out as a ZIP (or one PDF alone), failures are listed in the
   caption, and the temp directory is deleted.
5. Conversions run in worker threads behind a semaphore, so the bot stays
   responsive and a burst of uploads can't spawn unlimited LibreOffice processes.

## Notes

* Bots can't download files larger than **20 MB** through the public Bot API —
  that's a Telegram platform limit, not a bot setting, so `MAX_DOWNLOAD_MB` above
  20 only takes effect together with a local Bot API server (`TELEGRAM_API_URL`).
  Bots can *upload* up to 50 MB, which is why group ZIPs are capped at 49 MB.
* Only one copy of the bot may poll a token at a time; `bot.py` takes an OS lock on
  `.bot.lock` and a second copy exits with a short message instead of flooding
  the console with `Conflict` errors.
* The `api_id` / `api_hash` / phone number from your Telegram app are only needed
  for a *user* account (Telethon/Pyrogram). This bot authenticates with its token
  alone, so they aren't used and shouldn't be shared.
* Group chats: give the bot permission to read messages, or use it in DM.
* Windows system proxy settings are deliberately ignored; a stale proxy entry
  makes every Bot API call fail with "All connection attempts failed". Pass a
  proxy explicitly with `TELEGRAM_PROXY` if you actually need one.
