"""Telegram bot: converts documents (.docx, .pptx, .xlsx, .odt, ...) to PDF."""

from __future__ import annotations

import asyncio
import html
import logging
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

if os.name == "nt":
    import msvcrt
else:
    import fcntl


def _relaunch_in_venv() -> None:
    """Re-run this file with .venv\\Scripts\\python.exe if deps are missing.

    Lets `python bot.py` work with the system interpreter: the dependencies live
    in the project venv, so we hand off instead of failing on ImportError.
    """
    if os.environ.get(_BOOTSTRAP_ENV) == "1":
        return
    try:
        import dotenv  # noqa: F401
        import telegram  # noqa: F401
        return
    except ImportError:
        pass

    project_dir = Path(__file__).resolve().parent
    venv_python = project_dir / ".venv" / "Scripts" / "python.exe"
    try:
        already_venv = Path(sys.executable).resolve() == venv_python.resolve()
    except OSError:
        already_venv = False

    if already_venv or not venv_python.is_file():
        sys.exit(
            "Missing dependencies. Install them with:\n"
            f'  "{venv_python}" -m pip install -r requirements.txt'
        )

    print(f"Dependencies are in the project venv, relaunching with {venv_python}")
    env = dict(os.environ, **{_BOOTSTRAP_ENV: "1"})
    raise SystemExit(
        subprocess.call([str(venv_python), str(project_dir / "bot.py"), *sys.argv[1:]], env=env)
    )


_BOOTSTRAP_ENV = "DOC2PDF_VENV_RELAUNCH"
_relaunch_in_venv()

from dotenv import load_dotenv
from telegram import Document, Message, Update
from telegram.constants import ChatAction, ParseMode
from telegram.ext import (
    Application,
    ApplicationBuilder,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)
from telegram.request import HTTPXRequest

from converter import SUPPORTED_EXTENSIONS, ConversionError, convert_to_pdf, convert_to_pdfs, find_soffice

logging.basicConfig(
    format="%(asctime)s %(levelname)-8s %(name)s: %(message)s",
    level=logging.INFO,
)
logging.getLogger("httpx").setLevel(logging.WARNING)
logger = logging.getLogger("doc2pdf")

# Telegram's cloud Bot API refuses getFile above 20 MB; a local Bot API server lifts that.
CLOUD_DOWNLOAD_CAP_MB = 20
# A local Bot API server is used when TELEGRAM_API_URL is set (e.g. http://127.0.0.1:8081).
API_BASE_URL = os.environ.get("TELEGRAM_API_URL", "").strip()

MAX_DOWNLOAD_MB = int(os.environ.get("MAX_DOWNLOAD_MB", "50"))
# Never promise more than the API can actually deliver.
DOWNLOAD_CAP_MB = MAX_DOWNLOAD_MB if API_BASE_URL else min(MAX_DOWNLOAD_MB, CLOUD_DOWNLOAD_CAP_MB)
MAX_DOWNLOAD_BYTES = DOWNLOAD_CAP_MB * 1024 * 1024
CONVERT_TIMEOUT = int(os.environ.get("CONVERT_TIMEOUT", "240"))
MAX_CONCURRENT_CONVERSIONS = int(os.environ.get("MAX_CONCURRENT_CONVERSIONS", "2"))

# Files forwarded in one go arrive as separate messages, a few seconds apart:
# collect them for this quiet period before converting the whole group at once.
BATCH_WINDOW = float(os.environ.get("BATCH_WINDOW", "2.5"))
MAX_FILES_PER_BATCH = int(os.environ.get("MAX_FILES_PER_BATCH", "15"))
# Bots may upload up to 50 MB; leave a little headroom for the ZIP container.
MAX_UPLOAD_BYTES = 49 * 1024 * 1024

_conversion_slots = asyncio.Semaphore(MAX_CONCURRENT_CONVERSIONS)

HELP_TEXT = (
    "<b>Document → PDF</b>\n\n"
    "Send me a document and I'll send the PDF back.\n"
    "Send or forward several at once — I collect files that arrive together and return "
    "a single ZIP with all the PDFs.\n\n"
    "<b>Works with:</b> .docx .doc .odt .rtf .txt .md .html .xlsx .xls .ods .csv "
    ".pptx .ppt .pps .odp .odg .vsd .pub and other LibreOffice-readable formats.\n\n"
    "<b>Limits:</b> files up to {limit} MB, up to {files} files per group, "
    "conversion timeout {timeout}s.\n\n"
    "Tip: send the file as a <i>document</i>, not as a photo, so nothing is re-compressed."
)

FORMATS_TEXT = (
    "<b>Supported formats</b>\n\n"
    "<u>Documents</u>\n{docs}\n\n"
    "<u>Spreadsheets</u>\n{sheets}\n\n"
    "<u>Presentations</u>\n{slides}\n\n"
    "<u>Other</u>\n{other}\n\n"
    "Anything else LibreOffice can open usually converts too — just try it."
)


def _format_list(exts: set[str]) -> str:
    return " ".join(sorted(exts)) if exts else "—"


FORMATS_TEXT = FORMATS_TEXT.format(
    docs=_format_list(
        {e for e in SUPPORTED_EXTENSIONS if e in {".doc", ".docx", ".docm", ".dot", ".dotx", ".odt", ".ott", ".rtf", ".txt", ".md", ".wpd", ".wps"}}
    ),
    sheets=_format_list(
        {e for e in SUPPORTED_EXTENSIONS if e in {".xls", ".xlsx", ".xlsm", ".xlsb", ".xlt", ".xltx", ".ods", ".ots", ".csv", ".tsv"}}
    ),
    slides=_format_list(
        {e for e in SUPPORTED_EXTENSIONS if e in {".ppt", ".pptx", ".pptm", ".pps", ".ppsx", ".pot", ".potx", ".odp", ".otp"}}
    ),
    other=_format_list({".html", ".htm", ".xml", ".fodt", ".fods", ".fodp", ".odg", ".otg", ".vsd", ".vsdx", ".pub"}),
)


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.message.reply_text(
        HELP_TEXT.format(limit=DOWNLOAD_CAP_MB, files=MAX_FILES_PER_BATCH, timeout=CONVERT_TIMEOUT),
        parse_mode=ParseMode.HTML,
        disable_web_page_preview=True,
    )


async def formats(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.message.reply_text(FORMATS_TEXT, parse_mode=ParseMode.HTML)


def _safe_filename(raw: str, fallback: str) -> str:
    """Keep only characters that are safe on every filesystem, preserve the suffix."""
    name = Path(raw).name
    suffix = Path(name).suffix.lower()
    stem = re.sub(r"[^A-Za-z0-9._ -]+", "_", Path(name).stem).strip(" ._") or fallback
    return f"{stem[:80]}{suffix}"


def _human_size(num_bytes: int) -> str:
    size = float(num_bytes)
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024 or unit == "GB":
            return f"{size:.0f} {unit}" if unit == "B" else f"{size:.1f} {unit}"
        size /= 1024
    return f"{size:.1f} GB"


@dataclass
class _PendingItem:
    message: Message
    document: Document
    name: str
    size: int


@dataclass
class _Batch:
    """Files that arrived together in one chat and are converted as a group."""

    chat_id: int
    context: "ContextTypes.DEFAULT_TYPE"
    status: Message
    items: list[_PendingItem] = field(default_factory=list)
    timer: asyncio.Task | None = None


_batches: dict[int, _Batch] = {}


def _escape(text: str) -> str:
    return html.escape(text, quote=False)


def _failure_note(failures: list[tuple[str, str]]) -> str:
    if not failures:
        return ""
    shown = [f"• {_escape(name)} — {_escape(reason)}" for name, reason in failures[:6]]
    if len(failures) > 6:
        shown.append(f"• …and {len(failures) - 6} more")
    return "\n\n⚠️ Skipped:\n" + "\n".join(shown)


def _unique_arcname(stem: str, taken: set[str]) -> str:
    """Avoid two same-named inputs colliding inside the ZIP."""
    name = f"{stem}.pdf"
    counter = 2
    while name.lower() in taken:
        name = f"{stem} ({counter}).pdf"
        counter += 1
    taken.add(name.lower())
    return name


async def _reject_oversize(message: Message, name: str, size: int) -> None:
    text = (
        f"⚠️ <b>{_escape(name)}</b> is {_human_size(size)}, but I can only download "
        f"files up to {DOWNLOAD_CAP_MB} MB.\n\n"
    )
    if not API_BASE_URL and DOWNLOAD_CAP_MB >= CLOUD_DOWNLOAD_CAP_MB:
        text += (
            "That ceiling comes from Telegram itself: bots may not fetch files over "
            f"{CLOUD_DOWNLOAD_CAP_MB} MB from the public Bot API (own uploads included).\n\n"
            "Options: compress or split the file, or run a local Bot API server and set "
            "<code>TELEGRAM_API_URL</code> so the limit can be raised."
        )
    else:
        text += "Compress it, split it, or raise <code>MAX_DOWNLOAD_MB</code> in <code>.env</code>."
    await message.reply_text(text, parse_mode=ParseMode.HTML, disable_web_page_preview=True)


async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = update.effective_message
    document = message.document
    original_name = document.file_name or f"file_{document.file_id}"
    size = document.file_size or 0

    if size > MAX_DOWNLOAD_BYTES:
        await _reject_oversize(message, original_name, size)
        return

    suffix = Path(original_name).suffix.lower()
    if suffix == ".pdf":
        await message.reply_text("That file is already a PDF 🙂")
        return
    if suffix not in SUPPORTED_EXTENSIONS:
        await message.reply_text(
            "🤔 I don't recognise that file type"
            + (f" (<code>{_escape(suffix)}</code>)" if suffix else "")
            + ".\nUse /formats to see what I can convert.",
            parse_mode=ParseMode.HTML,
        )
        return

    batch = _batches.get(message.chat_id)
    if batch is None:
        status = await message.reply_text("📥 Received, waiting a moment in case more files follow…")
        batch = _Batch(chat_id=message.chat_id, context=context, status=status)
        _batches[message.chat_id] = batch

    batch.items.append(_PendingItem(message, document, original_name, size))

    if len(batch.items) >= MAX_FILES_PER_BATCH:
        logger.info("Batch in chat %s reached %s files, converting now", batch.chat_id, len(batch.items))
        await _flush_batch(batch)
        return

    await _replace_status(
        batch.status,
        f"📥 Received {len(batch.items)} file(s). Send the rest now — "
        f"converting {BATCH_WINDOW:g}s after the last one.",
    )
    if batch.timer is not None:
        batch.timer.cancel()
    batch.timer = asyncio.create_task(_flush_batch_after(batch))


async def _flush_batch_after(batch: _Batch) -> None:
    try:
        await asyncio.sleep(BATCH_WINDOW)
    except asyncio.CancelledError:  # another file arrived, the window restarted
        return
    # This task *is* batch.timer; clearing it first keeps _flush_batch from
    # cancelling the task that is about to run the conversion.
    batch.timer = None
    await _flush_batch(batch)


async def _flush_batch(batch: _Batch) -> None:
    if batch.timer is not None:
        batch.timer.cancel()
        batch.timer = None
    if _batches.get(batch.chat_id) is batch:
        del _batches[batch.chat_id]
    await _process_batch(batch)


async def _process_batch(batch: _Batch) -> None:
    bot = batch.context.bot
    chat_id = batch.chat_id
    total = len(batch.items)
    work_dir = Path(tempfile.mkdtemp(prefix="doc2pdf-batch-"))
    converted: list[tuple[Path, float, str]] = []
    failures: list[tuple[str, str]] = []
    started_batch = time.perf_counter()

    try:
        sources: list[tuple[_PendingItem, Path]] = []
        for index, item in enumerate(batch.items, 1):
            if total > 1:
                await _replace_status(batch.status, f"⬇️ Downloading {index}/{total}: {_escape(item.name)}")
            else:
                await _replace_status(batch.status, "⬇️ Downloading…")
            try:
                prefix = f"{index:02d}-" if total > 1 else ""
                destination = work_dir / f"{prefix}{_safe_filename(item.name, 'document')}"
                telegram_file = await bot.get_file(item.document.file_id)
                await telegram_file.download_to_drive(custom_path=str(destination))
                sources.append((item, destination))
            except Exception as exc:
                logger.warning("Download failed for %s: %s", item.name, exc)
                failures.append((item.name, "could not be downloaded"))

        if not sources:
            await _replace_status(batch.status, "❌ None of those files could be downloaded.")
            return

        await _replace_status(
            batch.status,
            f"🔄 Converting {len(sources)} file(s)…" if len(sources) > 1 else "🔄 Converting to PDF…",
        )
        await bot.send_chat_action(chat_id=chat_id, action=ChatAction.UPLOAD_DOCUMENT)

        # All files of the batch go through a single LibreOffice invocation,
        # which is much faster than one process per file.
        source_paths = [source for _item, source in sources]

        async def _convert_batch():
            async with _conversion_slots:
                return await asyncio.to_thread(convert_to_pdfs, source_paths, work_dir, CONVERT_TIMEOUT)

        started_convert = time.perf_counter()
        pdf_list: list[Path | None] = [None] * len(sources)
        try:
            batch_results = await _convert_batch()
            for index, pdf_path in enumerate(batch_results):
                pdf_list[index] = pdf_path
        except Exception:
            # One bad file can make LibreOffice fail the whole batch; fall
            # back to converting the files individually so the rest still
            # arrive.
            for index, (item, source) in enumerate(sources):
                try:
                    pdf_list[index] = await asyncio.to_thread(
                        convert_to_pdf, source, work_dir, CONVERT_TIMEOUT
                    )
                except ConversionError as convert_exc:
                    failures.append((item.name, str(convert_exc)))
                except BaseException as convert_exc:
                    logger.error("Conversion crashed for %s", item.name, exc_info=convert_exc)
                    failures.append((item.name, "conversion failed"))
        batch_elapsed = time.perf_counter() - started_convert
        for (item, _source), pdf_path in zip(sources, pdf_list):
            if pdf_path is None:
                continue
            # Strip the "01-" de-duplication prefix used on disk.
            display_name = Path(_safe_filename(item.name, "document")).stem
            converted.append((pdf_path, batch_elapsed, display_name))

        if not converted:
            await _replace_status(
                batch.status, "❌ No PDF could be produced." + _failure_note(failures)
            )
            return

        await _replace_status(batch.status, "⬆️ Uploading…")
        await bot.send_chat_action(chat_id=chat_id, action=ChatAction.UPLOAD_DOCUMENT)

        if len(converted) == 1:
            pdf_path, elapsed, display_name = converted[0]
            pdf_name = f"{display_name}.pdf"
            caption = f"📄 <b>{_escape(pdf_name)}</b>\nConverted in {elapsed:.1f}s"
            caption += _failure_note(failures)
            with pdf_path.open("rb") as pdf_file:
                await bot.send_document(
                    chat_id=chat_id,
                    document=pdf_file,
                    filename=pdf_name,
                    caption=caption,
                    parse_mode=ParseMode.HTML,
                    read_timeout=300,
                    write_timeout=300,
                )
        else:
            taken: set[str] = set()
            zip_path = work_dir / f"converted-{len(converted)}-files.zip"
            with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as archive:
                for pdf_path, _elapsed, display_name in converted:
                    archive.write(pdf_path, arcname=_unique_arcname(display_name, taken))

            total_time = time.perf_counter() - started_batch
            caption = (
                f"📦 <b>{len(converted)} PDFs</b> (of {total} sent)\n"
                f"Converted in {total_time:.1f}s"
            )
            caption += _failure_note(failures)

            if zip_path.stat().st_size <= MAX_UPLOAD_BYTES:
                with zip_path.open("rb") as zip_file:
                    await bot.send_document(
                        chat_id=chat_id,
                        document=zip_file,
                        filename=zip_path.name,
                        caption=caption,
                        parse_mode=ParseMode.HTML,
                        read_timeout=300,
                        write_timeout=300,
                    )
            else:
                # Too big for one upload: send the PDFs one by one instead.
                for pdf_path, elapsed, display_name in converted:
                    pdf_name = f"{display_name}.pdf"
                    with pdf_path.open("rb") as pdf_file:
                        await bot.send_document(
                            chat_id=chat_id,
                            document=pdf_file,
                            filename=pdf_name,
                            caption=f"📄 <b>{_escape(pdf_name)}</b>\nConverted in {elapsed:.1f}s",
                            parse_mode=ParseMode.HTML,
                            read_timeout=300,
                            write_timeout=300,
                        )
                await bot.send_message(
                    chat_id=chat_id, text=caption + "\n\nThe ZIP was too large, so the PDFs were sent separately."
                )

        await _replace_status(batch.status, f"✅ {len(converted)} PDF(s) sent.")
        logger.info(
            "Batch in chat %s: %s sent, %s failed, %.1fs total",
            chat_id,
            len(converted),
            len(failures),
            time.perf_counter() - started_batch,
        )

    except Exception:
        logger.exception("Batch conversion failed in chat %s", chat_id)
        await _replace_status(batch.status, "❌ Something went wrong while converting those files.")
    finally:
        shutil.rmtree(work_dir, ignore_errors=True)


async def _replace_status(status, text: str) -> None:
    try:
        await status.edit_text(text)
    except Exception:  # status message may have been deleted or the text identical
        logger.debug("Could not edit status message", exc_info=True)


async def handle_other_input(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.effective_message.reply_text(
        "📎 Send me a <b>document</b> (as a file, not a photo) and I'll turn it into a PDF.\n"
        "Use /formats to see supported types.",
        parse_mode=ParseMode.HTML,
    )


async def on_error(update: object, context: ContextTypes.DEFAULT_TYPE) -> None:
    logger.error("Update failed: %s", context.error, exc_info=context.error)
    if isinstance(update, Update) and update.effective_message:
        await _replace_status(update.effective_message, "❌ Unexpected error. Please try again.")


def _telegram_request() -> HTTPXRequest:
    """HTTP client for the Bot API.

    Windows system proxy settings are ignored unless TELEGRAM_PROXY / HTTPS_PROXY
    is set: a stale system proxy otherwise makes every request fail with
    "All connection attempts failed".
    """
    proxy_url = (
        os.environ.get("TELEGRAM_PROXY")
        or os.environ.get("HTTPS_PROXY")
        or os.environ.get("https_proxy")
        or None
    )
    return HTTPXRequest(
        proxy=proxy_url or None,
        httpx_kwargs={"trust_env": False},
        connect_timeout=30,
        read_timeout=300,
        write_timeout=300,
        media_write_timeout=300,
    )


_lock_handle = None


def _acquire_single_instance_lock() -> None:
    """Exit if another copy is already polling.

    Telegram allows only one getUpdates poller per bot token; a second copy makes
    both of them fail with `Conflict: terminated by other getUpdates request`.
    """
    global _lock_handle
    lock_path = Path(__file__).resolve().parent / ".bot.lock"
    handle = open(lock_path, "a+b")
    try:
        if os.name == "nt":
            handle.seek(0)
            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        handle.close()
        sys.exit(
            "Another copy of this bot is already running, so this one is exiting.\n"
            "Close the other window, or run: taskkill /F /IM python.exe"
        )
    _lock_handle = handle  # keep the lock alive for the process lifetime


def main() -> None:
    load_dotenv()
    token = os.environ.get("BOT_TOKEN", "").strip()
    if not token:
        sys.exit("BOT_TOKEN is missing. Put it in the .env file next to bot.py.")

    _acquire_single_instance_lock()

    if not find_soffice():
        logger.warning(
            "LibreOffice was not found. Install it or set SOFFICE_PATH — "
            "conversions will fail until then."
        )
    else:
        logger.info("PDF engine: %s", find_soffice())

    logger.info(
        "Limits: %s MB download%s, %ss conversion timeout, %s concurrent jobs",
        DOWNLOAD_CAP_MB,
        "" if API_BASE_URL else " (Telegram cloud API cap)",
        CONVERT_TIMEOUT,
        MAX_CONCURRENT_CONVERSIONS,
    )
    logger.info(
        "Batching: up to %s files per group, %ss quiet window",
        MAX_FILES_PER_BATCH,
        BATCH_WINDOW,
    )

    builder = ApplicationBuilder().token(token).request(_telegram_request()).get_updates_request(
        _telegram_request()
    )
    if API_BASE_URL:
        logger.info("Using local Bot API server at %s", API_BASE_URL)
        builder = builder.base_url(API_BASE_URL).base_file_url(API_BASE_URL)
    app: Application = builder.build()

    app.add_handler(CommandHandler(["start", "help"], start))
    app.add_handler(CommandHandler("formats", formats))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    app.add_handler(
        MessageHandler(
            (
                filters.PHOTO
                | filters.VIDEO
                | filters.AUDIO
                | filters.VOICE
                | filters.Sticker.ALL
            )
            | (filters.TEXT & ~filters.COMMAND),
            handle_other_input,
        )
    )
    app.add_error_handler(on_error)

    logger.info("Bot is running. Press Ctrl+C to stop.")
    app.run_polling(
        allowed_updates=Update.ALL_TYPES, drop_pending_updates=True, bootstrap_retries=5
    )


if __name__ == "__main__":
    main()
