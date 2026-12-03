"""Convert office documents to PDF using LibreOffice in headless mode.

This is the same engine used by most document-conversion services: LibreOffice
renders .docx / .pptx / .xlsx / .odt / ... with real layout fidelity, and also
reads the legacy binary formats (.doc, .ppt, .xls) that pure-Python libraries
cannot handle.
"""

from __future__ import annotations

import functools
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from pathlib import Path

# Extensions LibreOffice can open and export to PDF.
SUPPORTED_EXTENSIONS: frozenset[str] = frozenset(
    {
        # Writer / text documents
        ".doc", ".docx", ".docm", ".dot", ".dotx",
        ".odt", ".ott", ".fodt",
        ".rtf", ".txt", ".md", ".wpd", ".wps",
        ".html", ".htm", ".xml",
        # Calc / spreadsheets
        ".xls", ".xlsx", ".xlsm", ".xlsb", ".xlt", ".xltx",
        ".ods", ".ots", ".fods",
        ".csv", ".tsv",
        # Impress / presentations
        ".ppt", ".pptx", ".pptm", ".pps", ".ppsx", ".pot", ".potx",
        ".odp", ".otp", ".fodp",
        # Draw
        ".odg", ".otg", ".vsd", ".vsdx",
        # Publisher
        ".pub",
    }
)

# A LibreOffice copy unpacked inside the project (see README) is used when
# LibreOffice is not installed system-wide.
_LOCAL_SOFFICE = Path(__file__).resolve().parent / "_engine" / "extract" / "program" / "soffice.exe"

# Directories searched on top of PATH when SOFFICE_PATH is not configured.
_WINDOWS_CANDIDATES = (
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    os.path.join(os.environ.get("LOCALAPPDATA", ""), r"LibreOffice\program\soffice.exe"),
)
_MACOS_CANDIDATES = ("/Applications/LibreOffice.app/Contents/MacOS/soffice",)
_LINUX_CANDIDATES = (
    "/usr/bin/soffice",
    "/usr/bin/libreoffice",
    "/usr/local/bin/soffice",
    "/snap/bin/libreoffice",
)


class ConversionError(Exception):
    """Raised when a document could not be converted; message is user-facing."""


@functools.lru_cache(maxsize=1)
def find_soffice() -> str | None:
    """Return the LibreOffice executable path, or None when it isn't installed."""
    configured = os.environ.get("SOFFICE_PATH", "").strip()
    if configured and Path(configured).is_file():
        return configured

    if _LOCAL_SOFFICE.is_file():
        return str(_LOCAL_SOFFICE)

    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found

    candidates = (
        _WINDOWS_CANDIDATES
        if sys.platform == "win32"
        else _MACOS_CANDIDATES if sys.platform == "darwin" else _LINUX_CANDIDATES
    )
    for candidate in candidates:
        if candidate and Path(candidate).is_file():
            return candidate
    return None


def _no_window_flags() -> int:
    """Keep the converter from flashing a console window on Windows."""
    return getattr(subprocess, "CREATE_NO_WINDOW", 0) if sys.platform == "win32" else 0


def convert_to_pdf(source: Path, output_dir: Path, timeout: int = 240) -> Path:
    """Convert ``source`` to PDF inside ``output_dir`` and return the PDF path.

    Blocking, so call it from a worker thread. Raises ConversionError with a
    message that is safe to show to end users.

    Retries once: when several conversions start at the same moment, a
    LibreOffice instance occasionally fails to load its first file.
    """
    try:
        return _convert_many([source], output_dir, timeout)[0]
    except ConversionError as exc:
        if "timed out" in str(exc):
            raise
        time.sleep(1.5)
        return _convert_many([source], output_dir, timeout)[0]


def convert_to_pdfs(sources: list[Path], output_dir: Path, timeout: int = 240) -> list[Path]:
    """Convert ``sources`` to PDF inside ``output_dir`` and return the PDF paths.

    All files are converted by a single LibreOffice invocation, which is much
    faster than one process per file. Blocking, so call it from a worker
    thread. The returned paths are in the same order as ``sources``.

    Retries once, like :func:`convert_to_pdf`.
    """
    try:
        return _convert_many(sources, output_dir, timeout)
    except ConversionError as exc:
        if "timed out" in str(exc):
            raise
        time.sleep(1.5)
        return _convert_many(sources, output_dir, timeout)


# LibreOffice profiles are expensive to create, so keep a small pool and
# reuse the warm ones: sequential conversions share one profile, while
# concurrent conversions each get their own.
_profile_pool: list[Path] = []
_profile_lock = threading.Lock()


def _acquire_profile_dir() -> Path:
    with _profile_lock:
        if _profile_pool:
            return _profile_pool.pop()
        return Path(tempfile.mkdtemp(prefix="lo-profile-"))


def _release_profile_dir(profile_dir: Path) -> None:
    with _profile_lock:
        _profile_pool.append(profile_dir)


def _run_lo_command(sources: list[Path], output_dir: Path, timeout: int):
    """Run one headless LibreOffice command that converts ``sources``."""
    output_dir.mkdir(parents=True, exist_ok=True)
    soffice = find_soffice()
    if not soffice:
        raise ConversionError(
            "The PDF engine (LibreOffice) is not installed on the server, "
            "so conversion is unavailable right now."
        )
    # A pooled profile: warm for later runs, isolated for concurrent ones.
    profile_dir = _acquire_profile_dir()
    command = [
        soffice,
        "--headless",
        "--invisible",
        "--norestore",
        "--nolockcheck",
        "--nodefault",
        "--nofirststartwizard",
        f"-env:UserInstallation={profile_dir.resolve().as_uri()}",
        "--convert-to",
        "pdf",
        "--outdir",
        str(output_dir),
    ] + [str(source) for source in sources]

    try:
        result = subprocess.run(
            command,
            capture_output=True,
            text=True,
            timeout=timeout,
            creationflags=_no_window_flags(),
        )
    except subprocess.TimeoutExpired:
        raise ConversionError(
            f"Conversion timed out after {timeout} seconds. "
            "The document may be too large or corrupted."
        ) from None
    except OSError as exc:
        raise ConversionError(f"Could not start the PDF engine: {exc}") from exc
    finally:
        _release_profile_dir(profile_dir)
    return result


def _outputs_for(sources: list[Path], output_dir: Path, result) -> list[Path]:
    """Check that LibreOffice produced one PDF per source, in order."""
    outputs: list[Path] = []
    for source in sources:
        expected = output_dir / f"{source.stem}.pdf"
        if expected.is_file() and expected.stat().st_size > 0:
            outputs.append(expected)
    if len(outputs) != len(sources):
        detail = (result.stderr or result.stdout or "").strip().splitlines()
        reason = detail[-1] if detail else f"exit code {result.returncode}"
        raise ConversionError(
            "The document could not be converted. It may be corrupted, "
            "password-protected, or in a format LibreOffice cannot read. "
            f"Details: {reason[:300]}"
        )
    return outputs


def _convert_many(sources: list[Path], output_dir: Path, timeout: int) -> list[Path]:
    if not sources:
        return []
    result = _run_lo_command(sources, output_dir, timeout)
    return _outputs_for(sources, output_dir, result)


if __name__ == "__main__":  # manual smoke test: python converter.py file.docx
    from dotenv import load_dotenv

    load_dotenv()
    if len(sys.argv) != 2:
        raise SystemExit("usage: python converter.py <document>")
    src = Path(sys.argv[1])
    out = Path(".").resolve()
    print(convert_to_pdf(src, out))
