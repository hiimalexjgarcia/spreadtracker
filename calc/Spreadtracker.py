"""LibreOffice Calc Python macro entry points for Spreadtracker.

Install this file together with the ``spreadtracker`` package in your
LibreOffice Python scripts directory. See README.md for details.
"""

from __future__ import annotations

import os
import sys
from pathlib import Path
from urllib.parse import unquote, urlparse

# LibreOffice's script browser expects bare function names here, so this is
# assigned at the bottom of the file after the functions are defined.
_core = None


def _local_path(value: str) -> Path:
    """Accept either a filesystem path or a LibreOffice file:// URL."""
    if value.startswith("file:"):
        path = unquote(urlparse(value).path)
        if os.name == "nt" and path.startswith("/"):
            path = path[1:]
        return Path(path)
    return Path(value)


def _ensure_import_path(document=None) -> None:
    """Add the macro's own directory (or embedded .ods zipimport root) to sys.path.

    LibreOffice executes Python macro modules without ``__file__`` set during
    module import, and document-embedded scripts use ``vnd.sun.star.tdoc`` URLs.
    """
    candidates: list[Path] = []
    script_file = globals().get("__file__")
    if script_file and not str(script_file).startswith("vnd.sun.star."):
        candidates.append(_local_path(str(script_file)).parent)
    if os.environ.get("SPREADTRACKER_ROOT"):
        candidates.append(Path(os.environ["SPREADTRACKER_ROOT"]))

    doc = document
    if doc is None:
        try:
            doc = _document()
        except Exception:
            doc = None
    if doc is not None:
        try:
            url = str(doc.getURL() or "")
        except Exception:
            url = ""
        if url.startswith("file:"):
            doc_path = _local_path(url)
            if doc_path.is_file():
                candidates.append(doc_path / "Scripts" / "python" / "pythonpath")

    for candidate in candidates:
        if str(candidate) not in sys.path:
            sys.path.insert(0, str(candidate))


def _core_module(document=None):
    global _core
    if _core is None:
        _ensure_import_path(document=document)
        from spreadtracker import calc as core  # noqa: PLC0415

        _core = core
    return _core


def _document():
    return XSCRIPTCONTEXT.getDocument()  # noqa: F821  (injected by LibreOffice)


def RenderAndPlay(document=None) -> str:
    """Render the open workbook and start playback."""
    doc = document if document is not None else _document()
    return _core_module(doc).render_and_play(doc)


def RenderWav(document=None) -> str:
    """Render the open workbook to WAV without playing it."""
    doc = document if document is not None else _document()
    return _core_module(doc).render_wav(doc)


def ExportMod(document=None, out_path=None) -> str:
    """Export the open workbook back to a 4-channel Protracker .mod file."""
    doc = document if document is not None else _document()
    return _core_module(doc).export_mod(doc, out_path=out_path)


def StopPlayback() -> None:
    """Stop the last playback started by RenderAndPlay."""
    _core_module().stop_playback()


# Must use bare names, not strings, for LibreOffice's macro browser.
g_exportedScripts = RenderAndPlay, RenderWav, StopPlayback, ExportMod
