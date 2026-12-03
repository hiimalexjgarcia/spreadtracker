#!/usr/bin/env python3
"""Live LibreOffice Calc check for the Spreadtracker Python macros.

Verifies both:
- ``user`` mode: installs the Calc macro and shared package into a temporary
  user profile, opens ``spreadtracker.xlsx``, and runs ``RenderWav``,
  ``ExportMod``, ``RenderAndPlay``, and ``StopPlayback``.
- ``embedded`` mode: uses an empty user profile (no user scripts installed),
  opens ``spreadtracker.ods`` with macros enabled, and runs the same macros from
  ``location=document``.

This needs LibreOffice with Python script provider support and the `uno` module
available to the Python interpreter used to run this script.
"""

from __future__ import annotations

import argparse
import shutil
import socket
import subprocess
import sys
import tempfile
import time
import wave
from pathlib import Path

import uno
from com.sun.star.beans import PropertyValue

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from spreadtracker.model import parse_mod

DEFAULT_WORKBOOK = ROOT / "workbook" / "spreadtracker.xlsx"
DEFAULT_ODS = ROOT / "workbook" / "spreadtracker.ods"
MACRO_SOURCE = ROOT / "calc" / "Spreadtracker.py"
PACKAGE_SOURCE = ROOT / "spreadtracker"


def script_urls(location: str) -> dict[str, str]:
    return {
        name: f"vnd.sun.star.script:Spreadtracker.py${name}?language=Python&location={location}"
        for name in ("RenderWav", "ExportMod", "RenderAndPlay", "StopPlayback")
    }


def property_value(name: str, value: object) -> PropertyValue:
    prop = PropertyValue()
    prop.Name = name
    prop.Value = value
    return prop


def free_port() -> int:
    with socket.socket() as sock:
        sock.bind(("127.0.0.1", 0))
        return int(sock.getsockname()[1])


def connect_to_libreoffice(port: int, timeout: float = 45.0):
    local_context = uno.getComponentContext()
    resolver = local_context.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", local_context
    )
    deadline = time.monotonic() + timeout
    last_error: Exception | None = None
    while time.monotonic() < deadline:
        try:
            return resolver.resolve(
                f"uno:socket,host=127.0.0.1,port={port};urp;"
                "StarOffice.ComponentContext"
            )
        except Exception as exc:  # LibreOffice is still starting.
            last_error = exc
            time.sleep(0.25)
    raise RuntimeError(f"Could not connect to LibreOffice: {last_error}")


def set_song_cells(doc, wav_path: Path) -> str:
    sheet = doc.Sheets.getByName("Song")
    title = sheet.getCellByPosition(1, 3).getString()
    sheet.getCellByPosition(1, 7).setValue(8000)  # B8: sample rate
    sheet.getCellByPosition(1, 8).setValue(1)  # B9: render one order
    sheet.getCellByPosition(1, 9).setString(str(wav_path))  # B10: WAV path
    sheet.getCellByPosition(1, 22).setValue(0)  # B23: first order = pattern 0
    return title


def verify_wav(path: Path) -> tuple[int, bool]:
    with wave.open(str(path), "rb") as wav:
        channels = wav.getnchannels()
        sample_width = wav.getsampwidth()
        rate = wav.getframerate()
        frames = wav.readframes(wav.getnframes())
    if channels != 1 or sample_width != 2 or rate != 8000:
        raise AssertionError(f"Unexpected WAV format: {channels}ch/{sample_width}B/{rate}Hz")
    return len(frames) // 2, any(byte != 0 for byte in frames)


def verify_mod(path: Path, expected_title: str) -> None:
    module = parse_mod(path)
    if module.title != expected_title:
        raise AssertionError(f"Unexpected exported MOD title: {module.title!r} != {expected_title!r}")
    if module.song_length <= 0 or not module.patterns or not any(s.used for s in module.samples):
        raise AssertionError("Exported MOD is missing song structure or sample data")


def run_live_check(
    workbook_src: Path,
    soffice: str,
    *,
    location: str,
    install_user_scripts: bool,
) -> None:
    workbook_src = workbook_src.resolve()
    if not workbook_src.is_file():
        raise SystemExit(f"Workbook not found: {workbook_src}")

    urls = script_urls(location)
    with tempfile.TemporaryDirectory(prefix="spreadtracker-calc-") as temp_dir:
        temp = Path(temp_dir)
        profile = temp / "profile"
        profile.mkdir(parents=True)
        if install_user_scripts:
            scripts = profile / "user" / "Scripts" / "python"
            scripts.mkdir(parents=True)
            shutil.copy2(MACRO_SOURCE, scripts / MACRO_SOURCE.name)
            shutil.copytree(PACKAGE_SOURCE, scripts / PACKAGE_SOURCE.name)

        workbook = temp / workbook_src.name
        shutil.copy2(workbook_src, workbook)

        wav_path = temp / "calc-live.wav"
        mod_path = temp / "calc-export.mod"
        port = free_port()
        command = [
            soffice,
            "--headless",
            "--invisible",
            "--nologo",
            "--nodefault",
            "--norestore",
            f"-env:UserInstallation={profile.as_uri()}",
            f"--accept=socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext",
        ]
        process = subprocess.Popen(command)
        desktop = None
        doc = None
        try:
            context = connect_to_libreoffice(port)
            desktop = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context
            )
            doc = desktop.loadComponentFromURL(
                uno.systemPathToFileUrl(str(workbook)),
                "_blank",
                0,
                (
                    property_value("Hidden", True),
                    property_value("ReadOnly", False),
                    property_value("MacroExecutionMode", 4),
                ),
            )
            if doc is None:
                raise RuntimeError("LibreOffice could not load the workbook")

            expected_title = set_song_cells(doc, wav_path)
            provider = doc.getScriptProvider()

            result = provider.getScript(urls["RenderWav"]).invoke((doc,), (), ())
            status = result[0] if isinstance(result, tuple) and result else result
            if not wav_path.is_file():
                raise RuntimeError(f"RenderWav did not create {wav_path}: {status}")
            sample_count, non_silent = verify_wav(wav_path)
            if not non_silent:
                raise AssertionError("Rendered WAV is silent")

            export_res = provider.getScript(urls["ExportMod"]).invoke(
                (doc, str(mod_path)), (), ()
            )
            export_status = export_res[0] if isinstance(export_res, tuple) and export_res else export_res
            if not mod_path.is_file():
                raise RuntimeError(f"ExportMod did not create {mod_path}: {export_status}")
            verify_mod(mod_path, expected_title)

            print(
                f"OK [{location}]: LibreOffice Calc macro rendered {sample_count} samples "
                f"and exported {mod_path.name} ({workbook_src.name})"
            )
            print(f"Render status: {status}")
            print(f"Export status: {export_status}")

            try:
                play_result = provider.getScript(urls["RenderAndPlay"]).invoke((doc,), (), ())
                play_status = (
                    play_result[0]
                    if isinstance(play_result, tuple) and play_result
                    else play_result
                )
                if not str(play_status).startswith(("Playing:", "Rendered,")):
                    raise AssertionError(f"Unexpected RenderAndPlay status: {play_status}")
                print(f"Play status: {play_status}")
            finally:
                provider.getScript(urls["StopPlayback"]).invoke((), (), ())
        finally:
            if doc is not None:
                try:
                    doc.close(True)
                except Exception:
                    pass
            if desktop is not None:
                try:
                    desktop.terminate()
                except Exception:
                    pass
            try:
                process.wait(timeout=10)
            except subprocess.TimeoutExpired:
                process.terminate()
                process.wait(timeout=10)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", type=Path, default=DEFAULT_WORKBOOK)
    parser.add_argument("--ods", type=Path, default=DEFAULT_ODS)
    parser.add_argument("--mode", choices=("user", "embedded", "both"), default="both")
    parser.add_argument("--soffice", default="soffice")
    args = parser.parse_args()

    if args.mode in ("user", "both"):
        run_live_check(
            args.workbook,
            args.soffice,
            location="user",
            install_user_scripts=True,
        )
    if args.mode in ("embedded", "both"):
        run_live_check(
            args.ods,
            args.soffice,
            location="document",
            install_user_scripts=False,
        )


if __name__ == "__main__":
    main()
