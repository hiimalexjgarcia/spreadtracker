#!/usr/bin/env python3
"""Sanity-check a generated `.xlsx` or `.ods` workbook against its source MOD file."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from spreadtracker.model import Module, format_cell, parse_mod
from spreadtracker.ods import OdsDocument

EXPECTED_SHEETS = ["StartHere", "Song", "Patterns", "Instruments", "Effects", "SampleData"]
REQUIRED_NAMES = {
    "TempoBPM",
    "SpeedTicks",
    "SampleRateHz",
    "RenderOrders",
    "WavOutPath",
    "ModSourcePath",
    "SongLength",
    "OrderTable",
    "InstrumentTable",
    "SampleDataTable",
}


def _verify_xlsx(mod: Module, workbook_path: Path) -> None:
    from openpyxl import load_workbook

    wb = load_workbook(workbook_path, data_only=False)

    assert wb.sheetnames == EXPECTED_SHEETS, wb.sheetnames
    assert wb["SampleData"].sheet_state == "hidden"

    song = wb["Song"]
    assert song["B4"].value == mod.title
    assert song["B5"].value == mod.signature
    assert song["B12"].value == mod.song_length
    assert song["B14"].value == len(mod.patterns)
    assert song["A23"].value == 0
    assert song["B23"].value == mod.order[0]

    assert REQUIRED_NAMES.issubset(set(wb.defined_names)), sorted(
        REQUIRED_NAMES - set(wb.defined_names)
    )

    patterns = wb["Patterns"]
    assert str(patterns["A4"].value).startswith("PATTERN 00")
    assert patterns["B6"].value == format_cell(mod.patterns[0][0][0])
    assert patterns["E6"].value == format_cell(mod.patterns[0][0][3])

    instruments = wb["Instruments"]
    assert instruments["B4"].value == mod.samples[0].name
    assert instruments["C4"].value == mod.samples[0].length

    assert wb["SampleData"]["A2"].value == 1
    assert wb["SampleData"]["C2"].value


def _verify_ods(mod: Module, workbook_path: Path, *, allow_no_scripts: bool) -> None:
    doc = OdsDocument(workbook_path)

    assert doc.sheet_names == EXPECTED_SHEETS, doc.sheet_names
    assert "SampleData" in doc.hidden_sheets

    song = doc.Sheets.getByName("Song")
    assert song.getCellByPosition(1, 3).getString() == mod.title
    assert song.getCellByPosition(1, 4).getString() == mod.signature
    assert int(song.getCellByPosition(1, 11).getValue()) == mod.song_length
    assert int(song.getCellByPosition(1, 13).getValue()) == len(mod.patterns)
    assert int(song.getCellByPosition(0, 22).getValue()) == 0
    assert int(song.getCellByPosition(1, 22).getValue()) == mod.order[0]

    assert REQUIRED_NAMES.issubset(set(doc.named_ranges)), sorted(
        REQUIRED_NAMES - set(doc.named_ranges)
    )

    patterns = doc.Sheets.getByName("Patterns")
    assert patterns.getCellByPosition(0, 3).getString().startswith("PATTERN 00")
    assert patterns.getCellByPosition(1, 5).getString() == format_cell(mod.patterns[0][0][0])
    assert patterns.getCellByPosition(4, 5).getString() == format_cell(mod.patterns[0][0][3])

    instruments = doc.Sheets.getByName("Instruments")
    assert instruments.getCellByPosition(1, 3).getString() == mod.samples[0].name
    assert int(instruments.getCellByPosition(2, 3).getValue()) == mod.samples[0].length

    sample_data = doc.Sheets.getByName("SampleData")
    assert int(sample_data.getCellByPosition(0, 1).getValue()) == 1
    assert sample_data.getCellByPosition(2, 1).getString()

    if not allow_no_scripts:
        expected_scripts = {
            "Scripts/python/Spreadtracker.py",
            "Scripts/python/pythonpath/spreadtracker/calc.py",
        }
        assert expected_scripts.issubset(doc.embedded_files), sorted(
            expected_scripts - doc.embedded_files
        )
        assert expected_scripts.issubset(doc.manifest_paths), sorted(
            expected_scripts - doc.manifest_paths
        )


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--mod", type=Path, default=Path("tests/fixtures/space_debris.mod"))
    parser.add_argument("--workbook", type=Path, default=Path("workbook/spreadtracker.xlsx"))
    parser.add_argument(
        "--allow-no-scripts",
        action="store_true",
        help="Skip embedded LibreOffice Python script checks when verifying an .ods workbook.",
    )
    args = parser.parse_args()

    mod = parse_mod(args.mod)
    if args.workbook.suffix.lower() == ".ods":
        _verify_ods(mod, args.workbook, allow_no_scripts=args.allow_no_scripts)
    else:
        _verify_xlsx(mod, args.workbook)

    print(
        f"OK: {args.workbook} matches {args.mod} "
        f"({len(mod.patterns)} patterns, {mod.song_length} orders)."
    )


if __name__ == "__main__":
    main()
