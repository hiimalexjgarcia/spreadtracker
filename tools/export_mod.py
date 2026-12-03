#!/usr/bin/env python3
"""Export a Spreadtracker `.xlsx` or `.ods` workbook back to a 4-channel `.mod` file."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from spreadtracker.calc import load_module
from spreadtracker.model import write_mod
from spreadtracker.ods import OdsDocument


class _XlsxCell:
    def __init__(self, value: object = None):
        self.value = value

    def getString(self) -> str:
        return "" if self.value is None else str(self.value)

    def getValue(self) -> float:
        if self.value is None or self.value == "":
            return 0.0
        if isinstance(self.value, str) and self.value.startswith("="):
            return 0.0
        try:
            return float(self.value)
        except (TypeError, ValueError):
            return 0.0


class _XlsxSheet:
    def __init__(self, cells: dict[tuple[int, int], object]):
        self._cells = cells

    def getCellByPosition(self, column: int, row: int) -> _XlsxCell:
        return _XlsxCell(self._cells.get((column, row)))


class _XlsxSheets:
    def __init__(self, sheets: dict[str, _XlsxSheet]):
        self._sheets = sheets

    def getByName(self, name: str) -> _XlsxSheet:
        return self._sheets[name]


class _XlsxDocument:
    """Minimal UNO-shaped reader backed by openpyxl for `.xlsx` export."""

    def __init__(self, workbook_path: Path):
        from openpyxl import load_workbook

        wb = load_workbook(workbook_path, data_only=False)
        sheets: dict[str, _XlsxSheet] = {}
        for worksheet in wb.worksheets:
            cells: dict[tuple[int, int], object] = {}
            for row in worksheet.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        cells[(cell.column - 1, cell.row - 1)] = cell.value
            sheets[worksheet.title] = _XlsxSheet(cells)
        self.Sheets = _XlsxSheets(sheets)
        self._url = workbook_path.resolve().as_uri()

    def getURL(self) -> str:
        return self._url


def load_workbook_document(workbook_path: Path):
    if workbook_path.suffix.lower() == ".ods":
        return OdsDocument(workbook_path)
    return _XlsxDocument(workbook_path)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--workbook",
        type=Path,
        default=Path("workbook/spreadtracker.xlsx"),
        help="Input .xlsx or .ods workbook.",
    )
    parser.add_argument(
        "--out",
        type=Path,
        default=None,
        help="Output .mod path (default: beside --workbook with .mod suffix).",
    )
    args = parser.parse_args()

    out_path = args.out if args.out is not None else args.workbook.with_suffix(".mod")
    doc = load_workbook_document(args.workbook)
    module = load_module(doc)
    written = write_mod(module, out_path)
    print(
        f"Wrote {written}: {module.title!r}, {module.signature}, "
        f"{module.song_length} orders, {len(module.patterns)} patterns, "
        f"{sum(1 for sample in module.samples if sample.used)} samples."
    )


if __name__ == "__main__":
    main()
