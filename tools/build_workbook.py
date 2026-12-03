#!/usr/bin/env python3
"""Build the Spreadtracker workbook from a classic 4-channel .mod file.

The workbook is a *data/UI prototype*: it imports the module's order list,
patterns and sample headers into worksheets, embeds sample bytes as base64 in
a hidden sheet, and ships VBA source files separately for import into a
macro-enabled workbook.

Usage:
    python tools/build_workbook.py \
        --mod tests/fixtures/space_debris.mod \
        --out workbook/spreadtracker.xlsx
    python tools/build_workbook.py \
        --mod tests/fixtures/space_debris.mod \
        --out workbook/spreadtracker.ods
"""

from __future__ import annotations

import argparse
import base64
import math
import sys
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from spreadtracker.model import (
    BASE64_CHUNK_CHARS,
    DEFAULT_WAV,
    EFFECT_FILL_COLORS,
    EFFECT_INFO,
    EFFECT_SUB_INFO,
    INSTRUMENT_FIRST_ROW,
    ORDER_FIRST_ROW,
    PATTERN_BLOCK_ROWS,
    PATTERN_FIRST_DATA_ROW,
    PATTERN_FIRST_HEADER_ROW,
    PROJECT_NAME,
    Module,
    format_cell,
    parse_mod,
)
from spreadtracker.ods import build_ods

DEFAULT_WORKBOOK = Path("workbook/spreadtracker.xlsx")

_XLSX_STYLES: dict[str, object] | None = None


def _styles() -> dict[str, object]:
    global _XLSX_STYLES
    if _XLSX_STYLES is not None:
        return _XLSX_STYLES

    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="B7C9E2")
    _XLSX_STYLES = {
        "HEADER_FILL": PatternFill("solid", fgColor="1F4E78"),
        "SUBHEADER_FILL": PatternFill("solid", fgColor="D9E2F3"),
        "BLOCK_FILL": PatternFill("solid", fgColor="2F5597"),
        "TITLE_FONT": Font(bold=True, size=14, color="FFFFFF"),
        "HEADER_FONT": Font(bold=True, color="FFFFFF"),
        "MONO_FONT": Font(name="Consolas", size=10),
        "LABEL_FONT": Font(bold=True),
        "BORDER": Border(left=thin, right=thin, top=thin, bottom=thin),
        "EFFECT_FILLS": {
            code: PatternFill("solid", fgColor=color)
            for code, color in EFFECT_FILL_COLORS.items()
        },
        "Alignment": Alignment,
        "Font": Font,
        "PatternFill": PatternFill,
    }
    return _XLSX_STYLES


def style_title(ws, cell_range: str, text: str) -> None:
    st = _styles()
    ws.merge_cells(cell_range)
    cell = ws[cell_range.split(":")[0]]
    cell.value = text
    cell.fill = st["HEADER_FILL"]
    cell.font = st["TITLE_FONT"]
    cell.alignment = st["Alignment"](horizontal="left", vertical="center")
    ws.row_dimensions[cell.row].height = 24


def style_header_row(ws, row: int, first_col: int, last_col: int) -> None:
    st = _styles()
    align = st["Alignment"](horizontal="center", vertical="center")
    for col in range(first_col, last_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = st["HEADER_FILL"]
        cell.font = st["HEADER_FONT"]
        cell.alignment = align
        cell.border = st["BORDER"]


def add_defined_name(wb, name: str, attr_text: str) -> None:
    from openpyxl.workbook.defined_name import DefinedName

    wb.defined_names.add(DefinedName(name, attr_text=attr_text))


def build_start_sheet(wb, mod: Module, out_path: Path) -> None:
    st = _styles()
    ws = wb.active
    ws.title = "StartHere"
    style_title(ws, "A1:F1", f"{PROJECT_NAME.upper()} — WORKBOOK PROTOTYPE")

    rows: list[tuple[str, str]] = [
        ("Source module", f"{mod.title}.mod  ·  {mod.signature}  ·  4 channels"),
        ("Generated workbook", out_path.name),
        ("Goal", "Use an Excel or Calc grid as a Protracker-style pattern editor, rendering audio to WAV or exporting .mod."),
        ("Sheets", "Song = settings/order list · Patterns = pattern grid · Instruments = sample headers · Effects = command reference · SampleData = embedded PCM (hidden)."),
        ("To play (Excel)", "Import vba/TrackerCore.bas and vba/AudioRender.bas into the VBA editor, save as .xlsm, enable macros, and run RenderAndPlay."),
        ("To play (Calc)", "Open workbook/spreadtracker.ods directly with embedded macros (RenderAndPlay / RenderWav / StopPlayback / ExportMod), or copy calc/Spreadtracker.py and spreadtracker/ into Scripts/python for .xlsx. See README.md."),
        ("Current renderer", "Tick-driven renderer: note triggers, signed 8-bit samples, linear interpolation, one-shot handling for 2-byte MOD loop headers, arpeggio (0xx), portamento (1xx/2xx/3xx/5xx), vibrato (4xx/6xx), tremolo (7xx), sample offsets (9xx), volume slides (5xx/6xx/Axx), Bxx/Dxx navigation, Cxx volume, common E subcommands, and Fxx speed/tempo."),
        ("Timing", "Protracker timing: ticks/sec = BPM * 2 / 5. Rows advance once per Speed ticks; Fxx changes take effect immediately."),
        ("Sample numbers", "Shown as two-digit decimal values in the grid (not hexadecimal) to reduce ambiguity."),
        ("Rebuild", f"python tools/build_workbook.py --mod tests/fixtures/space_debris.mod --out {DEFAULT_WORKBOOK}"),
        ("Platform", "Playback requires Windows desktop Excel with macros enabled; Excel for the web cannot run VBA. LibreOffice Calc runs cross-platform via .ods or user Python scripts."),
    ]
    for i, (label, value) in enumerate(rows, start=3):
        ws.cell(row=i, column=1, value=label).font = st["LABEL_FONT"]
        ws.cell(row=i, column=2, value=value).alignment = st["Alignment"](wrap_text=True, vertical="top")
        ws.row_dimensions[i].height = 30 if len(value) > 90 else 18

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 105
    ws.freeze_panes = "A3"


def build_song_sheet(wb, mod: Module) -> None:
    from openpyxl.worksheet.hyperlink import Hyperlink

    st = _styles()
    ws = wb.create_sheet("Song")
    style_title(ws, "A1:D1", "SONG / PLAYBACK SETTINGS")

    headers = ["Setting", "Value", "Notes"]
    for col, text in enumerate(headers, start=1):
        ws.cell(row=3, column=col, value=text)
    style_header_row(ws, 3, 1, 3)

    used_samples = sum(1 for s in mod.samples if s.used)
    settings: list[tuple[str, object, str]] = [
        ("Title", mod.title, "From module header"),
        ("Signature", mod.signature, "Classic 4-channel Protracker module"),
        ("Tempo (BPM)", 125, "Named range: TempoBPM. Protracker default."),
        ("Speed (ticks/row)", 6, "Named range: SpeedTicks. Protracker default."),
        ("Output sample rate", 22050, "Named range: SampleRateHz. Lower rate keeps prototype renders small."),
        ("Render orders", min(8, mod.song_length), "Named range: RenderOrders. Increase to render more of the song."),
        ("WAV output path", DEFAULT_WAV, "Named range: WavOutPath. Relative paths resolve beside the workbook."),
        ("Source .mod path", "tests\\fixtures\\space_debris.mod", "Named range: ModSourcePath. Required only for sample bytes if SampleData is removed."),
        ("Song length (orders)", mod.song_length, "Named range: SongLength."),
        ("Restart position", mod.restart, "255 means no restart."),
        ("Pattern count", len(mod.patterns), "Inferred from file length and sample sizes."),
        ("Samples with data", used_samples, "31 sample slots exist in a classic MOD."),
        ("All-song duration (s)", "=B12*64*B7*5/(B6*2)", "Estimated from current tempo and speed."),
        ("Render duration (s)", "=B9*64*B7*5/(B6*2)", "Estimated for RenderOrders."),
        ("Render duration (mm:ss)", '=TEXT(B17/86400,"mm:ss")', "Convenience display."),
    ]
    note_align = st["Alignment"](wrap_text=True, vertical="top")
    for i, (label, value, note) in enumerate(settings, start=4):
        ws.cell(row=i, column=1, value=label).font = st["LABEL_FONT"]
        ws.cell(row=i, column=2, value=value)
        ws.cell(row=i, column=3, value=note).alignment = note_align
        ws.cell(row=i, column=2).fill = st["SUBHEADER_FILL"]

    ws["B16"].number_format = "0.0"
    ws["B17"].number_format = "0.0"

    order_title_row = 21
    style_title(ws, f"A{order_title_row}:E{order_title_row}", "ORDER LIST — SEQUENCE OF PATTERNS")
    order_headers = ["Position", "Pattern", "Times used", "Sheet row", "Jump"]
    for col, text in enumerate(order_headers, start=1):
        ws.cell(row=order_title_row + 1, column=col, value=text)
    style_header_row(ws, order_title_row + 1, 1, 5)

    zebra_fill = st["PatternFill"]("solid", fgColor="F4F7FB")
    link_font = st["Font"](color="0563C1", underline="single")
    usage = Counter(mod.order[: mod.song_length])
    for i, pattern_index in enumerate(mod.order[: mod.song_length]):
        row = ORDER_FIRST_ROW + i
        cell_row = PATTERN_FIRST_HEADER_ROW + pattern_index * PATTERN_BLOCK_ROWS
        ws.cell(row=row, column=1, value=i)
        ws.cell(row=row, column=2, value=pattern_index)
        ws.cell(row=row, column=3, value=usage[pattern_index])
        ws.cell(row=row, column=4, value=cell_row)
        jump = ws.cell(row=row, column=5, value=f"Open P{pattern_index:02d}")
        jump.hyperlink = Hyperlink(
            ref=jump.coordinate,
            location=f"'Patterns'!A{cell_row}",
            display=jump.value,
            tooltip=f"Go to pattern {pattern_index:02d}",
        )
        jump.font = link_font
        if i % 2 == 1:
            for col in range(1, 6):
                ws.cell(row=row, column=col).fill = zebra_fill

    add_defined_name(wb, "TempoBPM", "Song!$B$6")
    add_defined_name(wb, "SpeedTicks", "Song!$B$7")
    add_defined_name(wb, "SampleRateHz", "Song!$B$8")
    add_defined_name(wb, "RenderOrders", "Song!$B$9")
    add_defined_name(wb, "WavOutPath", "Song!$B$10")
    add_defined_name(wb, "ModSourcePath", "Song!$B$11")
    add_defined_name(wb, "SongLength", "Song!$B$12")
    add_defined_name(wb, "OrderTable", f"Song!$A${ORDER_FIRST_ROW}:$E${ORDER_FIRST_ROW + mod.song_length - 1}")

    widths = {"A": 24, "B": 28, "C": 62, "D": 12, "E": 14}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A4"


def build_patterns_sheet(wb, mod: Module) -> None:
    st = _styles()
    ws = wb.create_sheet("Patterns")
    style_title(ws, "A1:F1", f"PATTERNS — {len(mod.patterns)} PATTERNS, 64 ROWS, 4 CHANNELS")
    ws["A2"] = "Cell format: NOTE SAM EFF  ·  e.g. C-3 07 C40  ·  --- -- ... = empty  ·  sample numbers are decimal."
    ws["A3"] = "Each pattern block is 66 rows: header, column labels, then rows 00-3F. Effect colours follow the Effects sheet."
    note_font = st["Font"](italic=True, color="404040")
    ws["A2"].font = note_font
    ws["A3"].font = note_font

    beat_fill = st["PatternFill"]("solid", fgColor="E2EFDA")
    odd_fill = st["PatternFill"]("solid", fgColor="F7F7F7")
    plain_note_fill = st["PatternFill"]("solid", fgColor="FFF2CC")
    time_font = st["Font"](size=9, color="808080")
    center_align = st["Alignment"](horizontal="center")

    for p, pattern in enumerate(mod.patterns):
        header_row = PATTERN_FIRST_HEADER_ROW + p * PATTERN_BLOCK_ROWS
        col_header_row = header_row + 1
        used_at = [i for i, v in enumerate(mod.order[: mod.song_length]) if v == p]
        label = f"PATTERN {p:02d}"
        if used_at:
            preview = ", ".join(str(v) for v in used_at[:10])
            if len(used_at) > 10:
                preview += ", ..."
            label += f"   ·   used at order positions: {preview}"

        ws.merge_cells(start_row=header_row, start_column=1, end_row=header_row, end_column=6)
        cell = ws.cell(row=header_row, column=1, value=label)
        cell.fill = st["BLOCK_FILL"]
        cell.font = st["HEADER_FONT"]
        cell.alignment = st["Alignment"](vertical="center")
        ws.row_dimensions[header_row].height = 20

        for col, text in enumerate(["Row", "Ch 1", "Ch 2", "Ch 3", "Ch 4", "Time (s)"], start=1):
            ws.cell(row=col_header_row, column=col, value=text)
        style_header_row(ws, col_header_row, 1, 6)

        for r in range(64):
            out_row = col_header_row + 1 + r
            row_cell = ws.cell(row=out_row, column=1, value=f"{r:02X}")
            row_cell.font = st["MONO_FONT"]
            row_cell.alignment = center_align
            if r % 4 == 0:
                row_cell.fill = beat_fill
            elif r % 2 == 1:
                row_cell.fill = odd_fill

            for c in range(4):
                note_cell = mod.patterns[p][r][c]
                value = format_cell(note_cell)
                target = ws.cell(row=out_row, column=2 + c, value=value)
                target.font = st["MONO_FONT"]
                target.alignment = center_align
                target.border = st["BORDER"]
                if note_cell.effect or note_cell.param:
                    target.fill = st["EFFECT_FILLS"][note_cell.effect]
                elif note_cell.period:
                    target.fill = plain_note_fill

            time_cell = ws.cell(
                row=out_row,
                column=6,
                value=f"=({r}*SpeedTicks*5)/(TempoBPM*2)",
            )
            time_cell.number_format = "0.000"
            time_cell.font = time_font

    for col, width in {"A": 7, "B": 13, "C": 13, "D": 13, "E": 13, "F": 11}.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "B6"


def build_instruments_sheet(wb, mod: Module) -> None:
    st = _styles()
    ws = wb.create_sheet("Instruments")
    style_title(ws, "A1:I1", "INSTRUMENTS / SAMPLE HEADERS")
    headers = [
        "#", "Name", "Bytes", "Finetune", "Volume",
        "Repeat start", "Repeat length", "Used", "Base64 chunks",
    ]
    for col, text in enumerate(headers, start=1):
        ws.cell(row=3, column=col, value=text)
    style_header_row(ws, 3, 1, len(headers))

    unused_font = st["Font"](color="A6A6A6")
    unreferenced_fill = st["PatternFill"]("solid", fgColor="FFF2CC")
    usage = Counter(
        cell.sample
        for pattern in mod.patterns
        for row in pattern
        for cell in row
        if cell.sample
    )
    for sample in mod.samples:
        row = INSTRUMENT_FIRST_ROW + sample.index - 1
        chunks = math.ceil(len(base64.b64encode(sample.data)) / BASE64_CHUNK_CHARS) if sample.used else 0
        values = [
            sample.index,
            sample.name,
            sample.length,
            sample.finetune,
            sample.volume,
            sample.repeat_start,
            sample.repeat_length,
            usage.get(sample.index, 0),
            chunks,
        ]
        for col, value in enumerate(values, start=1):
            cell = ws.cell(row=row, column=col, value=value)
            cell.border = st["BORDER"]
        if not sample.used:
            for col in range(1, len(headers) + 1):
                ws.cell(row=row, column=col).font = unused_font
        elif usage.get(sample.index, 0) == 0:
            ws.cell(row=row, column=8).fill = unreferenced_fill

    add_defined_name(wb, "InstrumentTable", f"Instruments!$A$4:$I${INSTRUMENT_FIRST_ROW + 30}")
    for col, width in {"A": 5, "B": 24, "C": 12, "D": 10, "E": 9, "F": 13, "G": 14, "H": 8, "I": 14}.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A4"


def build_effects_sheet(wb) -> None:
    st = _styles()
    ws = wb.create_sheet("Effects")
    style_title(ws, "A1:D1", "EFFECT COMMAND REFERENCE")
    headers = ["Code", "Name", "Description", "Renderer status"]
    for col, text in enumerate(headers, start=1):
        ws.cell(row=3, column=col, value=text)
    style_header_row(ws, 3, 1, 4)

    code_font = st["Font"](bold=True, name="Consolas")
    desc_align = st["Alignment"](wrap_text=True, vertical="top")
    row = 4
    for code, name, description, status in EFFECT_INFO:
        for col, value in enumerate([code, name, description, status], start=1):
            ws.cell(row=row, column=col, value=value).border = st["BORDER"]
        ws.cell(row=row, column=1).font = code_font
        ws.cell(row=row, column=3).alignment = desc_align
        ws.row_dimensions[row].height = 28
        row += 1

    row += 1
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    ws.cell(row=row, column=1, value="E-SUBCOMMANDS").fill = st["BLOCK_FILL"]
    ws.cell(row=row, column=1).font = st["HEADER_FONT"]
    row += 1
    for col, text in enumerate(["Code", "Name", "Description", "Renderer status"], start=1):
        ws.cell(row=row, column=col, value=text)
    style_header_row(ws, row, 1, 4)
    row += 1
    for code, name, description, status in EFFECT_SUB_INFO:
        for col, value in enumerate([code, name, description, status], start=1):
            ws.cell(row=row, column=col, value=value).border = st["BORDER"]
        ws.cell(row=row, column=1).font = code_font
        ws.cell(row=row, column=3).alignment = desc_align
        ws.row_dimensions[row].height = 26
        row += 1

    for col, width in {"A": 9, "B": 26, "C": 70, "D": 16}.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A4"


def build_sample_data_sheet(wb, mod: Module) -> None:
    st = _styles()
    ws = wb.create_sheet("SampleData")
    for col, text in enumerate(["Sample", "Chunk", "Base64"], start=1):
        ws.cell(row=1, column=col, value=text)
    style_header_row(ws, 1, 1, 3)

    row = 2
    for sample in mod.samples:
        if not sample.used:
            continue
        encoded = base64.b64encode(sample.data).decode("ascii")
        for chunk_index, start in enumerate(range(0, len(encoded), BASE64_CHUNK_CHARS)):
            ws.cell(row=row, column=1, value=sample.index)
            ws.cell(row=row, column=2, value=chunk_index)
            ws.cell(row=row, column=3, value=encoded[start : start + BASE64_CHUNK_CHARS]).font = st["MONO_FONT"]
            row += 1

    add_defined_name(wb, "SampleDataTable", f"SampleData!$A$1:$C${max(row - 1, 1)}")
    for col, width in {"A": 9, "B": 9, "C": 105}.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"
    ws.sheet_state = "hidden"


def build_workbook(
    mod: Module,
    out_path: Path,
    *,
    fmt: str = "auto",
    embed_scripts: bool = True,
) -> None:
    chosen = fmt
    if chosen == "auto":
        chosen = "ods" if out_path.suffix.lower() == ".ods" else "xlsx"
    if chosen == "ods":
        build_ods(mod, out_path, embed_scripts=embed_scripts)
        return

    from openpyxl import Workbook

    wb = Workbook()
    build_start_sheet(wb, mod, out_path)
    build_song_sheet(wb, mod)
    build_patterns_sheet(wb, mod)
    build_instruments_sheet(wb, mod)
    build_effects_sheet(wb)
    build_sample_data_sheet(wb, mod)

    wb.properties.title = f"{PROJECT_NAME} prototype — {mod.title}"
    wb.properties.subject = f"{PROJECT_NAME} — a spreadsheet-based Protracker-style music tracker"
    wb.properties.description = "Generated by tools/build_workbook.py from a classic 4-channel MOD file."
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--mod",
        type=Path,
        default=Path("tests/fixtures/space_debris.mod"),
        help="Path to a classic 4-channel Protracker module.",
    )
    parser.add_argument(
        "--out",
        type=Path,
        default=DEFAULT_WORKBOOK,
        help="Output .xlsx or .ods path.",
    )
    parser.add_argument(
        "--format",
        choices=("auto", "xlsx", "ods"),
        default="auto",
        help="Output format (default: inferred from --out extension).",
    )
    parser.add_argument(
        "--no-embed-scripts",
        action="store_true",
        help="When building .ods, omit embedded LibreOffice Python macros.",
    )
    args = parser.parse_args()

    mod = parse_mod(args.mod)
    build_workbook(
        mod,
        args.out,
        fmt=args.format,
        embed_scripts=not args.no_embed_scripts,
    )
    print(
        f"Wrote {args.out}: {mod.title!r}, {mod.signature}, "
        f"{mod.song_length} orders, {len(mod.patterns)} patterns, "
        f"{sum(1 for s in mod.samples if s.used)} samples."
    )


if __name__ == "__main__":
    main()
