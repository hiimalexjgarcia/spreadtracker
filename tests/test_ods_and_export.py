"""Checks for native `.ods` generation, embedded macros, and `.mod` export."""

from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path

from spreadtracker import calc as calc_core
from spreadtracker.model import (
    Cell,
    Instrument,
    Module,
    RenderSettings,
    Sample,
    Song,
    parse_mod,
    serialize_mod,
    song_to_module,
    write_mod,
)
from spreadtracker.ods import ODS_MIMETYPE, OdsDocument, build_ods
from tests.fake_uno import FakeDocument
from tools.export_mod import load_workbook_document

ROOT = Path(__file__).resolve().parent.parent
FIXTURES = sorted((ROOT / "tests" / "fixtures").glob("*.mod"))
XLSX_WORKBOOK = ROOT / "workbook" / "spreadtracker.xlsx"
ODS_WORKBOOK = ROOT / "workbook" / "spreadtracker.ods"


class OdsAndExportTests(unittest.TestCase):
    def test_mod_round_trip_preserves_all_fixtures(self) -> None:
        for mod_path in FIXTURES:
            with self.subTest(module=mod_path.name):
                original = parse_mod(mod_path)
                raw = serialize_mod(original)
                with tempfile.TemporaryDirectory() as temp_dir:
                    out_path = Path(temp_dir) / mod_path.name
                    out_path.write_bytes(raw)
                    round_trip = parse_mod(out_path)

                self.assertEqual(round_trip.title, original.title)
                self.assertEqual(round_trip.signature, original.signature)
                self.assertEqual(round_trip.song_length, original.song_length)
                self.assertEqual(round_trip.restart, original.restart)
                self.assertEqual(round_trip.order, original.order)
                self.assertEqual(round_trip.patterns, original.patterns)
                self.assertEqual(
                    [(s.index, s.name, s.length, s.finetune, s.volume, s.repeat_start, s.repeat_length, s.data)
                     for s in round_trip.samples],
                    [(s.index, s.name, s.length, s.finetune, s.volume, s.repeat_start, s.repeat_length, s.data)
                     for s in original.samples],
                )

    def test_song_to_module_normalizes_edge_cases(self) -> None:
        patterns = [[[Cell() for _ in range(4)] for _ in range(64)] for _ in range(65)]
        song = Song(
            title="edge_case",
            order=[0, 64],
            patterns=patterns,
            instruments={
                1: Instrument(
                    name="odd_loop",
                    length=5,
                    finetune=3,
                    volume=64,
                    repeat_start=100,
                    repeat_length=100,
                ),
                2: Instrument(
                    name="unused_label",
                    length=0,
                    finetune=0,
                    volume=0,
                    repeat_start=0,
                    repeat_length=2,
                ),
            },
            sample_data={1: b"\x10\x20\x30\x40\x50"},
            settings=RenderSettings(),
        )

        module = song_to_module(song)
        self.assertEqual(module.signature, "M!K!")
        self.assertEqual(module.samples[0].length, 6)
        self.assertEqual(module.samples[0].data, b"\x10\x20\x30\x40\x50\x00")
        self.assertEqual(module.samples[0].repeat_start, 4)
        self.assertEqual(module.samples[0].repeat_length, 2)
        self.assertEqual(module.samples[1].name, "unused_label")
        self.assertEqual(module.samples[1].length, 0)
        self.assertEqual(module.samples[1].repeat_length, 2)

        with tempfile.TemporaryDirectory() as temp_dir:
            out_path = write_mod(song, Path(temp_dir) / "edge.mod")
            parsed = parse_mod(out_path)
        self.assertEqual(parsed.signature, "M!K!")
        self.assertEqual(len(parsed.patterns), 65)
        self.assertEqual(parsed.samples[0].data, b"\x10\x20\x30\x40\x50\x00")

    def test_ods_matches_xlsx_song_and_renders_identically(self) -> None:
        xlsx_doc = FakeDocument(XLSX_WORKBOOK)
        ods_doc = OdsDocument(ODS_WORKBOOK)

        xlsx_song = calc_core.load_song(xlsx_doc)
        ods_song = calc_core.load_song(ods_doc)

        self.assertEqual(ods_song.title, xlsx_song.title)
        self.assertEqual(ods_song.order, xlsx_song.order)
        self.assertEqual(ods_song.patterns, xlsx_song.patterns)
        self.assertEqual(ods_song.instruments, xlsx_song.instruments)
        self.assertEqual(ods_song.sample_data, xlsx_song.sample_data)
        self.assertEqual(ods_song.settings, xlsx_song.settings)

        xlsx_doc.Sheets.getByName("Song").cells[(1, 7)] = 8000
        xlsx_doc.Sheets.getByName("Song").cells[(1, 8)] = 1
        ods_doc.Sheets.getByName("Song").getCellByPosition(1, 7).setValue(8000)
        ods_doc.Sheets.getByName("Song").getCellByPosition(1, 8).setValue(1)

        with tempfile.TemporaryDirectory() as temp_dir:
            xlsx_wav = Path(calc_core.render_wav(xlsx_doc, out_path=Path(temp_dir) / "xlsx.wav"))
            ods_wav = Path(calc_core.render_wav(ods_doc, out_path=Path(temp_dir) / "ods.wav"))
            self.assertEqual(ods_wav.read_bytes(), xlsx_wav.read_bytes())

    def test_workbook_to_mod_round_trip_and_in_memory_edit(self) -> None:
        expected = parse_mod(ROOT / "tests" / "fixtures" / "space_debris.mod")
        for path in (XLSX_WORKBOOK, ODS_WORKBOOK):
            with self.subTest(workbook=path.name):
                doc = load_workbook_document(path)
                module = calc_core.load_module(doc)
                self.assertEqual(module.title, expected.title)
                self.assertEqual(module.signature, expected.signature)
                self.assertEqual(module.song_length, expected.song_length)
                self.assertEqual(module.restart, expected.restart)
                self.assertEqual(
                    module.order[: module.song_length],
                    expected.order[: expected.song_length],
                )
                self.assertEqual(module.patterns, expected.patterns)

        with tempfile.TemporaryDirectory() as temp_dir:
            tmp = Path(temp_dir)
            ods_copy = tmp / "edited.ods"
            ods_copy.write_bytes(ODS_WORKBOOK.read_bytes())
            doc = OdsDocument(ods_copy)
            doc.Sheets.getByName("Patterns").getCellByPosition(1, 5).setString("C-3 01 C40")
            exported = Path(calc_core.export_mod(doc))

            self.assertEqual(exported, ods_copy.with_suffix(".mod"))
            self.assertTrue(exported.is_file())
            self.assertEqual(
                doc.Sheets.getByName("StartHere").getCellByPosition(3, 2).getString(),
                f"Exported MOD: {exported}",
            )
            self.assertEqual(
                doc.Sheets.getByName("Song").getCellByPosition(1, 10).getString(),
                r"tests\fixtures\space_debris.mod",
            )
            parsed = parse_mod(exported)
            self.assertEqual(parsed.patterns[0][0][0], Cell(period=214, sample=1, effect=0xC, param=0x40))

    def test_ods_package_layout_scripts_and_odf_spaces(self) -> None:
        with zipfile.ZipFile(ODS_WORKBOOK, "r") as zf:
            infos = zf.infolist()
            self.assertEqual(infos[0].filename, "mimetype")
            self.assertEqual(infos[0].compress_type, zipfile.ZIP_STORED)
            self.assertEqual(zf.read("mimetype"), ODS_MIMETYPE.encode("ascii"))

        doc = OdsDocument(ODS_WORKBOOK)
        self.assertIn("SampleData", doc.hidden_sheets)
        for name in (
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
        ):
            self.assertIn(name, doc.named_ranges)

        for script_path in (
            "Scripts/python/Spreadtracker.py",
            "Scripts/python/pythonpath/spreadtracker/__init__.py",
            "Scripts/python/pythonpath/spreadtracker/model.py",
            "Scripts/python/pythonpath/spreadtracker/render.py",
            "Scripts/python/pythonpath/spreadtracker/calc.py",
            "Scripts/python/pythonpath/spreadtracker/audio.py",
        ):
            self.assertIn(script_path, doc.embedded_files)
            self.assertIn(script_path, doc.manifest_paths)

        # Verify multi-space strings round-trip and build_ods(embed_scripts=False) omits scripts.
        mod = Module(
            title="  spaced  title ",
            signature="M.K.",
            song_length=1,
            restart=127,
            order=[0] + [0] * 127,
            samples=[
                Sample(
                    index=i,
                    name=("  lead   pad  " if i == 1 else ""),
                    length=(4 if i == 1 else 0),
                    finetune=0,
                    volume=(64 if i == 1 else 0),
                    repeat_start=0,
                    repeat_length=2,
                    data=(b"\x10\x20\x30\x40" if i == 1 else b""),
                    offset=0,
                )
                for i in range(1, 32)
            ],
            patterns=[[[Cell() for _ in range(4)] for _ in range(64)]],
        )
        with tempfile.TemporaryDirectory() as temp_dir:
            no_scripts_ods = build_ods(mod, Path(temp_dir) / "plain.ods", embed_scripts=False)
            plain_doc = OdsDocument(no_scripts_ods)
            self.assertEqual(
                plain_doc.Sheets.getByName("Song").getCellByPosition(1, 3).getString(),
                "  spaced  title ",
            )
            self.assertEqual(
                plain_doc.Sheets.getByName("Instruments").getCellByPosition(1, 3).getString(),
                "  lead   pad  ",
            )
            self.assertFalse(
                any(entry.startswith("Scripts/") for entry in plain_doc.embedded_files)
            )

        # Ensure OdsDocument ignores huge repeated empty cells/rows safely.
        with tempfile.TemporaryDirectory() as temp_dir:
            sparse_ods = Path(temp_dir) / "sparse.ods"
            content = (
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<office:document-content'
                ' xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"'
                ' xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"'
                ' xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"'
                ' office:version="1.2">'
                '<office:body><office:spreadsheet>'
                '<table:table table:name="Sheet1">'
                '<table:table-row table:number-rows-repeated="1048570">'
                '<table:table-cell table:number-columns-repeated="1024"/>'
                '</table:table-row>'
                '<table:table-row>'
                '<table:table-cell table:number-columns-repeated="2"/>'
                '<table:table-cell office:value-type="string">'
                '<text:p><text:s text:c="2"/>A<text:tab/>B<text:s/></text:p>'
                '</table:table-cell>'
                '</table:table-row>'
                '</table:table>'
                '</office:spreadsheet></office:body></office:document-content>'
            )
            with zipfile.ZipFile(sparse_ods, "w") as zf:
                zf.writestr("mimetype", ODS_MIMETYPE.encode("ascii"), compress_type=zipfile.ZIP_STORED)
                zf.writestr("content.xml", content.encode("utf-8"))
            sparse_doc = OdsDocument(sparse_ods)
            sheet = sparse_doc.Sheets.getByName("Sheet1")
            self.assertEqual(len(sheet.cells), 1)
            self.assertEqual(sheet.getCellByPosition(2, 1048570).getString(), "  A\tB ")


if __name__ == "__main__":
    unittest.main()
