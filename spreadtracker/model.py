"""Shared data model for Spreadtracker.

This module contains the pieces that both frontends need: the classic MOD
parser, the canonical cell/period tables, and the frontend-independent ``Song``
container consumed by the renderer.
"""

from __future__ import annotations

import struct
from dataclasses import dataclass
from pathlib import Path

PROJECT_NAME = "Spreadtracker"
DEFAULT_WAV = "spreadtracker.wav"
DEFAULT_MOD = "spreadtracker.mod"

PATTERN_ROWS = 64
CHANNEL_COUNT = 4
# Paula's PAL color clock used by the renderer's phase increment, expressed for
# the f = clock / (2 * period) form: 2 * 3546895 Hz. The 0.2 Hz is the usual
# "7093789.2" approximation and is within 0.03 ppm of the doubled CCK.
AMIGA_CLOCK = 7093789.2

# Worksheet layout constants. The Excel VBA and Calc macros mirror these.
PATTERN_FIRST_HEADER_ROW = 4
PATTERN_BLOCK_ROWS = 66  # 1 header + 1 column header + 64 data rows
PATTERN_FIRST_DATA_ROW = PATTERN_FIRST_HEADER_ROW + 2  # 6 (1-based)
ORDER_FIRST_ROW = 23  # 1-based
INSTRUMENT_FIRST_ROW = 4  # 1-based
BASE64_CHUNK_CHARS = 96

# Protracker finetune-0 period table: C-1 .. B-3.
PERIODS: tuple[int, ...] = (
    856, 808, 762, 720, 678, 640, 604, 570, 538, 508, 480, 453,
    428, 404, 381, 360, 339, 320, 302, 285, 269, 254, 240, 226,
    214, 202, 190, 180, 170, 160, 151, 143, 135, 127, 120, 113,
)
NOTE_NAMES: tuple[str, ...] = tuple(
    f"{name}{octave}"
    for octave in (1, 2, 3)
    for name in ("C-", "C#", "D-", "D#", "E-", "F-", "F#", "G-", "G#", "A-", "A#", "B-")
)
PERIOD_TO_NOTE = dict(zip(PERIODS, NOTE_NAMES))
NOTE_TO_PERIOD = dict(zip(NOTE_NAMES, PERIODS))

EFFECT_CHARS = "0123456789ABCDEF"
SIGNATURES = {"M.K.", "M!K!", "4CHN", "FLT4"}
MAX_MOD_SAMPLE_BYTES = 0xFFFF * 2

EFFECT_INFO: tuple[tuple[str, str, str, str], ...] = (
    ("0", "Arpeggio", "Fast three-note arpeggio: 0XY plays note, note+X, note+Y semitones.", "Rendered"),
    ("1", "Portamento up", "Slide sample playback rate upward.", "Rendered"),
    ("2", "Portamento down", "Slide sample playback rate downward.", "Rendered"),
    ("3", "Tone portamento", "Slide toward the new note period.", "Rendered"),
    ("4", "Vibrato", "Period modulation with speed/depth parameters.", "Rendered"),
    ("5", "Volume slide + portamento", "Combines effects A and 3.", "Rendered"),
    ("6", "Volume slide + vibrato", "Combines effects A and 4.", "Rendered"),
    ("7", "Tremolo", "Volume modulation.", "Rendered"),
    ("8", "Set panning", "Protracker-specific pan command (inaudible in mono).", "Parsed only"),
    ("9", "Sample offset", "Start sample at offset XX00 bytes.", "Rendered"),
    ("A", "Volume slide", "Up/down volume slide: X=up, Y=down.", "Rendered"),
    ("B", "Pattern jump", "Jump to pattern XX at the end of the current pattern.", "Rendered"),
    ("C", "Set volume", "Set channel volume to XX (0-64).", "Rendered"),
    ("D", "Pattern break", "Break to row XX of the next pattern.", "Rendered"),
    ("E", "Extended", "Subcommands E0-EF; see rows below.", "Partial"),
    ("F", "Set speed / tempo", "F01-F1F set speed; F20-FF set BPM.", "Rendered"),
)

EFFECT_SUB_INFO: tuple[tuple[str, str, str, str], ...] = (
    ("E0", "Filter on/off", "Amiga hardware filter control.", "Parsed only"),
    ("E1", "Fine portamento up", "Small upward pitch slide.", "Rendered"),
    ("E2", "Fine portamento down", "Small downward pitch slide.", "Rendered"),
    ("E3", "Glissando", "Force portamento to chromatic steps.", "Parsed only"),
    ("E4", "Set vibrato waveform", "0=sine, 1=ramp down, 2=square, 3=random.", "Rendered"),
    ("E5", "Set finetune", "Override sample finetune.", "Rendered"),
    ("E6", "Pattern loop", "Loop a pattern section.", "Parsed only"),
    ("E7", "Set tremolo waveform", "Waveform select for tremolo.", "Rendered"),
    ("E8", "Set panning", "Set channel pan position.", "Parsed only"),
    ("E9", "Retrigger note", "Retrigger the current sample.", "Rendered"),
    ("EA", "Fine volume slide up", "Small volume increase.", "Rendered"),
    ("EB", "Fine volume slide down", "Small volume decrease.", "Rendered"),
    ("EC", "Note cut", "Cut the note after X ticks.", "Rendered"),
    ("ED", "Note delay", "Delay the note by X ticks.", "Rendered"),
    ("EE", "Pattern delay", "Repeat the row X times.", "Rendered"),
    ("EF", "Invert loop", "Amiga sample loop inversion.", "Parsed only"),
)

EFFECT_FILL_COLORS: dict[int, str] = {
    0x0: "DDEBF7",
    0x1: "E4DFEC",
    0x2: "E4DFEC",
    0x3: "E4DFEC",
    0x4: "E4DFEC",
    0x5: "FCE4D6",
    0x6: "FCE4D6",
    0x7: "FCE4D6",
    0x8: "E2EFDA",
    0x9: "F2F2F2",
    0xA: "FCE4D6",
    0xB: "FFC7CE",
    0xC: "E2EFDA",
    0xD: "FFC7CE",
    0xE: "FFF2CC",
    0xF: "E2EFDA",
}


@dataclass(frozen=True)
class Cell:
    period: int = 0
    sample: int = 0
    effect: int = 0
    param: int = 0


@dataclass(frozen=True)
class Sample:
    index: int
    name: str
    length: int
    finetune: int
    volume: int
    repeat_start: int
    repeat_length: int
    data: bytes
    offset: int

    @property
    def used(self) -> bool:
        return self.length > 0


@dataclass
class Module:
    title: str
    signature: str
    song_length: int
    restart: int
    order: list[int]
    samples: list[Sample]
    patterns: list[list[list[Cell]]]  # [pattern][row][channel]

    @property
    def used_patterns(self) -> list[int]:
        return sorted(set(self.order[: self.song_length]))

    def to_song(self, settings: RenderSettings | None = None) -> Song:
        """Convert a parsed MOD into the renderer's frontend-independent song."""
        instruments: dict[int, Instrument] = {}
        sample_data: dict[int, bytes] = {}
        for sample in self.samples:
            if not sample.used:
                continue
            instruments[sample.index] = Instrument(
                name=sample.name,
                length=sample.length,
                finetune=sample.finetune,
                volume=sample.volume,
                repeat_start=sample.repeat_start,
                repeat_length=sample.repeat_length,
            )
            sample_data[sample.index] = sample.data

        return Song(
            title=self.title,
            order=list(self.order[: self.song_length]),
            patterns=self.patterns,
            instruments=instruments,
            sample_data=sample_data,
            settings=settings or RenderSettings(),
        )


@dataclass(frozen=True)
class Instrument:
    name: str
    length: int
    finetune: int
    volume: int
    repeat_start: int
    repeat_length: int


@dataclass
class RenderSettings:
    tempo: float = 125.0
    speed: float = 6.0
    sample_rate: int = 22050
    orders: int = 8
    wav_path: Path = Path(DEFAULT_WAV)


@dataclass
class Song:
    title: str
    order: list[int]
    patterns: list[list[list[Cell]]]
    instruments: dict[int, Instrument]
    sample_data: dict[int, bytes]
    settings: RenderSettings


def parse_mod(path: Path | str) -> Module:
    """Parse a classic 4-channel Protracker module."""
    path = Path(path)
    raw = path.read_bytes()
    if len(raw) < 1084:
        raise ValueError(f"{path} is too short to be a classic MOD file")

    signature = raw[1080:1084].decode("ascii", errors="replace")
    if signature not in SIGNATURES:
        raise ValueError(f"Unsupported MOD signature {signature!r}; expected a 4-channel module")

    title = raw[0:20].split(b"\0", 1)[0].decode("latin-1", errors="replace").strip()
    song_length = raw[950]
    restart = raw[951]
    order = list(raw[952:1080])

    sample_headers: list[tuple[str, int, int, int, int, int]] = []
    for i in range(31):
        off = 20 + i * 30
        name = raw[off : off + 22].split(b"\0", 1)[0].decode("latin-1", errors="replace").strip()
        length_words = int.from_bytes(raw[off + 22 : off + 24], "big")
        finetune = raw[off + 24] & 0x0F
        volume = raw[off + 25]
        repeat_start_words = int.from_bytes(raw[off + 26 : off + 28], "big")
        repeat_len_words = int.from_bytes(raw[off + 28 : off + 30], "big")
        sample_headers.append(
            (name, length_words * 2, finetune, volume, repeat_start_words * 2, repeat_len_words * 2)
        )

    total_sample_bytes = sum(header[1] for header in sample_headers)
    pattern_bytes = len(raw) - 1084 - total_sample_bytes
    # Some MOD writers append a few padding bytes after the last sample. Use
    # the highest referenced pattern as a lower bound so trailing bytes do not
    # make an otherwise valid module unparsable.
    required_patterns = max(1, max(order[:song_length], default=0) + 1)
    if pattern_bytes < required_patterns * 1024:
        raise ValueError(
            f"Cannot infer pattern count: {pattern_bytes} pattern bytes "
            f"cannot hold {required_patterns} referenced patterns"
        )
    pattern_count = pattern_bytes // 1024
    if pattern_count < required_patterns:
        pattern_count = required_patterns
    trailing_bytes = pattern_bytes - pattern_count * 1024
    if trailing_bytes >= 1024:
        raise ValueError(
            f"Cannot infer pattern count: {pattern_bytes} pattern bytes "
            f"leaves {trailing_bytes} trailing bytes"
        )

    sample_offset = 1084 + pattern_count * 1024
    samples: list[Sample] = []
    for i, (name, length, finetune, volume, rep_start, rep_len) in enumerate(sample_headers, start=1):
        samples.append(
            Sample(
                index=i,
                name=name,
                length=length,
                finetune=finetune,
                volume=volume,
                repeat_start=rep_start,
                repeat_length=rep_len,
                data=raw[sample_offset : sample_offset + length],
                offset=sample_offset,
            )
        )
        sample_offset += length

    patterns: list[list[list[Cell]]] = []
    for p in range(pattern_count):
        base = 1084 + p * 1024
        rows: list[list[Cell]] = []
        for r in range(PATTERN_ROWS):
            channels: list[Cell] = []
            for c in range(CHANNEL_COUNT):
                off = base + (r * 4 + c) * 4
                a, b, cc, d = raw[off : off + 4]
                period = ((a & 0x0F) << 8) | b
                sample_no = ((a & 0xF0) | (cc >> 4)) & 0x3F
                effect = cc & 0x0F
                channels.append(Cell(period, sample_no, effect, d))
            rows.append(channels)
        patterns.append(rows)

    return Module(
        title=title or "untitled",
        signature=signature,
        song_length=song_length,
        restart=restart,
        order=order,
        samples=samples,
        patterns=patterns,
    )


def format_cell(cell: Cell) -> str:
    """Render a cell as spreadsheet text, e.g. ``C-3 07 C40``."""
    note = PERIOD_TO_NOTE.get(cell.period, "---") if cell.period else "---"
    sample = f"{cell.sample:02d}" if cell.sample else "--"
    effect = f"{EFFECT_CHARS[cell.effect]}{cell.param:02X}" if (cell.effect or cell.param) else "..."
    return f"{note} {sample} {effect}"


def parse_cell(text: object) -> Cell:
    """Parse spreadsheet cell text such as ``C-3 07 C40`` or ``--- -- ...``."""
    parts = str(text or "").split()
    if len(parts) < 3:
        return Cell()

    period = NOTE_TO_PERIOD.get(parts[0].upper(), 0)

    sample = 0
    if parts[1].isdigit():
        sample = int(parts[1])

    effect = 0
    param = 0
    code = parts[2]
    if len(code) >= 3 and all(ch.upper() in EFFECT_CHARS for ch in code[:3]):
        effect = int(code[0], 16)
        param = int(code[1:3], 16)

    return Cell(period, sample, effect, param)


def _normalize_sample_slot(
    data: bytes, repeat_start: int, repeat_length: int
) -> tuple[bytes, int, int]:
    """Clamp sample PCM to classic MOD word bounds and valid loop pointers."""
    if len(data) > MAX_MOD_SAMPLE_BYTES:
        data = data[:MAX_MOD_SAMPLE_BYTES]
    if len(data) % 2 == 1:
        data = data + b"\x00"
    length = len(data)
    if length == 0:
        return b"", 0, 2
    if repeat_length > 2:
        start = max(0, min(repeat_start & ~1, max(0, length - 2)))
        rep_len = max(2, min((repeat_length + 1) & ~1, length - start))
        return data, start, rep_len
    return data, 0, 2


def _normalize_patterns(
    patterns: list[list[list[Cell]]], pattern_count: int
) -> list[list[list[Cell]]]:
    """Pad or normalize pattern grids to ``pattern_count`` x 64 x 4."""
    normalized: list[list[list[Cell]]] = []
    for p_idx in range(pattern_count):
        src_pat = patterns[p_idx] if p_idx < len(patterns) else []
        rows: list[list[Cell]] = []
        for r_idx in range(PATTERN_ROWS):
            src_row = src_pat[r_idx] if r_idx < len(src_pat) else []
            rows.append(
                [src_row[c] if c < len(src_row) else Cell() for c in range(CHANNEL_COUNT)]
            )
        normalized.append(rows)
    return normalized


def song_to_module(
    song: Song,
    *,
    signature: str | None = None,
    restart: int = 127,
) -> Module:
    """Convert a renderer-ready ``Song`` back into a classic 4-channel ``Module``."""
    if not song.order:
        raise ValueError("Cannot convert a song with an empty order list to MOD")

    song_length = min(len(song.order), 128)
    order = [max(0, min(int(pos), 127)) for pos in song.order[:song_length]]
    order.extend([0] * (128 - len(order)))

    pattern_count = max(len(song.patterns), max(order[:song_length], default=0) + 1, 1)
    patterns = _normalize_patterns(song.patterns, pattern_count)

    sample_offset = 1084 + pattern_count * 1024
    samples: list[Sample] = []
    for slot in range(1, 32):
        inst = song.instruments.get(slot)
        raw_data = song.sample_data.get(slot, b"")
        rep_start = inst.repeat_start if inst is not None else 0
        rep_len = inst.repeat_length if inst is not None else 2
        data, norm_start, norm_rep_len = _normalize_sample_slot(raw_data, rep_start, rep_len)
        length = len(data)
        samples.append(
            Sample(
                index=slot,
                name=inst.name if inst is not None else "",
                length=length,
                finetune=(inst.finetune & 0x0F) if inst is not None else 0,
                volume=max(0, min(64, inst.volume)) if inst is not None else 0,
                repeat_start=norm_start,
                repeat_length=norm_rep_len,
                data=data,
                offset=sample_offset,
            )
        )
        sample_offset += length

    if pattern_count > 64:
        chosen_sig = "M!K!"
    elif signature in SIGNATURES:
        chosen_sig = signature
    else:
        chosen_sig = "M.K."

    return Module(
        title=song.title or "untitled",
        signature=chosen_sig,
        song_length=song_length,
        restart=max(0, min(255, int(restart))),
        order=order,
        samples=samples,
        patterns=patterns,
    )


def serialize_mod(module: Module) -> bytes:
    """Serialize a ``Module`` into classic 4-channel Protracker `.mod` bytes."""
    out = bytearray()
    title_bytes = (module.title or "").encode("latin-1", errors="replace")[:20]
    out.extend(title_bytes.ljust(20, b"\x00"))

    by_index = {sample.index: sample for sample in module.samples}
    sample_pcm: list[bytes] = []
    for slot in range(1, 32):
        sample = by_index.get(slot)
        if sample is None:
            name_text, finetune, volume, raw_data, rep_start, rep_len = "", 0, 0, b"", 0, 2
        else:
            name_text = sample.name
            finetune = sample.finetune & 0x0F
            volume = max(0, min(64, sample.volume))
            raw_data = sample.data
            rep_start = sample.repeat_start
            rep_len = sample.repeat_length

        data, norm_start, norm_rep_len = _normalize_sample_slot(raw_data, rep_start, rep_len)
        name_bytes = name_text.encode("latin-1", errors="replace")[:22].ljust(22, b"\x00")
        out.extend(name_bytes)
        out.extend(
            struct.pack(
                ">HBBHH",
                len(data) // 2,
                finetune,
                volume,
                norm_start // 2,
                max(1, norm_rep_len // 2),
            )
        )
        sample_pcm.append(data)

    song_length = max(1, min(int(module.song_length), 128))
    restart = max(0, min(int(module.restart), 255))
    order_bytes = bytes(
        max(0, min(int(module.order[i]) if i < len(module.order) else 0, 127))
        for i in range(128)
    )
    pattern_count = max(len(module.patterns), max(order_bytes[:song_length], default=0) + 1, 1)
    if pattern_count > 64:
        sig_str = "M!K!"
    elif module.signature in SIGNATURES:
        sig_str = module.signature
    else:
        sig_str = "M.K."

    out.append(song_length)
    out.append(restart)
    out.extend(order_bytes)
    out.extend(sig_str.encode("ascii"))

    for pattern in _normalize_patterns(module.patterns, pattern_count):
        for row in pattern:
            for cell in row:
                period = cell.period & 0x0FFF
                sample_no = cell.sample & 0x3F
                effect = cell.effect & 0x0F
                param = cell.param & 0xFF
                a = (sample_no & 0xF0) | ((period >> 8) & 0x0F)
                b = period & 0xFF
                cc = ((sample_no & 0x0F) << 4) | effect
                out.extend((a, b, cc, param))

    for data in sample_pcm:
        out.extend(data)

    return bytes(out)


def write_mod(module_or_song: Module | Song, out_path: Path | str) -> Path:
    """Write a ``Module`` or ``Song`` to ``out_path`` as a `.mod` file."""
    module = (
        module_or_song
        if isinstance(module_or_song, Module)
        else song_to_module(module_or_song)
    )
    target = Path(out_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_bytes(serialize_mod(module))
    return target
