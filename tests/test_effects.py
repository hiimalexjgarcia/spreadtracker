"""Focused checks for tick-driven MOD effects in the shared renderer."""

from __future__ import annotations

import tempfile
import unittest
import wave
from array import array
from pathlib import Path

from spreadtracker.model import Cell, Instrument, RenderSettings, Song
from spreadtracker.render import (
    Voice,
    advance_voice_tick,
    effective_period,
    pt_period,
    pt_porta_period,
    pt_tick_frames,
    render_song,
    set_tone_porta,
    wave_value,
)


SAMPLE_DATA = bytes([0x40] * 64)
NOTE = Cell(period=428, sample=1, effect=0, param=0)


def make_song(
    rows: list[list[Cell]],
    *,
    volume: int = 64,
    tempo: float = 125.0,
    speed: float = 6.0,
    sample_rate: int = 8000,
    order: list[int] | None = None,
    patterns: list[list[list[Cell]]] | None = None,
    orders: int = 1,
    sample_data: bytes = SAMPLE_DATA,
    repeat_start: int = 0,
    repeat_length: int = len(SAMPLE_DATA),
) -> Song:
    return Song(
        title="effect-test",
        order=order if order is not None else [0],
        patterns=patterns if patterns is not None else [rows],
        instruments={
            1: Instrument(
                name="test",
                length=len(sample_data),
                finetune=0,
                volume=volume,
                repeat_start=repeat_start,
                repeat_length=repeat_length,
            )
        },
        sample_data={1: sample_data},
        settings=RenderSettings(
            tempo=tempo,
            speed=speed,
            sample_rate=sample_rate,
            orders=orders,
        ),
    )


def empty_rows(count: int = 64) -> list[list[Cell]]:
    return [[Cell() for _ in range(4)] for _ in range(count)]


def make_two_sample_song(
    rows: list[list[Cell]], *, speed: float = 7.0, sample_length: int = 64
) -> Song:
    """Song with a positive and a negative sample for retrigger timing checks."""
    return Song(
        title="sample-switch-test",
        order=[0],
        patterns=[rows],
        instruments={
            1: Instrument(
                name="positive",
                length=sample_length,
                finetune=0,
                volume=64,
                repeat_start=0,
                repeat_length=sample_length,
            ),
            2: Instrument(
                name="negative",
                length=sample_length,
                finetune=0,
                volume=64,
                repeat_start=0,
                repeat_length=sample_length,
            ),
        },
        sample_data={
            1: bytes([0x40] * sample_length),
            2: bytes([0x80] * sample_length),
        },
        settings=RenderSettings(
            tempo=125.0,
            speed=speed,
            sample_rate=8000,
            orders=1,
        ),
    )


def render_frames(song: Song, path: Path) -> tuple[int, list[float]]:
    render_song(song, path)
    with wave.open(str(path), "rb") as wav:
        frames = wav.getnframes()
        pcm = array("h")
        pcm.frombytes(wav.readframes(frames))
    return frames, [sample / 32768.0 for sample in pcm]


def render_frames_with_rows(
    song: Song, path: Path
) -> tuple[list[float], list[tuple[int, int, int, int]]]:
    row_log: list[tuple[int, int, int, int]] = []
    render_song(song, path, row_log=row_log)
    with wave.open(str(path), "rb") as wav:
        frames = wav.getnframes()
        pcm = array("h")
        pcm.frombytes(wav.readframes(frames))
    return [sample / 32768.0 for sample in pcm], row_log


def row_slice(
    frames: list[float],
    row_log: list[tuple[int, int, int, int]],
    row_index: int,
    start_offset: int = 0,
    end_offset: int | None = None,
) -> list[float]:
    start = row_log[row_index][3]
    end = row_log[row_index + 1][3] if row_index + 1 < len(row_log) else len(frames)
    stop = start + end_offset if end_offset is not None else end
    return frames[start + start_offset : min(end, stop)]


def zero_crossings(segment: list[float]) -> int:
    return sum(1 for a, b in zip(segment, segment[1:]) if (a <= 0 < b) or (b <= 0 < a))


# Four 256-byte chunks with distinct signed levels (+20, +100, -56, -116).
OFFSET_TEST_SAMPLE = bytes(
    [0, 0] + [20] * 254 + [100] * 256 + [200] * 256 + [140] * 256
)


class EffectTests(unittest.TestCase):
    def test_fxx_speed_changes_row_length(self) -> None:
        slow = empty_rows()
        slow[0][0] = Cell(effect=0x0F, param=0x06)
        fast = empty_rows()
        fast[0][0] = Cell(effect=0x0F, param=0x0F)

        with tempfile.TemporaryDirectory() as temp_dir:
            slow_frames, _ = render_frames(make_song(slow), Path(temp_dir) / "slow.wav")
            fast_frames, _ = render_frames(make_song(fast), Path(temp_dir) / "fast.wav")

        self.assertAlmostEqual(fast_frames / slow_frames, 15 / 6, delta=0.05)

    def test_pt_tick_uses_truncated_cia_period(self) -> None:
        # PT2 computes 1773447 // BPM and adds one CIA period for the timer
        # underflow. At 125 BPM that is 49.9985 Hz, not 50 Hz; matching the
        # truncation keeps long renders from drifting ~30 ppm against PT2.
        hz_125 = 22050.0 / pt_tick_frames(22050, 125.0)
        self.assertAlmostEqual(hz_125, 49.9985, places=4)
        self.assertLess(hz_125, 50.0)
        # The CIA period is quantized by BPM, so 126 BPM is not exactly
        # 125 * (126 / 125) either.
        self.assertNotAlmostEqual(
            pt_tick_frames(22050, 126.0) / pt_tick_frames(22050, 125.0),
            125.0 / 126.0,
            places=6,
        )

    def test_fxx_tempo_changes_tick_length(self) -> None:
        slow = empty_rows()
        slow[0][0] = Cell(effect=0x0F, param=0x20)  # 32 BPM
        fast = empty_rows()
        fast[0][0] = Cell(effect=0x0F, param=0x40)  # 64 BPM

        with tempfile.TemporaryDirectory() as temp_dir:
            slow_frames, _ = render_frames(make_song(slow), Path(temp_dir) / "slow.wav")
            fast_frames, _ = render_frames(make_song(fast), Path(temp_dir) / "fast.wav")

        self.assertAlmostEqual(slow_frames / fast_frames, 2.0, delta=0.05)

    def test_fxx_tempo_change_is_delayed_by_one_tick(self) -> None:
        # PT writes the CIA timer from F40 during tick 0, but the new tick
        # length starts only on tick 1. The first row therefore keeps the old
        # ~160-frame tick before switching to ~312-frame ticks at 8 kHz.
        rows = empty_rows(2)
        rows[0][0] = Cell(effect=0x0F, param=0x40)
        rows[1][0] = NOTE

        with tempfile.TemporaryDirectory() as temp_dir:
            _, frames = render_frames(
                make_song(rows, sample_rate=8000), Path(temp_dir) / "delayed-tempo.wav"
            )

        first_sound = next(i for i, value in enumerate(frames) if abs(value) > 1e-6)
        self.assertGreater(first_sound, 1600)
        self.assertLess(first_sound, 1800)

    def test_tone_portamento_moves_period_gradually(self) -> None:
        voice = Voice(
            active=True,
            period=400.0,
            target_period=300.0,
            port_speed=8,
            port_active=True,
            port_dir=1,
        )
        advance_voice_tick(voice)
        self.assertEqual(voice.period, 392.0)
        for _ in range(9):
            advance_voice_tick(voice)
        self.assertEqual(voice.period, 320.0)
        for _ in range(10):
            advance_voice_tick(voice)
        self.assertEqual(voice.period, 300.0)
        self.assertEqual(voice.target_period, 0.0)

    def test_tone_portamento_stops_on_rows_without_3xx_or_5xx(self) -> None:
        idle_voice = Voice(
            active=True,
            period=400.0,
            target_period=300.0,
            port_speed=8,
            port_active=False,
            port_dir=1,
        )
        advance_voice_tick(idle_voice)
        self.assertEqual(idle_voice.period, 400.0)
        self.assertEqual(idle_voice.target_period, 300.0)
        self.assertEqual(idle_voice.port_speed, 8)

        wave_sample = bytes(([80] * 8 + [176] * 8) * 4)
        paused_rows = empty_rows(5)
        paused_rows[0][0] = Cell(period=428, sample=1)
        paused_rows[1][0] = Cell(period=214, effect=0x03, param=0x08)
        paused_rows[3][0] = Cell(effect=0x02, param=0x08)

        continued_rows = empty_rows(5)
        continued_rows[0][0] = Cell(period=428, sample=1)
        continued_rows[1][0] = Cell(period=214, effect=0x03, param=0x08)
        continued_rows[2][0] = Cell(effect=0x03, param=0x00)
        continued_rows[3][0] = Cell(effect=0x03, param=0x00)

        with tempfile.TemporaryDirectory() as temp_dir:
            paused_frames, paused_log = render_frames_with_rows(
                make_song(paused_rows, sample_data=wave_sample),
                Path(temp_dir) / "porta-paused.wav",
            )
            continued_frames, continued_log = render_frames_with_rows(
                make_song(continued_rows, sample_data=wave_sample),
                Path(temp_dir) / "porta-continued.wav",
            )

        paused_row2 = zero_crossings(row_slice(paused_frames, paused_log, 2, 60))
        paused_row3 = zero_crossings(row_slice(paused_frames, paused_log, 3, 60))
        continued_row2 = zero_crossings(row_slice(continued_frames, continued_log, 2, 60))
        self.assertLess(paused_row2, continued_row2)
        self.assertLess(paused_row3, paused_row2)

    def test_set_tone_porta_clears_target_on_equal_or_arrival_and_stores_direction(self) -> None:
        voice = Voice(active=True, period=428.0, port_speed=8, port_active=True)
        set_tone_porta(voice, 428)
        self.assertEqual(voice.target_period, 0.0)

        set_tone_porta(voice, 214)
        self.assertEqual(voice.target_period, 214.0)
        self.assertEqual(voice.port_dir, 1)

        set_tone_porta(voice, 856)
        self.assertEqual(voice.target_period, 856.0)
        self.assertEqual(voice.port_dir, 0)

        # Once target_period is reached, target_period clears so a subsequent
        # 2xx slide + 300/5xx row cannot pull period back to the old target.
        voice.period = 420.0
        set_tone_porta(voice, 428)
        advance_voice_tick(voice)
        self.assertEqual(voice.period, 428.0)
        self.assertEqual(voice.target_period, 0.0)
        voice.port_active = False
        voice.port_down = 8
        advance_voice_tick(voice)
        self.assertEqual(voice.period, 436.0)
        voice.port_down = 0
        voice.port_active = True
        advance_voice_tick(voice)
        self.assertEqual(voice.period, 436.0)

        # An ordinary note trigger does not erase an unfinished target_period.
        wave_sample = bytes(([80] * 8 + [176] * 8) * 4)
        rows = empty_rows(5)
        rows[0][0] = Cell(period=428, sample=1)
        rows[1][0] = Cell(period=214, effect=0x03, param=0x08)
        rows[2][0] = Cell(period=508, sample=1)
        rows[3][0] = Cell(effect=0x03, param=0x00)

        with tempfile.TemporaryDirectory() as temp_dir:
            frames, row_log = render_frames_with_rows(
                make_song(rows, sample_data=wave_sample),
                Path(temp_dir) / "porta-preserved-target.wav",
            )

        self.assertGreater(
            zero_crossings(row_slice(frames, row_log, 3, 60)),
            zero_crossings(row_slice(frames, row_log, 2, 60)),
        )

    def test_vibrato_phase_and_waveforms(self) -> None:
        voice = Voice(
            active=True,
            period=428.0,
            vib_speed=4,
            vib_depth=3,
            vib_active=True,
        )
        advance_voice_tick(voice)
        # PT2 advances its 8-bit phase by 4 * speed, so speed 4 moves 16 and
        # wraps after 16 tick advances.
        self.assertEqual(voice.vib_pos, 16)
        for _ in range(15):
            advance_voice_tick(voice)
        self.assertEqual(voice.vib_pos, 0)
        self.assertEqual(wave_value(0), 0)
        self.assertEqual(wave_value(64), 255)
        self.assertEqual(wave_value(128), 0)
        self.assertEqual(wave_value(192), -255)
        self.assertEqual(wave_value(0, 2), 255)
        self.assertEqual(wave_value(128, 2), -255)
        self.assertEqual(wave_value(0, 3), 255)
        self.assertEqual(wave_value(128, 3), -255)

    def test_vibrato_uses_phase_before_current_tick_advance(self) -> None:
        voice = Voice(
            active=True,
            period=428.0,
            vib_speed=4,
            vib_depth=6,
            vib_active=True,
        )
        voice.vib_pos = 16  # stored phase after this tick's advance
        self.assertEqual(effective_period(voice, 0), 428.0)
        # The previous phase was the sine table's zero crossing.
        self.assertEqual(effective_period(voice, 1), 428.0)

        voice.vib_pos = 64 + 16  # sine peak was at phase 64
        self.assertEqual(effective_period(voice, 1), 428.0 + (255 * 6) // 128)

    def test_vibrato_uses_high_phase_half_to_subtract_period(self) -> None:
        voice = Voice(
            active=True,
            period=428.0,
            vib_speed=4,
            vib_depth=6,
            vib_active=True,
            vib_pos=192 + 16,  # previous phase 192 is the negative sine peak
        )
        self.assertEqual(effective_period(voice, 1), 428.0 - (255 * 6) // 128)

    def test_tremolo_ramp_uses_vibrato_phase_for_magnitude(self) -> None:
        # PT2 reads the ramp magnitude from the tremolo phase but chooses the
        # rising/falling half with the vibrato phase.
        self.assertEqual(wave_value(192, 1, sign_position=0), -128)
        self.assertEqual(wave_value(192, 1, sign_position=192), -127)

    def test_vibrato_stops_on_rows_without_a_command(self) -> None:
        # Without 4xx/6xx in the current row, PT2 dispatches no effect on the
        # later ticks. Speed/depth stay in memory but the phase must not move.
        voice = Voice(
            active=True,
            period=428.0,
            vib_speed=4,
            vib_depth=6,
            vib_active=True,
        )
        voice.vib_pos = 64 + 16
        self.assertEqual(effective_period(voice, 1), 428.0 + (255 * 6) // 128)

        voice.vib_active = False
        advance_voice_tick(voice)
        self.assertEqual(voice.vib_pos, 80)
        self.assertEqual(effective_period(voice, 1), 428.0)

    def test_6xx_keeps_vibrato_memory_and_only_slides_volume(self) -> None:
        # 6xy's nibbles are a volume slide, not new vibrato settings. A60 and
        # A63 both slide volume up by 6, so with the same 4xy memory they must
        # render identically.
        with_slide = empty_rows(2)
        with_slide[0][0] = Cell(period=428, sample=1, effect=0x04, param=0x43)
        with_slide[1][0] = Cell(effect=0x06, param=0x63)
        with_volume_slide = empty_rows(2)
        with_volume_slide[0][0] = Cell(period=428, sample=1, effect=0x04, param=0x43)
        with_volume_slide[1][0] = Cell(effect=0x0A, param=0x60)

        with tempfile.TemporaryDirectory() as temp_dir:
            _, sixxx = render_frames(
                make_song(with_slide, sample_rate=8000), Path(temp_dir) / "6xx.wav"
            )
            _, ax = render_frames(
                make_song(with_volume_slide, sample_rate=8000), Path(temp_dir) / "Ax.wav"
            )

        self.assertEqual(sixxx, ax)

    def test_mod_volume_slide_uses_high_nibble_priority(self) -> None:
        # In MOD playback A63 slides up 6; the low nibble is ignored whenever
        # the high nibble is non-zero, so A63 and A60 are identical.
        with_both = empty_rows(2)
        with_both[0][0] = Cell(period=428, sample=1, effect=0, param=0)
        with_both[1][0] = Cell(effect=0x0A, param=0x63)
        with_up_only = empty_rows(2)
        with_up_only[0][0] = Cell(period=428, sample=1, effect=0, param=0)
        with_up_only[1][0] = Cell(effect=0x0A, param=0x60)

        with tempfile.TemporaryDirectory() as temp_dir:
            _, both = render_frames(
                make_song(with_both, sample_rate=8000), Path(temp_dir) / "both.wav"
            )
            _, up = render_frames(
                make_song(with_up_only, sample_rate=8000), Path(temp_dir) / "up.wav"
            )

        self.assertEqual(both, up)

    def test_volume_slide_uses_one_step_per_tick(self) -> None:
        voice = Voice(active=True, volume=0.5, slide_down=1)
        advance_voice_tick(voice)
        self.assertAlmostEqual(voice.volume, 0.5 - 1 / 64)

    def test_continuous_effects_run_once_per_tick_not_per_frame(self) -> None:
        rows = empty_rows(3)
        rows[0][0] = NOTE
        rows[1][0] = Cell(effect=0x0A, param=0x01)  # A01: slide down 1/tick

        with tempfile.TemporaryDirectory() as temp_dir:
            _, frames = render_frames(
                make_song(rows, sample_rate=8000), Path(temp_dir) / "slide.wav"
            )

        frames_per_tick = 8000 * 5 / (2 * 125)
        row_start = int(6 * frames_per_tick)
        first_tick = frames[row_start : row_start + int(frames_per_tick)]
        last_tick = frames[
            row_start + int(5 * frames_per_tick) : row_start + int(6 * frames_per_tick)
        ]
        first_rms = sum(value * value for value in first_tick) / len(first_tick)
        last_rms = sum(value * value for value in last_tick) / len(last_tick)

        self.assertGreater(first_rms, 0.01)
        # Five 1/64 steps should only reduce volume slightly. The old per-frame
        # bug muted the channel completely within the first tick.
        self.assertGreater(last_rms, first_rms / 2)

    def test_fine_volume_slide_lowers_rendered_level(self) -> None:
        rows = empty_rows(2)
        rows[0][0] = NOTE
        rows[1][0] = Cell(effect=0x0E, param=0xB1)  # EB1
        rows_no_slide = empty_rows(2)
        rows_no_slide[0][0] = NOTE

        with tempfile.TemporaryDirectory() as temp_dir:
            _, with_slide = render_frames(make_song(rows), Path(temp_dir) / "slide.wav")
            _, without_slide = render_frames(make_song(rows_no_slide), Path(temp_dir) / "plain.wav")

        rms_slide = sum(value * value for value in with_slide) / len(with_slide)
        rms_plain = sum(value * value for value in without_slide) / len(without_slide)
        self.assertLess(rms_slide, rms_plain)

    def test_pattern_break_shortens_render(self) -> None:
        rows = empty_rows()
        rows[0][0] = Cell(effect=0x0D, param=0x20)  # break to row 20 hex
        plain = empty_rows()

        with tempfile.TemporaryDirectory() as temp_dir:
            break_frames, _ = render_frames(make_song(rows), Path(temp_dir) / "break.wav")
            plain_frames, _ = render_frames(make_song(plain), Path(temp_dir) / "plain.wav")

        self.assertLess(break_frames, plain_frames // 4)

    def test_pattern_break_uses_bcd_and_wraps_out_of_range(self) -> None:
        # PT2 reads D99 as BCD 99, then maps any value past row 63 to row 0,
        # so it must render exactly like D00 rather than breaking at row 63.
        bcd_rows = empty_rows(2)
        bcd_rows[0][0] = NOTE
        bcd_rows[1][0] = Cell(effect=0x0D, param=0x99)
        zero_rows = empty_rows(2)
        zero_rows[0][0] = NOTE
        zero_rows[1][0] = Cell(effect=0x0D, param=0x00)

        with tempfile.TemporaryDirectory() as temp_dir:
            _, bcd = render_frames(make_song(bcd_rows), Path(temp_dir) / "bcd.wav")
            _, zero = render_frames(make_song(zero_rows), Path(temp_dir) / "zero.wav")

        self.assertEqual(bcd, zero)

    def test_zero_sample_header_volume_is_silent_until_cxx(self) -> None:
        rows = empty_rows(2)
        rows[0][0] = NOTE
        rows[1][0] = Cell(effect=0x0C, param=0x40)

        with tempfile.TemporaryDirectory() as temp_dir:
            _, zero_volume = render_frames(
                make_song(rows, volume=0), Path(temp_dir) / "zero.wav"
            )
            _, full_volume = render_frames(
                make_song(rows, volume=64), Path(temp_dir) / "full.wav"
            )

        frames_per_row = int(6 * 8000 * 5 / (2 * 125))
        self.assertAlmostEqual(max(abs(value) for value in zero_volume[:frames_per_row]), 0.0)
        self.assertGreater(max(abs(value) for value in full_volume[:frames_per_row]), 0.1)
        # C40 on the next row must still be able to make the channel audible.
        self.assertGreater(
            max(abs(value) for value in zero_volume[frames_per_row : frames_per_row * 2]),
            0.1,
        )

    def test_5xx_combines_volume_slide_and_portamento(self) -> None:
        rows = empty_rows(2)
        rows[0][0] = NOTE
        rows[1][0] = Cell(effect=0x05, param=0x01)  # slide down, hold portamento
        plain = empty_rows(2)
        plain[0][0] = NOTE

        with tempfile.TemporaryDirectory() as temp_dir:
            _, with_slide = render_frames(make_song(rows), Path(temp_dir) / "slide5.wav")
            _, without_slide = render_frames(make_song(plain), Path(temp_dir) / "plain.wav")

        rms_slide = sum(value * value for value in with_slide) / len(with_slide)
        rms_plain = sum(value * value for value in without_slide) / len(without_slide)
        self.assertLess(rms_slide, rms_plain)

    def test_ea_fine_volume_slide_up_increases_rendered_level(self) -> None:
        rows = empty_rows(2)
        rows[0][0] = NOTE
        rows[1][0] = Cell(effect=0x0E, param=0xAF)  # EAF
        plain = empty_rows(2)
        plain[0][0] = NOTE

        with tempfile.TemporaryDirectory() as temp_dir:
            _, with_slide = render_frames(
                make_song(rows, volume=32), Path(temp_dir) / "slide.wav"
            )
            _, without_slide = render_frames(
                make_song(plain, volume=32), Path(temp_dir) / "plain.wav"
            )

        rms_slide = sum(value * value for value in with_slide) / len(with_slide)
        rms_plain = sum(value * value for value in without_slide) / len(without_slide)
        self.assertGreater(rms_slide, rms_plain)

    def test_fine_volume_slide_uses_parameter_nibble(self) -> None:
        # PT2's EAx/EBx add or subtract the low nibble once on tick 0. Compare
        # against Cxx at the resulting volume so the amount is checked, not just
        # the slide direction.
        for fine_param, expected_volume in ((0xAF, 0x2F), (0xB2, 0x1E)):
            with self.subTest(param=f"{fine_param:02X}"):
                rows = empty_rows(2)
                rows[0][0] = NOTE
                rows[1][0] = Cell(effect=0x0E, param=fine_param)
                expected_rows = empty_rows(2)
                expected_rows[0][0] = NOTE
                expected_rows[1][0] = Cell(effect=0x0C, param=expected_volume)

                with tempfile.TemporaryDirectory() as temp_dir:
                    _, actual = render_frames(
                        make_song(rows, volume=32), Path(temp_dir) / "fine.wav"
                    )
                    _, expected = render_frames(
                        make_song(expected_rows, volume=32), Path(temp_dir) / "cxx.wav"
                    )

                self.assertEqual(actual, expected)

    def test_ec_note_cut_silences_channel(self) -> None:
        rows = empty_rows(2)
        rows[0][0] = NOTE
        rows[1][0] = Cell(effect=0x0E, param=0xC1)  # EC1: cut after one tick
        plain = empty_rows(2)
        plain[0][0] = NOTE

        with tempfile.TemporaryDirectory() as temp_dir:
            _, with_cut = render_frames(make_song(rows), Path(temp_dir) / "cut.wav")
            _, without_cut = render_frames(make_song(plain), Path(temp_dir) / "plain.wav")

        rms_cut = sum(value * value for value in with_cut) / len(with_cut)
        rms_plain = sum(value * value for value in without_cut) / len(without_cut)
        self.assertLess(rms_cut, rms_plain / 10)

    def test_ed_note_delay_defers_sample_retrigger(self) -> None:
        # EDx loads the note at tick 0 but PT2 does not restart DMA until tick x.
        # With no earlier sample on the channel the first sound marks that tick.
        # ED0 has no later tick, so it never starts the new sample.
        delayed = empty_rows(2)
        delayed[0][0] = Cell(period=428, sample=1, effect=0x0E, param=0xD3)
        immediate = empty_rows(2)
        immediate[0][0] = Cell(period=428, sample=1)
        zero_delay = empty_rows(2)
        zero_delay[0][0] = Cell(period=428, sample=1, effect=0x0E, param=0xD0)

        with tempfile.TemporaryDirectory() as temp_dir:
            _, delayed_frames = render_frames(make_song(delayed), Path(temp_dir) / "delayed.wav")
            _, immediate_frames = render_frames(
                make_song(immediate), Path(temp_dir) / "immediate.wav"
            )
            _, zero_frames = render_frames(make_song(zero_delay), Path(temp_dir) / "ed0.wav")

        frames_per_tick = 8000 * 5 / (2 * 125)
        delayed_start = next(
            i for i, value in enumerate(delayed_frames) if abs(value) > 1e-6
        )
        immediate_start = next(
            i for i, value in enumerate(immediate_frames) if abs(value) > 1e-6
        )
        self.assertLess(immediate_start, frames_per_tick)
        self.assertGreater(delayed_start, frames_per_tick * 2)
        self.assertLess(delayed_start, frames_per_tick * 4)
        self.assertTrue(all(abs(value) < 1e-6 for value in zero_frames))

    def test_ed_note_delay_does_not_fire_without_a_note(self) -> None:
        rows = empty_rows(2)
        rows[0][0] = Cell(effect=0x0E, param=0xD3)

        with tempfile.TemporaryDirectory() as temp_dir:
            _, frames = render_frames(make_song(rows), Path(temp_dir) / "delay.wav")

        self.assertTrue(all(abs(value) < 1e-6 for value in frames))

    def test_ed_note_delay_keeps_old_sample_until_tick_x_at_speed_7(self) -> None:
        # Pattern 33 of gslinger.mod uses ED1/ED3/ED4 at speed 7. With samples
        # long enough not to loop before tick x, Paula keeps playing the old
        # current block until the delayed retrigger.
        rows = empty_rows(2)
        rows[0][0] = Cell(period=428, sample=1)
        rows[1][0] = Cell(period=320, sample=2, effect=0x0E, param=0xD3)

        with tempfile.TemporaryDirectory() as temp_dir:
            _, frames = render_frames(
                make_two_sample_song(rows, sample_length=2048), Path(temp_dir) / "delay.wav"
            )

        frames_per_tick = 8000 * 5 / (2 * 125)
        row_start = int(7 * frames_per_tick)
        tick_means = [
            sum(
                frames[
                    row_start + i * int(frames_per_tick) : row_start + (i + 1) * int(frames_per_tick)
                ]
            )
            / int(frames_per_tick)
            for i in range(7)
        ]
        self.assertTrue(all(value > 0.01 for value in tick_means[:3]))
        self.assertTrue(all(value < -0.01 for value in tick_means[3:]))

    def test_ed_note_delay_swaps_loop_pointer_at_tick_zero(self) -> None:
        # PT2's setDMA still writes the delayed sample's loop pointer at tick 0.
        # Once the old current block reaches its loop point, Paula starts
        # playing the delayed sample even before the EDx retrigger tick.
        rows = empty_rows(2)
        rows[0][0] = Cell(period=428, sample=1)
        rows[1][0] = Cell(period=320, sample=2, effect=0x0E, param=0xD6)

        with tempfile.TemporaryDirectory() as temp_dir:
            _, frames = render_frames(
                make_two_sample_song(rows), Path(temp_dir) / "loop-pointer.wav"
            )

        frames_per_tick = 8000 * 5 / (2 * 125)
        row_start = int(7 * frames_per_tick)
        tick_means = [
            sum(
                frames[
                    row_start + i * int(frames_per_tick) : row_start + (i + 1) * int(frames_per_tick)
                ]
            )
            / int(frames_per_tick)
            for i in range(7)
        ]
        self.assertLess(tick_means[0], -0.05)
        self.assertLess(tick_means[1], -0.2)

    def test_ee_pattern_delay_extends_row(self) -> None:
        rows = empty_rows(2)
        rows[0][0] = Cell(effect=0x0E, param=0xE1)  # EE1, global even when silent
        plain = empty_rows(2)

        with tempfile.TemporaryDirectory() as temp_dir:
            delayed_frames, _ = render_frames(make_song(rows), Path(temp_dir) / "delay.wav")
            plain_frames, _ = render_frames(make_song(plain), Path(temp_dir) / "plain.wav")

        self.assertGreater(delayed_frames, plain_frames + 100)

    def test_bxx_jumps_at_end_of_pattern(self) -> None:
        jump_rows = empty_rows()
        jump_rows[0][0] = Cell(effect=0x0B, param=0x00)  # back to order 0
        note_rows = empty_rows()
        note_rows[0][0] = NOTE
        plain_rows = empty_rows()

        with tempfile.TemporaryDirectory() as temp_dir:
            jump_song = make_song(
                jump_rows,
                order=[0, 1],
                patterns=[jump_rows, note_rows],
                orders=2,
            )
            plain_song = make_song(
                plain_rows,
                order=[0, 1],
                patterns=[plain_rows, note_rows],
                orders=2,
            )
            _, jumped = render_frames(jump_song, Path(temp_dir) / "jump.wav")
            _, plain = render_frames(plain_song, Path(temp_dir) / "plain.wav")

        rms_jumped = sum(value * value for value in jumped) / len(jumped)
        rms_plain = sum(value * value for value in plain) / len(plain)
        self.assertLess(rms_jumped, rms_plain / 10)

    def test_bxx_on_final_order_ends_render(self) -> None:
        # ELYSIUM.MOD places B09 on the last row of its final order. It must
        # stop there, not loop back and render until the safety frame cap.
        jump_rows = empty_rows()
        jump_rows[63][0] = Cell(effect=0x0B, param=0x00)

        with tempfile.TemporaryDirectory() as temp_dir:
            jump_frames, _ = render_frames(
                make_song(
                    jump_rows,
                    order=[0, 1],
                    patterns=[empty_rows(), jump_rows],
                    orders=2,
                ),
                Path(temp_dir) / "final-jump.wav",
            )
            plain_frames, _ = render_frames(
                make_song(
                    empty_rows(),
                    order=[0, 1],
                    patterns=[empty_rows(), empty_rows()],
                    orders=2,
                ),
                Path(temp_dir) / "plain.wav",
            )

        self.assertGreater(jump_frames, plain_frames // 2)
        self.assertLess(jump_frames, plain_frames + 1000)

    def test_sample_only_cell_reloads_sample_volume(self) -> None:
        # A cell with a sample number but no note does not retrigger the sample,
        # but Protracker still reloads its header volume. musiklinjen.mod relies
        # on this while sliding channel volume down with A0F on every row.
        rows = empty_rows(2)
        rows[0][0] = Cell(period=428, sample=1, effect=0x0A, param=0x0F)
        rows[1][0] = Cell(sample=1, effect=0x0A, param=0x0F)
        plain = empty_rows(2)
        plain[0][0] = Cell(period=428, sample=1, effect=0x0A, param=0x0F)
        plain[1][0] = Cell(effect=0x0A, param=0x0F)

        with tempfile.TemporaryDirectory() as temp_dir:
            _, with_sample = render_frames(
                make_song(rows), Path(temp_dir) / "with-sample.wav"
            )
            _, without_sample = render_frames(
                make_song(plain), Path(temp_dir) / "without-sample.wav"
            )

        row_frames = int(8000 * 5.0 / (2.0 * 125.0) * 6.0)
        with_row = with_sample[row_frames : 2 * row_frames]
        without_row = without_sample[row_frames : 2 * row_frames]
        rms_with = sum(value * value for value in with_row) / len(with_row)
        rms_without = sum(value * value for value in without_row) / len(without_row)
        self.assertGreater(rms_with, rms_without * 3)

    def test_pt_period_uses_base_table_index_for_negative_finetune(self) -> None:
        # PT2 finds the note's index in the finetune-0 row, then reads the same
        # index from the finetuned row. Searching the finetuned row directly
        # would pick 214 for period 214 at finetune 8 instead of 226.
        self.assertEqual(pt_period(214, 0), 214.0)
        self.assertEqual(pt_period(214, 8), 226.0)
        # Tone portamento instead searches the finetuned row, then applies PT2's
        # one-step correction for negative finetunes.
        self.assertEqual(pt_porta_period(214, 8), 226.0)

    def test_sample_only_cell_selects_sample_for_later_note(self) -> None:
        # A sample number without a note must load the sample metadata but stay
        # idle. The next note has no sample number and should use that sample.
        selected = empty_rows(2)
        selected[0][0] = Cell(sample=2)
        selected[1][0] = Cell(period=428)
        unselected = empty_rows(2)
        unselected[1][0] = Cell(period=428)

        with tempfile.TemporaryDirectory() as temp_dir:
            selected_song = make_song(selected)
            selected_song.instruments[2] = Instrument(
                name="second",
                length=len(SAMPLE_DATA),
                finetune=0,
                volume=64,
                repeat_start=0,
                repeat_length=len(SAMPLE_DATA),
            )
            selected_song.sample_data[2] = SAMPLE_DATA
            _, with_selection = render_frames(
                selected_song, Path(temp_dir) / "selected.wav"
            )
            _, without_selection = render_frames(
                make_song(unselected), Path(temp_dir) / "unselected.wav"
            )

        row_frames = int(8000 * 5.0 / (2.0 * 125.0) * 6.0)
        self.assertAlmostEqual(max(abs(value) for value in with_selection[:row_frames]), 0.0)
        self.assertGreater(
            max(abs(value) for value in with_selection[row_frames : 2 * row_frames]), 0.1
        )
        self.assertAlmostEqual(max(abs(value) for value in without_selection), 0.0)

    def _row_means(self, frames: list[float], rows: int, speed: int = 7) -> list[float]:
        row_frames = int(pt_tick_frames(8000, 125.0)) * speed
        return [
            sum(frames[i * row_frames : (i + 1) * row_frames]) / row_frames
            for i in range(rows)
        ]

    def test_sample_only_swap_waits_for_current_block_to_end(self) -> None:
        # PT2 loads a new sample number without a note into n_start/n_loopstart
        # only. setDMA writes it as Paula's next loop pointer, but the current
        # block keeps playing. musiklinjen.mod (--- 15 A06 over sample 12) and
        # gslinger.mod (--- 06 C40) rely on this. The 4096-byte first block
        # lasts about 3.5 rows here, then Paula loops the new sample.
        rows = empty_rows(7)
        rows[0][0] = Cell(period=428, sample=1)
        rows[1][0] = Cell(sample=2)

        with tempfile.TemporaryDirectory() as temp_dir:
            _, frames = render_frames(
                make_two_sample_song(rows, sample_length=4096), Path(temp_dir) / "swap.wav"
            )

        means = self._row_means(frames, 7)
        self.assertGreater(means[1], 0.05)
        self.assertGreater(means[2], 0.05)
        self.assertLess(means[5], -0.1)
        self.assertLess(means[6], -0.1)

    def test_sample_only_swap_to_one_shot_goes_silent_after_current_block(self) -> None:
        # The new loop pointer is a one-shot sample's 2-byte header, which this
        # renderer treats as "no loop": once the old block ends the channel
        # stops instead of playing the new sample from its start.
        rows = empty_rows(7)
        rows[0][0] = Cell(period=428, sample=1)
        rows[1][0] = Cell(sample=2)
        song = make_two_sample_song(rows, sample_length=4096)
        song.instruments[2] = Instrument(
            name="negative-one-shot",
            length=4096,
            finetune=0,
            volume=64,
            repeat_start=0,
            repeat_length=2,
        )

        with tempfile.TemporaryDirectory() as temp_dir:
            _, frames = render_frames(song, Path(temp_dir) / "swap-one-shot.wav")

        means = self._row_means(frames, 7)
        self.assertGreater(means[1], 0.05)
        self.assertAlmostEqual(max(abs(value) for value in frames[-1000:]), 0.0)
        self.assertTrue(all(abs(value) < 1e-6 for value in means[5:]))

    def test_e9x_retrigger_starts_selected_sample(self) -> None:
        # doRetrg restarts DMA from n_start, so E9x on a sample-only cell plays
        # the newly selected sample at once rather than the old current block.
        rows = empty_rows(3)
        rows[0][0] = Cell(period=428, sample=1)
        rows[1][0] = Cell(sample=2, effect=0x0E, param=0x91)

        with tempfile.TemporaryDirectory() as temp_dir:
            _, frames = render_frames(
                make_two_sample_song(rows, sample_length=4096), Path(temp_dir) / "e9x.wav"
            )

        means = self._row_means(frames, 3)
        self.assertGreater(means[0], 0.05)
        self.assertLess(means[1], -0.1)

    def test_note_after_sample_only_swap_uses_selected_sample(self) -> None:
        rows = empty_rows(3)
        rows[0][0] = Cell(period=428, sample=1)
        rows[1][0] = Cell(sample=2)
        rows[2][0] = Cell(period=428)

        with tempfile.TemporaryDirectory() as temp_dir:
            _, frames = render_frames(
                make_two_sample_song(rows, sample_length=4096), Path(temp_dir) / "note.wav"
            )

        means = self._row_means(frames, 3)
        self.assertGreater(means[1], 0.05)
        self.assertLess(means[2], -0.1)

    def test_note_without_sample_number_retriggers_selected_sample(self) -> None:
        implicit = empty_rows(2)
        implicit[0][0] = NOTE
        implicit[1][0] = Cell(period=404)
        explicit = empty_rows(2)
        explicit[0][0] = NOTE
        explicit[1][0] = Cell(period=404, sample=1)

        with tempfile.TemporaryDirectory() as temp_dir:
            _, implicit_frames = render_frames(
                make_song(implicit), Path(temp_dir) / "implicit.wav"
            )
            _, explicit_frames = render_frames(
                make_song(explicit), Path(temp_dir) / "explicit.wav"
            )

        self.assertEqual(implicit_frames, explicit_frames)

    def test_tone_portamento_without_sample_number_does_not_retrigger(self) -> None:
        implicit = empty_rows(2)
        implicit[0][0] = NOTE
        implicit[1][0] = Cell(period=404, effect=0x03, param=0x08)
        explicit = empty_rows(2)
        explicit[0][0] = NOTE
        explicit[1][0] = Cell(period=404, sample=1, effect=0x03, param=0x08)

        with tempfile.TemporaryDirectory() as temp_dir:
            _, implicit_frames = render_frames(
                make_song(implicit), Path(temp_dir) / "implicit.wav"
            )
            _, explicit_frames = render_frames(
                make_song(explicit), Path(temp_dir) / "explicit.wav"
            )

        self.assertEqual(implicit_frames, explicit_frames)

    def test_7xx_tremolo_modulates_volume(self) -> None:
        rows = empty_rows(2)
        rows[0][0] = NOTE
        rows[1][0] = Cell(effect=0x07, param=0x4F)  # speed 4, depth 15
        plain = empty_rows(2)
        plain[0][0] = NOTE

        with tempfile.TemporaryDirectory() as temp_dir:
            _, with_tremolo = render_frames(
                make_song(rows, volume=32), Path(temp_dir) / "tremolo.wav"
            )
            _, without_tremolo = render_frames(
                make_song(plain, volume=32), Path(temp_dir) / "plain.wav"
            )

        difference = sum(
            abs(left - right) for left, right in zip(with_tremolo, without_tremolo)
        ) / len(with_tremolo)
        self.assertGreater(difference, 1e-4)

    def test_short_mod_loop_is_treated_as_one_shot(self) -> None:
        # Sample 12 in space_debris.mod has a 2-byte loop of 0x00, 0x00. A
        # Protracker-compatible player treats that as "no loop".
        data = bytes([0, 0]) + bytes([100] * 62)
        rows = empty_rows(2)
        rows[0][0] = NOTE

        with tempfile.TemporaryDirectory() as temp_dir:
            _, frames = render_frames(
                make_song(rows, sample_data=data, repeat_length=2),
                Path(temp_dir) / "one-shot.wav",
            )

        self.assertGreater(max(abs(value) for value in frames), 0.1)

    def test_sample_offset_works_with_short_loop_header(self) -> None:
        # 9xx must start playback at param * 256 bytes even when the sample's
        # tiny loop header would otherwise wrap it back to silence.
        data = bytes(256) + bytes([100] * 256)
        rows = empty_rows(2)
        rows[0][0] = Cell(period=428, sample=1, effect=0x09, param=0x01)

        with tempfile.TemporaryDirectory() as temp_dir:
            _, frames = render_frames(
                make_song(rows, sample_data=data, repeat_length=2),
                Path(temp_dir) / "offset.wav",
            )

        self.assertGreater(max(abs(value) for value in frames), 0.1)

    def test_sample_offset_zero_reuses_previous_offset(self) -> None:
        # PT2 keeps the last non-zero 9xx offset as memory. A 900 command
        # reuses that offset both with and without an explicit sample number.
        rows = empty_rows(6)
        rows[0][0] = Cell(period=856, sample=1, effect=0x09, param=0x01)
        rows[1][0] = Cell(period=0, sample=1)
        rows[2][0] = Cell(period=856, sample=0, effect=0x09, param=0x00)
        rows[4][0] = Cell(period=856, sample=1, effect=0x09, param=0x00)

        with tempfile.TemporaryDirectory() as temp_dir:
            frames, row_log = render_frames_with_rows(
                make_song(
                    rows, speed=2, sample_data=OFFSET_TEST_SAMPLE, repeat_length=2
                ),
                Path(temp_dir) / "offset-memory.wav",
            )

        for row_index in (0, 2, 4):
            seg = row_slice(frames, row_log, row_index, 60, 240)
            self.assertGreater(sum(seg) / len(seg), 0.15)

    def test_sample_offset_double_offset_applies_to_following_no_sample_note(self) -> None:
        # PT2's playVoice calls sampleOffset before and inside setPeriod, so a
        # note with 9xx advances the stored start twice for a subsequent
        # no-sample note.
        rows = empty_rows(6)
        rows[0][0] = Cell(period=856, sample=1, effect=0x09, param=0x01)
        rows[2][0] = Cell(period=856, sample=0)
        rows[4][0] = Cell(period=856, sample=0, effect=0x09, param=0x00)

        with tempfile.TemporaryDirectory() as temp_dir:
            frames, row_log = render_frames_with_rows(
                make_song(
                    rows, speed=2, sample_data=OFFSET_TEST_SAMPLE, repeat_length=2
                ),
                Path(temp_dir) / "double-offset.wav",
            )

        row0 = row_slice(frames, row_log, 0, 60, 240)
        row2 = row_slice(frames, row_log, 2, 60, 240)
        row4 = row_slice(frames, row_log, 4, 60, 240)
        self.assertGreater(sum(row0) / len(row0), 0.15)
        self.assertLess(sum(row2) / len(row2), -0.08)
        self.assertLess(sum(row4) / len(row4), -0.18)

    def test_sample_offset_without_note_keeps_playing_voice_and_shifts_next_trigger(self) -> None:
        rows = empty_rows(5)
        rows[0][0] = Cell(period=856, sample=1)
        rows[1][0] = Cell(period=0, sample=0, effect=0x09, param=0x02)
        rows[3][0] = Cell(period=856, sample=0)

        with tempfile.TemporaryDirectory() as temp_dir:
            frames, row_log = render_frames_with_rows(
                make_song(
                    rows, speed=2, sample_data=OFFSET_TEST_SAMPLE, repeat_length=2
                ),
                Path(temp_dir) / "no-note-offset.wav",
            )

        row1 = row_slice(frames, row_log, 1, 60, 240)
        row3 = row_slice(frames, row_log, 3, 60, 240)
        self.assertGreater(sum(row1) / len(row1), 0.02)
        self.assertLess(sum(row3) / len(row3), -0.08)

    def test_oversized_sample_offset_clamps_one_shot_and_enters_loop_for_looping(self) -> None:
        one_shot_rows = empty_rows(4)
        one_shot_rows[0][0] = Cell(period=856, sample=1, effect=0x09, param=0x05)
        one_shot_rows[2][0] = Cell(period=856, sample=1)

        looping_rows = empty_rows(2)
        looping_rows[0][0] = Cell(period=856, sample=1, effect=0x09, param=0x05)

        with tempfile.TemporaryDirectory() as temp_dir:
            one_shot_frames, one_shot_log = render_frames_with_rows(
                make_song(
                    one_shot_rows,
                    speed=2,
                    sample_data=OFFSET_TEST_SAMPLE,
                    repeat_length=2,
                ),
                Path(temp_dir) / "oversized-oneshot.wav",
            )
            loop_frames, loop_log = render_frames_with_rows(
                make_song(
                    looping_rows,
                    speed=2,
                    sample_data=OFFSET_TEST_SAMPLE,
                    repeat_start=768,
                    repeat_length=256,
                ),
                Path(temp_dir) / "oversized-loop.wav",
            )

        one_shot_row0 = row_slice(one_shot_frames, one_shot_log, 0)
        one_shot_row2 = row_slice(one_shot_frames, one_shot_log, 2, 60, 240)
        self.assertLess(max(abs(value) for value in one_shot_row0), 0.01)
        self.assertGreater(sum(one_shot_row2) / len(one_shot_row2), 0.02)

        loop_row0 = row_slice(loop_frames, loop_log, 0, 60, 240)
        self.assertLess(sum(loop_row0) / len(loop_row0), -0.15)

    def test_row_log_reports_diagnostic_row_starts(self) -> None:
        rows = empty_rows(2)
        rows[0][0] = NOTE
        rows[1][0] = NOTE

        with tempfile.TemporaryDirectory() as temp_dir:
            row_log: list[tuple[int, int, int, int]] = []
            render_song(make_song(rows), Path(temp_dir) / "rows.wav", row_log=row_log)

        self.assertGreaterEqual(len(row_log), 2)
        self.assertEqual([entry[:3] for entry in row_log[:2]], [(0, 0, 0), (0, 0, 1)])
        self.assertTrue(
            all(row_log[i][3] < row_log[i + 1][3] for i in range(len(row_log) - 1))
        )


if __name__ == "__main__":
    unittest.main()
