"""Small acoustic fixtures. No network, downloaded models or Resolve needed."""
import hashlib
import io
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

import numpy as np

import alignment
import config
from srt import words_to_captions, words_to_srt
from transcribe import Segment, Transcriber, Word


def segment(*items):
    words = [Word(text, start, end, 0.9) for text, start, end in items]
    return Segment(" ".join(w.text for w in words), words[0].start, words[-1].end, words)


def logits(n, peaks):
    output = np.zeros((n, 46), dtype=np.float32)
    output[:, 0] = 8
    for frame, letter in peaks:
        output[frame, alignment._IDS[letter]] = 20
    return output


class Alignment(unittest.TestCase):
    def setUp(self):
        self.audio = np.linspace(-1, 1, 32000, dtype=np.float32)
        self.model = Mock()
        self.model.run.return_value = [logits(65, [(12, "Ö"), (19, "|"), (23, "I")])[None]]
        ctx = patch("alignment._session", return_value=self.model)
        ctx.start()
        self.addCleanup(ctx.stop)
        ctx = patch.dict(config.cfg, config.DEFAULT_CONFIG)
        ctx.start()
        self.addCleanup(ctx.stop)

    def test_repeated_letters_require_a_blank(self):
        t = alignment._IDS["T"]
        self.assertIsNone(alignment._path(logits(2, [(0, "T"), (1, "T")]), [t, t]))
        path = alignment._path(logits(3, [(0, "T"), (2, "T")]), [t, t])
        self.assertEqual(list(path), [0, 2])

    def test_moves_to_audio_before_adding_timeline_offset(self):
        s = segment(("Ö", 0.0, 0.36), ("i!", 0.36, 0.7))
        alignment.align_swedish([s], self.audio)
        self.assertEqual([w.text for w in s.words], ["Ö", "i!"])
        self.assertAlmostEqual(s.start, 0.22)
        self.assertAlmostEqual(s.words[1].start, 0.44)
        self.assertAlmostEqual(s.end, 0.56)
        self.assertIn("00:01:00,220 -->", words_to_srt([s], offset_s=60))

    def test_uses_source_clock_across_silence(self):
        segs = [segment(("Ö", 0, 0.35)), segment(("Ö", 1.5, 1.8))]
        alignment.align_swedish(segs, self.audio)
        self.assertEqual(self.model.run.call_count, 2)
        self.assertAlmostEqual(segs[1].start, 1.1 + 0.22)

    def test_windows_split_on_numbers_and_bound_long_audio(self):
        words = [Word("och", i, i + 1, 1.0) for i in range(31)]
        words[1].text = "1,5"
        windows = list(alignment._windows(words))
        self.assertEqual([len(x) for x in windows], [1, 12, 12, 5])
        self.assertEqual(windows[1][0][0], 2)

    def test_silence_or_weak_prediction_keeps_whisper(self):
        s = segment(("Ö", 0.1, 0.35))
        alignment.align_swedish([s], self.audio * 0)
        self.model.run.assert_not_called()
        self.model.run.return_value = [logits(60, [])[None]]
        alignment.align_swedish([s], self.audio)
        self.assertEqual((s.start, s.end), (0.1, 0.35))

    def test_pause_can_end_one_model_step_after_whispers_word_boundary(self):
        # The decoder can include the silence in "och" and end the word
        # just before its first sound. Allow for one 20 ms timing step.
        self.model.run.return_value = [logits(86, [(54, "O"), (56, "C"), (58, "H")])[None]]
        s = segment(("och", 0, 1.04))
        alignment.align_swedish([s], self.audio)
        self.assertAlmostEqual(s.start, 1.06)
        self.assertAlmostEqual(s.end, 1.26)
        s = segment(("och", 0, 1.02))
        alignment.align_swedish([s], self.audio)
        self.assertEqual((s.start, s.end), (0, 1.02))

    def test_distant_match_cannot_pull_a_short_word_across_a_pause(self):
        self.model.run.return_value = [logits(60, [(50, "Ö")])[None]]
        s = segment(("Ö", 0, 0.35))
        alignment.align_swedish([s], self.audio)
        self.assertEqual((s.start, s.end), (0, 0.35))

    def test_post_pause_phrase_can_start_after_whispers_end(self):
        # Both words shifted together. The second anchors the first.
        self.model.run.return_value = [logits(90, [
            (54, "V"), (56, "I"), (59, "|"), (62, "T"), (65, "V"), (68, "Å"),
        ])[None]]
        s = segment(("Vi", 0, 0.98), ("två.", 0.98, 1.4))
        alignment.align_swedish([s], self.audio)
        self.assertAlmostEqual(s.start, 1.06)
        self.assertAlmostEqual(s.words[1].start, 1.22)
        self.assertLessEqual(s.words[0].end, s.words[1].start)

    def test_another_pause_is_not_evidence_for_a_late_start(self):
        self.model.run.return_value = [logits(98, [
            (54, "V"), (56, "I"), (59, "|"), (80, "N"), (82, "U"),
        ])[None]]
        s = segment(("Vi", 0, 0.98), ("nu.", 0.98, 1.4))
        alignment.align_swedish([s], self.audio)
        self.assertEqual(s.start, 0)

    def test_repeated_take_uses_whole_nearby_word_only_once(self):
        # Greedy decoding hears the first "vi". The stronger later path
        # through "vi två" must not steal it or reuse it for both words.
        peaks = logits(96, [
            (6, "V"), (7, "V"), (9, "I"), (12, "|"), (48, "V"), (50, "I"),
            (52, "|"), (54, "T"), (57, "V"), (60, "Å"),
        ])
        peaks[6:8, alignment._IDS["V"]] = 9
        self.model.run.return_value = [peaks[None]]
        s = segment(("Vi", 0, 1.01), ("två.", 1.01, 1.4))
        alignment.align_swedish([s], self.audio)
        self.assertAlmostEqual(s.start, 0.10)
        self.assertAlmostEqual(s.words[0].end, 0.28)
        self.assertAlmostEqual(s.words[1].start, 1.06)

        s = segment(("Vi", 0, 0.24), ("vi", 0.24, 1.01), ("två.", 1.01, 1.4))
        alignment.align_swedish([s], self.audio)
        self.assertAlmostEqual(s.start, 0.10)
        self.assertAlmostEqual(s.words[1].start, 0.94)

    def test_partial_word_is_not_a_repeat(self):
        peaks = logits(90, [(6, "V"), (8, "I"), (10, "N"), (12, "|"),
                            (49, "V"), (51, "I"), (53, "|"), (55, "N"), (58, "U")])
        self.model.run.return_value = [peaks[None]]
        s = segment(("Vi", 0, 1.0), ("nu", 1.0, 1.3))
        alignment.align_swedish([s], self.audio)
        self.assertAlmostEqual(s.start, 0.96)

    def test_soft_leading_sound_can_anchor_a_word_nearby(self):
        peaks = logits(60, [(18, "O"), (20, "C"), (22, "H")])
        peaks[18, alignment._IDS["O"]] = 7.5  # ~38%, below the old threshold
        self.model.run.return_value = [peaks[None]]
        s = segment(("och", 0, 0.35))
        alignment.align_swedish([s], self.audio)
        self.assertAlmostEqual(s.start, 0.34)

    def test_weak_word_between_clear_neighbours_cannot_block_a_phrase(self):
        # Like "och jag orkade" after a breath. The old start of "jag"
        # is also where the recording places the start of "och".
        peaks = logits(80, [(17, "O"), (18, "C"), (20, "H"), (22, "|"),
                            (23, "J"), (24, "A"), (25, "G"), (27, "|"),
                            (29, "O"), (31, "R"), (33, "K"), (35, "A"),
                            (37, "D"), (39, "E")])
        peaks[23:26] = np.minimum(peaks[23:26], 1)
        peaks[23:26, 0] = 8
        self.model.run.return_value = [peaks[None]]
        s = segment(("och", 0, 0.32), ("jag", 0.32, 0.46), ("orkade", 0.46, 0.81))
        alignment.align_swedish([s], self.audio)
        self.assertEqual([round(w.start, 2) for w in s.words], [0.32, 0.44, 0.56])

    def test_second_letter_only_supports_a_nearby_match(self):
        peaks = logits(80, [(49, "V"), (50, "I")])
        peaks[49, alignment._IDS["V"]] = 4
        self.model.run.return_value = [peaks[None]]
        near = segment(("Vi", 0.50, 1.10))
        alignment.align_swedish([near], self.audio)
        self.assertAlmostEqual(near.start, 1.06)
        far = segment(("Vi", 0, 1.10))
        alignment.align_swedish([far], self.audio)
        self.assertEqual(far.start, 0)

    def test_clipped_opening_retries_once_with_more_context(self):
        # The beginning of a long word was outside the first audio window.
        clipped = logits(45, [(0, "S"), (2, "K"), (4, "A")])
        clipped[0, alignment._IDS["S"]] = 3
        full = logits(90, [(26, "S"), (30, "K"), (33, "A")])
        self.model.run.side_effect = [[clipped[None]], [full[None]]]
        s = segment(("Ska", 1.4, 1.72))
        alignment.align_swedish([s], self.audio)
        self.assertAlmostEqual(s.start, 0.70)
        self.assertEqual(self.model.run.call_count, 2)

    def test_clipped_opening_does_not_read_into_an_earlier_take(self):
        clipped = logits(45, [(0, "S"), (2, "K"), (4, "A")])
        clipped[0, alignment._IDS["S"]] = 3
        self.model.run.return_value = [clipped[None]]
        s = segment(("2", 0.0, 0.3), ("Ska", 1.0, 1.32))
        alignment.align_swedish([s], self.audio)
        self.assertEqual(self.model.run.call_count, 1)

    def test_error_in_second_window_does_not_commit_first(self):
        self.model.run.side_effect = [self.model.run.return_value, RuntimeError("offline")]
        s = segment(("Ö", 0, 0.35), ("i", 1.5, 1.8))
        with self.assertLogs("transcribe", "WARNING"):
            Transcriber._finish_timing([s], self.audio, None)
        self.assertEqual([(w.start, w.end) for w in s.words], [(0, 0.35), (1.5, 1.8)])

    def test_windows_pass_uses_original_audio_and_keeps_progress_monotonic(self):
        backend = Mock()
        backend.decode_audio.return_value = self.audio
        backend.get_speech_timestamps.return_value = [
            {"start": 0, "end": 8000}, {"start": 24000, "end": 30000}]
        engine = Transcriber.__new__(Transcriber)
        engine.model = Mock()
        word = Mock(word=" Ö", start=0.0, end=0.34, probability=0.95)
        engine.model.transcribe.return_value = ([Mock(words=[word], text="Ö", end=0.34)],
                                                Mock(duration=2.0))
        progress = []
        with patch.dict("sys.modules", {"faster_whisper.audio": backend, "faster_whisper.vad": backend}):
            segments = engine._transcribe_faster_whisper("example.wav", progress.append)
        self.assertIs(engine.model.transcribe.call_args.args[0], self.audio)
        options = engine.model.transcribe.call_args.kwargs
        self.assertEqual(options["clip_timestamps"], [0.0, 0.5, 1.5, 1.875])
        self.assertFalse(options.get("vad_filter"))
        self.assertAlmostEqual(segments[0].start, 0.22)
        self.assertEqual(progress, sorted(progress))
        self.assertEqual(progress[-1], 100)

    def test_auto_other_languages_and_opt_out_never_load_model(self):
        for language, enabled in ((None, True), ("en", True), ("sv", False)):
            with patch.dict(config.cfg, language=language, align_swedish=enabled):
                Transcriber._finish_timing([segment(("Ö", 0, 0.5))], self.audio, None)
        self.model.run.assert_not_called()


class TimingCache(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.folder = Path(directory.name)
        self.hub = Mock()
        self.hub.constants.HF_HOME = directory.name
        self.hub.constants.HF_HUB_OFFLINE = False
        digest = hashlib.sha256(b"model").hexdigest()
        self.enterContext(patch.dict("sys.modules", huggingface_hub=self.hub))
        self.enterContext(patch.multiple(alignment, _SIZE=5, _SHA256=digest))
        self.open = self.enterContext(patch("alignment.urlopen"))

    def test_verified_cache_works_offline_and_corruption_is_repaired(self):
        self.open.side_effect = [io.BytesIO(b"model"), io.BytesIO(b"model")]
        path = Path(alignment.prepare_model())
        self.hub.constants.HF_HUB_OFFLINE = True
        self.assertEqual(alignment.prepare_model(), str(path))
        self.assertEqual(self.open.call_count, 1)
        self.hub.constants.HF_HUB_OFFLINE = False
        path.write_bytes(b"wrong")
        self.assertEqual(alignment.prepare_model(), str(path))
        self.assertEqual(path.read_bytes(), b"model")
        self.assertEqual(self.open.call_count, 2)

    def test_invalid_download_leaves_no_partial_file(self):
        for data in (b"short", b"cut", b"longer"):
            self.open.return_value = io.BytesIO(data)
            with self.assertRaises(ValueError):
                alignment.prepare_model()
            self.assertEqual(list((self.folder / "resolve-whisper").iterdir()), [])

    def test_offline_fallback_only_reads_and_checks_the_old_cache(self):
        self.hub.constants.HF_HUB_OFFLINE = True
        path = self.folder / "old.onnx"
        path.write_bytes(b"truncated")
        self.hub.hf_hub_download.return_value = str(path)
        with self.assertRaisesRegex(ValueError, "checksum"):
            alignment.prepare_model()
        self.open.assert_not_called()
        self.assertTrue(self.hub.hf_hub_download.call_args.kwargs["local_files_only"])

    def test_interrupted_download_falls_back_to_verified_cache(self):
        self.open.side_effect = TimeoutError
        old = self.folder / "old.onnx"
        self.hub.hf_hub_download.return_value = str(old)
        with self.assertLogs("alignment", "WARNING"), patch("alignment._verified", return_value=True) as verify:
            self.assertEqual(alignment.prepare_model(), str(old))
        self.assertEqual(verify.call_args.args[0], old)
        self.assertTrue(self.hub.hf_hub_download.call_args.kwargs["local_files_only"])


class DisplayTime(unittest.TestCase):
    def setUp(self):
        ctx = patch.dict(config.cfg, config.DEFAULT_CONFIG, max_words_per_caption=3,
                         max_chars_per_line=22)
        ctx.start()
        self.addCleanup(ctx.stop)

    def test_short_connector_stays_with_held_word(self):
        s = segment(("Vi", 0, 0.2), ("går", 0.2, 0.5), ("hem", 0.5, 0.7),
                    ("i", 0.7, 0.79), ("kväll.", 0.79, 1.40))
        c = words_to_captions([s])
        self.assertEqual([x["text"] for x in c], ["Vi går hem", "i kväll."])
        self.assertAlmostEqual(c[0]["end"], 0.7)
        self.assertAlmostEqual(c[1]["start"], 0.7)

    def test_long_compounds_leave_room_for_the_connector(self):
        s = segment(("övergångsbestämmelserna", 0, 1.2), ("för", 1.2, 1.38),
                    ("övningsverksamheten.", 1.38, 2.45), ("Ja.", 3, 3.2))
        for fps in (23.976, 24, 25, 30, 60):
            c = words_to_captions([s], fps=fps)
            self.assertEqual([x["text"] for x in c], [w.text for w in s.words])
            self.assertEqual(c[-1]["start"], 3.0)
            for x, y in zip(c, c[1:]):
                self.assertGreaterEqual(round(x["end"] * 1000) - round(x["start"] * 1000), 250)
                self.assertLessEqual(x["end"], y["start"])

    def test_short_podcast_reply_gets_reading_time_without_shifting_the_rest(self):
        config.cfg.update(max_words_per_caption=0, max_chars_per_line=42)
        s = segment(("Jaså?", 0, 1.26), ("Ja!", 1.4, 1.46),
                    ("Precis.", 1.54, 2.4), ("Fortsätt.", 3, 4))
        cues = words_to_captions([s], fps=25)
        self.assertEqual([c["text"] for c in cues], [w.text for w in s.words])
        self.assertAlmostEqual(cues[1]["end"] - cues[1]["start"], 0.25)
        self.assertAlmostEqual(cues[1]["start"], 1.345)
        self.assertAlmostEqual(cues[2]["start"], 1.595)
        self.assertAlmostEqual(cues[3]["start"], 3)
        self.assertTrue(all(x["end"] <= y["start"] for x, y in zip(cues, cues[1:])))

    def test_exact_single_word_starts_and_natural_gaps(self):
        config.cfg["max_words_per_caption"] = 1
        s = segment(("Det", 0, 0.12), ("är", 0.12, 0.25), ("sant.", 0.7, 1.0))
        c = words_to_captions([s], fps=25)
        self.assertEqual([x["start"] for x in c], [0, 0.12, 0.7])
        self.assertEqual(c[0]["end"], 0.12)
        self.assertAlmostEqual(c[1]["end"], 0.62)
