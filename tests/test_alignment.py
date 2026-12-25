"""Small acoustic fixtures. No network, downloaded models or Resolve needed."""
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

    def test_checksum_rejects_bad_download(self):
        hub = Mock()
        with tempfile.TemporaryDirectory() as folder, patch.dict("sys.modules", huggingface_hub=hub):
            path = Path(folder) / "model.onnx"
            path.write_bytes(b"truncated")
            hub.hf_hub_download.return_value = path
            with self.assertRaisesRegex(ValueError, "checksum"):
                alignment.prepare_model()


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

    def test_exact_single_word_starts_and_natural_gaps(self):
        config.cfg["max_words_per_caption"] = 1
        s = segment(("Det", 0, 0.12), ("är", 0.12, 0.25), ("sant.", 0.7, 1.0))
        c = words_to_captions([s], fps=25)
        self.assertEqual([x["start"] for x in c], [0, 0.12, 0.7])
        self.assertEqual(c[0]["end"], 0.12)
        self.assertAlmostEqual(c[1]["end"], 0.62)
