"""Model selection and source timing without downloading weights in CI."""
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

import numpy as np

import config
from srt import words_to_srt
from transcribe import Transcriber


class ModelSelection(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.local = Path(folder.name)
        for context in (
            patch.multiple(config, IS_MAC=True, KB_WHISPER_MLX_DEFAULT=folder.name),
            patch.dict(config.cfg, config.DEFAULT_CONFIG),
        ):
            context.start()
            self.addCleanup(context.stop)

    def test_only_explicit_swedish_uses_kb(self):
        self.assertEqual(config.model_for_language("SV"), config.KB_WHISPER_MLX)
        for lang in (None, "", "auto", "en", "fi"):
            self.assertEqual(config.model_for_language(lang), config.MODEL_SIZE)
        config.cfg["use_kb_whisper"] = False
        self.assertEqual(config.model_for_language("sv"), config.MODEL_SIZE)

    def test_complete_local_conversion_wins(self):
        (self.local / "weights.npz").touch()
        self.assertEqual(config.model_for_language("sv"), config.KB_WHISPER_MLX)
        (self.local / "config.json").touch()
        self.assertEqual(config.model_for_language("sv"), str(self.local))
        config.cfg["kb_whisper_mlx_path"] = str(self.local / "missing")
        self.assertEqual(config.model_for_language("sv"), config.MODEL_SIZE)

    def test_download_is_pinned_and_failed_load_retries_stock(self):
        hub = Mock()
        hub.snapshot_download.return_value = "/snapshot"
        model = Mock()
        model.dims.n_text_layer = 32
        model.dims.n_text_head = 20
        holder = Mock()
        holder.get_model.side_effect = [ValueError("broken weights"), model]
        modules = {"mlx": Mock(), "mlx.core": Mock(), "mlx_whisper": Mock(),
                   "mlx_whisper.transcribe": Mock(ModelHolder=holder),
                   "huggingface_hub": hub, "silero_vad": Mock()}
        with patch.dict(sys.modules, modules):
            engine = Transcriber()
        hub.snapshot_download.assert_called_once_with(
            repo_id=config.KB_WHISPER_MLX, revision=config.KB_WHISPER_MLX_REVISION,
            allow_patterns=["config.json", "weights.safetensors"])
        self.assertEqual([c.args[0] for c in holder.get_model.call_args_list],
                         ["/snapshot", config.MODEL_SIZE])
        self.assertEqual(model.set_alignment_heads.call_args.args[0].shape, (10, 2))
        self.assertEqual(engine.model_name, config.MODEL_SIZE)

    def test_cuda_tries_kb_on_cpu_then_stock_on_gpu(self):
        backend = Mock()
        backend.WhisperModel.side_effect = [OSError(), OSError(), object()]
        with patch.multiple(config, IS_MAC=False, DEVICE="cuda", COMPUTE_TYPE="float16"), \
                patch("platforminfo.add_cuda_dll_dir"), \
                patch.dict(sys.modules, faster_whisper=backend):
            engine = Transcriber()
        self.assertEqual([(c.args[0], c.kwargs["device"])
                          for c in backend.WhisperModel.call_args_list],
                         [(config.KB_WHISPER_CT2, "cuda"), (config.KB_WHISPER_CT2, "cpu"),
                          (config.MODEL_SIZE, "cuda")])
        self.assertEqual(engine.model_name, config.MODEL_SIZE)


class SpeechTiming(unittest.TestCase):
    def setUp(self):
        self.engine = Transcriber.__new__(Transcriber)
        self.engine.model_name = "test"
        self.decoder = Mock()
        self.engine._mlx = self.decoder
        self.engine._vad = Mock()
        self.detect = Mock(return_value="sv")
        self.engine._detect_language = self.detect
        self.audio = np.ones(20 * 16000, dtype=np.float32)
        self.engine._load_mono_16k = Mock(return_value=self.audio)

    def test_second_voice_starts_after_pause_plus_timeline_offset(self):
        vad = Mock()
        vad.get_speech_timestamps.return_value = [
            {"start": 8000, "end": 48000}, {"start": 262528, "end": 304000}]
        self.decoder.transcribe.side_effect = [
            {"language": "sv", "segments": [{"words": [
                {"word": word, "start": 0.1, "end": 0.9}]}]}
            for word in ("Först.", "Sedan.")
        ]
        with patch.dict(sys.modules, silero_vad=vad), patch.dict(config.cfg, language=None):
            segments = self.engine._transcribe_mlx("speech.wav")
        first, second = self.decoder.transcribe.call_args_list
        self.assertEqual(len(first.args[0]), 40000)
        self.assertEqual(len(second.args[0]), 41472)
        self.detect.assert_called_once()
        self.assertEqual(self.detect.call_args.args[1], [(8000, 48000), (262528, 304000)])
        self.assertEqual(first.kwargs["language"], "sv")
        self.assertEqual(second.kwargs["language"], "sv")
        self.assertAlmostEqual(segments[1].words[0].start, 16.508)
        self.assertIn("00:00:21,508 -->", words_to_srt(segments, offset_s=5))

    def test_failed_detector_keeps_the_entire_recording(self):
        vad = Mock()
        vad.get_speech_timestamps.side_effect = RuntimeError("unavailable")
        with patch.dict(sys.modules, silero_vad=vad):
            self.assertEqual(self.engine._speech_ranges(self.audio), [(0, len(self.audio))])

    def test_digital_silence_never_reaches_decoder(self):
        self.audio.fill(0)
        self.assertEqual(self.engine._transcribe_mlx("quiet.wav"), [])
        self.decoder.transcribe.assert_not_called()


class WordBoundaries(unittest.TestCase):
    def segment(self, tokens, language="sv"):
        from transcribe import _caption_segment
        raw = [(token, i / 2, (i + 1) / 2, 0.9) for i, token in enumerate(tokens)]
        return _caption_segment("".join(tokens), raw, language)

    def test_hyphen_and_signs_stay_with_words_on_both_backends(self):
        seg = self.segment([" Ett", " e", "-post", " 24", "/7", " H", "&", "M", " 50", "%", " 20", " €"])
        self.assertEqual(seg.text, "Ett e-post 24/7 H&M 50% 20 €")
        self.assertEqual(seg.words[1].end, 1.5)
        self.assertEqual(seg.words[4].text, "50%")

    def test_keep_spaceless_languages_chunkable(self):
        seg = self.segment(["日本", "語"], "ja")
        self.assertEqual(len(seg.words), 2)

    def test_figures_survive_reels_format(self):
        seg = self.segment([" -5", " grader", " $50", " 1", " 500", " kronor", " lab37", ".io"])
        with patch.dict(config.cfg, max_words_per_caption=1, uppercase=False):
            cues = words_to_srt([seg], strip_punctuation=True)
        for expected in ("-5", "$50", "1 500", "lab37.io"):
            self.assertIn(expected, cues.splitlines())

    def test_german_preposition_is_not_an_english_hesitation(self):
        seg = self.segment([" Morgen", " um", " acht"], "de")
        self.assertEqual(seg.text, "Morgen um acht")
