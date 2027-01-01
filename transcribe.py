"""
Whisper transcription engine with word-level timestamps.
Adapted from a real-time dictation transcriber for file-based captioning.
"""
import logging
from dataclasses import dataclass

from config import CAPTION_SYMBOLS, cfg
import config as _config

log = logging.getLogger(__name__)


# Both OpenAI large-v3 and KBLab/kb-whisper-large specify these ten
# alignment_heads in generation_config.json. The MLX weights omit them.
# Averaging over the default 320 heads can collapse 30 s of speech into
# the first few frames, losing words during timestamp alignment.
_LARGE_V3_HEADS = (
    (7, 0), (10, 17), (12, 18), (13, 12), (16, 1),
    (17, 14), (19, 11), (21, 4), (24, 1), (25, 6),
)


class TranscriptionError(RuntimeError):
    """Whisper itself failed: no model, no GPU memory, undecodable audio.

    Distinct from "the model ran and heard nothing", which is an empty
    segment list. Collapsing the two sent users with a half-downloaded
    model off to check their in/out points.
    """

# Only remove unambiguous hesitations in languages we know. "um" is a
# preposition in German and Swedish "liksom" can mean "as well as".
FILLER_WORDS = {
    "en": {"um", "uh", "uhm", "hmm", "ah", "eh"},
    "sv": {"öh", "äh", "eh", "hmm", "asså"},
}

# Whisper hallucination patterns (common on silence/noise)
HALLUCINATIONS = {
    "thank you",
    "thanks for watching",
    "subscribe",
    "tack för att ni tittade",
    "tack för att du tittade",
    "undertextning",
}

# Only treat a HALLUCINATIONS match as fake when word confidence is ALSO low.
# A genuinely spoken closing "Thank you." carries high word probabilities;
# silence-hallucinated text does not. Without this gate, real speech that
# happens to match the list is silently deleted -- and on Mac the VAD
# pre-pass already removes the silence that breeds hallucinations, so a
# surviving match is more likely real than fake.
_HALLUCINATION_MAX_AVG_PROB = 0.5


@dataclass
class Word:
    text: str
    start: float   # seconds
    end: float     # seconds
    probability: float


@dataclass
class Segment:
    text: str
    start: float
    end: float
    words: list  # list of Word


def clean_word(text: str, language=None) -> str:
    """Clean a single word - remove filler words and Whisper annotations."""
    stripped = text.strip()
    if not stripped:
        return ""

    # Whisper annotations: [Music], [Applause], (skratt), and the same with
    # trailing punctuation ("[Musik],"). Test the token with surrounding
    # punctuation removed, otherwise "[Musik]," failed the endswith check
    # and leaked "Musik]," into the caption.
    core = stripped.strip(".,!?;:…\"'")
    if len(core) >= 2 and core[0] in "[(" and core[-1] in "])":
        return ""

    # Remove stray bracket artifacts
    stripped = stripped.strip("[]")
    if not stripped:
        return ""

    # A token with no word characters at all is an artifact, not a word
    # (bare "-", "...", "♪"). Left in, it becomes a caption whose text is
    # empty once punctuation is stripped.
    if not any(ch.isalnum() or ch in CAPTION_SYMBOLS for ch in stripped):
        return ""

    lower = stripped.lower().strip(".,!?;:")
    if lower in FILLER_WORDS.get(language, ()):
        return ""
    return stripped


def is_hallucination(text: str, avg_word_probability: float = 0.0) -> bool:
    """Check if a full segment is a known hallucination.

    Matches the known-phrase list AND requires low word confidence
    (avg_word_probability <= _HALLUCINATION_MAX_AVG_PROB). Callers that have
    no word probabilities can pass 0.0 to keep the old text-only behavior.
    """
    lower = text.lower().strip().strip(".,!?;:…")
    if lower not in HALLUCINATIONS:
        return False
    return avg_word_probability <= _HALLUCINATION_MAX_AVG_PROB


def _avg_probability(probs) -> float:
    """Mean of an iterable of probabilities; 0.0 when empty/unavailable."""
    probs = [p for p in probs if p is not None]
    if not probs:
        return 0.0
    return sum(probs) / len(probs)


def _caption_segment(text, raw_words, language, offset=0.0, limit=float("inf")):
    """Join Whisper subwords before filtering or deciding caption boundaries."""
    pieces = []
    # Whisper groups words by spaces except in languages with no such boundary.
    spaced = language not in {"zh", "ja", "th", "lo", "my", "yue", "km"}
    for token, start, end, prob in raw_words:
        if not token or not token.strip():
            continue
        if start is None or end is None:
            log.warning("Skipping a word without timestamps.")
            continue
        start = min(limit, offset + max(0.0, float(start)))
        end = min(limit, offset + max(0.0, float(end)))
        prob = 1.0 if prob is None else float(prob)
        if pieces and spaced and not token[0].isspace():
            # Whisper may return " e", "-post" or " 50", "%". The suffix
            # shares the word's confidence and extends its end time.
            pieces[-1].text += token
            pieces[-1].end = max(pieces[-1].end, end)
        else:
            pieces.append(Word(token.strip(), start, end, prob))

    if is_hallucination(text, _avg_probability(w.probability for w in pieces)):
        return None
    threshold = cfg.get("min_word_probability", 0.0) or 0.0
    words = []
    for word in pieces:
        cleaned = clean_word(word.text, language)
        if cleaned and word.probability >= threshold:
            word.text = cleaned
            words.append(word)
        elif (words and word.text[-1] in ".!?" and words[-1].text[-1] not in ".!?"
              and word.text.lower().strip(".,!?;:") in FILLER_WORDS.get(language, ())):
            words[-1].text += word.text[-1]
    if not words:
        return None
    return Segment(" ".join(w.text for w in words), words[0].start, words[-1].end, words)


def decode_audio_pyav(audio_path: str):
    """Decode the first audio stream to the mono 16 kHz array faster-whisper accepts."""
    import av
    import numpy as np

    # faster-whisper 1.2.1's file reader passes metadata_errors to av.open,
    # an option removed in PyAV 19. Keep the same signed 16-bit conversion.
    pcm = bytearray()
    resampler = av.AudioResampler(format="s16", layout="mono", rate=16000)

    def resample(frame):
        for chunk in resampler.resample(frame):
            pcm.extend(chunk.to_ndarray().tobytes())

    with av.open(audio_path) as source:
        for packet in source.demux(audio=0):
            try:
                frames = packet.decode()
            except av.error.InvalidDataError:
                continue
            for frame in frames:
                frame.pts = None  # Keep the sample clock across timestamp discontinuities.
                resample(frame)
        resample(None)  # Flush the last partial frame.
    return np.frombuffer(pcm, dtype=np.int16).astype(np.float32) / 32768.0


def _swedish_timing():
    return cfg["align_swedish"] and (cfg["language"] or "").lower() == "sv"


class Transcriber:
    def __init__(self):
        self._vad = None
        self.model = None
        self._device = _config.DEVICE
        # Pick the model from the configured language: Swedish -> KB-Whisper,
        # everything else -> large-v3. Resolved once here since cfg["language"]
        # is set before the Transcriber is built.
        self.model_name = _config.model_for_language(cfg.get("language"))
        if self.model_name != _config.MODEL_SIZE:
            log.info(f"Swedish selected -> using KB-Whisper ({self.model_name}).")
        if _config.IS_MAC:
            import mlx_whisper
            self._mlx = mlx_whisper
            log.info(f"Loading model '{self.model_name}' with MLX (Metal)...")
            try:
                self._warm_mlx()
            except Exception as e:
                if self.model_name == _config.MODEL_SIZE:
                    raise
                log.warning(f"KB-Whisper MLX load failed ({e}). "
                            f"Falling back to {_config.MODEL_SIZE}.")
                self.model_name = _config.MODEL_SIZE
                self._warm_mlx()

            # Split at long pauses before asking MLX for word timestamps.
            try:
                from silero_vad import load_silero_vad
                self._vad = load_silero_vad(onnx=True)
                log.info("VAD (silero-vad ONNX) loaded.")
            except Exception as e:
                log.warning(f"VAD model load failed: {e}; falling back to whole-file transcription.")
                self._vad = None
        else:
            self.model = self._load_faster_whisper()
        log.info("Model loaded.")

    def _load_faster_whisper(self):
        from faster_whisper import WhisperModel

        devices = [(_config.DEVICE, _config.COMPUTE_TYPE or "default")]
        if _config.DEVICE == "cuda":
            import platforminfo
            platforminfo.add_cuda_dll_dir()
            devices.append(("cpu", "int8"))

        # Try KB on CPU before giving up Swedish specialization. A missing
        # model can fail on both devices, so also try stock on the GPU.
        models = [self.model_name]
        if self.model_name != _config.MODEL_SIZE:
            models.append(_config.MODEL_SIZE)
        for name in models:
            for device, precision in devices:
                log.info(f"Loading model '{name}' on {device} ({precision})...")
                try:
                    model = WhisperModel(name, device=device, compute_type=precision)
                except Exception as e:
                    if name == models[-1] and device == devices[-1][0]:
                        raise
                    log.warning(f"Could not load {name} on {device} ({e}). Trying fallback.")
                else:
                    self.model_name = name
                    self._device = device
                    return model

    def _warm_mlx(self):
        import mlx.core as mx
        import numpy as np
        from mlx_whisper.transcribe import ModelHolder

        if self.model_name == _config.KB_WHISPER_MLX:
            from huggingface_hub import snapshot_download
            self.model_name = snapshot_download(
                repo_id=self.model_name,
                revision=_config.KB_WHISPER_MLX_REVISION,
                allow_patterns=["config.json", "weights.safetensors"],
            )
        # Configure the same cached model that transcribe() will use. A
        # custom conversion of a different size keeps its own defaults.
        model = ModelHolder.get_model(self.model_name, dtype=mx.float16)
        self.model = model
        if (model.dims.n_text_layer, model.dims.n_text_head) == (32, 20):
            model.set_alignment_heads(np.asarray(_LARGE_V3_HEADS, dtype=np.int32))

    def transcribe(self, audio_path: str, on_progress=None) -> list:
        """
        Transcribe an audio file and return segments with word-level timestamps.

        Args:
            audio_path: Path to WAV/audio file
            on_progress: Optional callback(percent: int) called as segments complete

        Returns:
            List of Segment objects, each containing Word objects with timing.
        """
        try:
            if _config.IS_MAC:
                return self._transcribe_mlx(audio_path, on_progress)
            try:
                return self._transcribe_faster_whisper(audio_path, on_progress)
            except (RuntimeError, OSError) as exc:
                # CTranslate2 can load its GPU libraries lazily, even after
                # returning several segments. Discard that partial result.
                if self._device != "cuda" or not any(
                        name in str(exc).lower() for name in ("cuda", "cublas", "cudnn")):
                    raise
                log.warning(f"GPU transcription failed ({exc}). Retrying on CPU.")
            from faster_whisper import WhisperModel
            self.model = WhisperModel(self.model_name, device="cpu", compute_type="int8")
            self._device = "cpu"
            return self._transcribe_faster_whisper(audio_path, on_progress)
        except Exception as e:
            log.error(f"Transcription failed: {e}")
            raise TranscriptionError(str(e)) from e

    @staticmethod
    def _finish_timing(segments, audio, on_progress):
        if segments and _swedish_timing():
            try:
                from alignment import align_swedish
                if on_progress:
                    on_progress(85)
                align_swedish(segments, audio, on_progress)
            except Exception as exc:
                log.warning("Swedish alignment unavailable (%s). Keeping Whisper times.",
                            type(exc).__name__)
        if on_progress:
            try:
                on_progress(100)
            except Exception:
                pass
        return segments

    def _transcribe_faster_whisper(self, audio_path: str, on_progress=None) -> list:
        kwargs = dict(
            beam_size=cfg["beam_size"],
            language=cfg["language"],
            word_timestamps=True,
            condition_on_previous_text=True,
            patience=2.0,
            hallucination_silence_threshold=2.0,
        )

        # Optional: initial prompt for domain/style hints
        if cfg.get("initial_prompt"):
            kwargs["initial_prompt"] = cfg["initial_prompt"]

        if self.model is None:
            raise TranscriptionError("faster-whisper model is unavailable")
        # Decode once, before the backend removes silence for VAD. Use
        # the same source clock for recognition and alignment as on Mac.
        from faster_whisper.vad import get_speech_timestamps

        audio = decode_audio_pyav(str(audio_path))
        speech = get_speech_timestamps(audio, min_silence_duration_ms=1000, speech_pad_ms=400)
        if not speech:
            return self._finish_timing([], audio, on_progress)
        # Feed separate source ranges instead of concatenating speech.
        # On repeated takes the decoder can otherwise discard the second
        # sentence as a duplicate even when it is seconds later.
        kwargs["clip_timestamps"] = [
            span[key] / 16000 for span in speech for key in ("start", "end")
        ]
        raw_segments, info = self.model.transcribe(audio, **kwargs)

        duration = info.duration if info else 0.0

        if cfg["language"] is None and info:
            log.info(f"Detected language: {info.language} ({info.language_probability:.0%})")

        segments = []
        last_pct = -1
        ceiling = 85 if _swedish_timing() else 99
        for seg in raw_segments:
            # Report progress based on segment position vs total duration
            if on_progress and duration > 0:
                try:
                    pct = min(int(seg.end / duration * ceiling), ceiling)
                    if pct > last_pct:
                        last_pct = pct
                        on_progress(pct)
                except Exception:
                    pass

            words = ((w.word, w.start, w.end, w.probability) for w in (seg.words or []))
            segment = _caption_segment(seg.text, words, cfg["language"] or getattr(info, "language", None))
            if segment:
                segments.append(segment)

        return self._finish_timing(segments, audio, on_progress)

    @staticmethod
    def _find_tool(name: str):
        """Locate ffmpeg/ffprobe even when Resolve launches us with a bare
        PATH (Homebrew/ffmpeg live outside the default). Delegates to the
        platform boundary."""
        import platforminfo
        return platforminfo.find_tool(name)

    @classmethod
    def _load_mono_16k_ffmpeg(cls, audio_path: str):
        """Decode any codec to mono 16kHz float32 via ffmpeg.

        Fallback for formats libsndfile can't open - notably the AAC/.mp4
        that Resolve 21's factory 'Audio Only' preset renders. ffmpeg is a
        hard dependency of mlx_whisper, so it's always present when the
        pipeline can run at all.
        """
        import subprocess
        import numpy as np

        ffmpeg = cls._find_tool("ffmpeg")
        if not ffmpeg:
            raise RuntimeError("ffmpeg not found for audio decode fallback")
        proc = subprocess.run(
            [ffmpeg, "-nostdin", "-v", "error", "-i", audio_path,
             "-f", "s16le", "-ac", "1", "-ar", "16000", "-"],
            capture_output=True, timeout=600,
        )
        if proc.returncode != 0 or not proc.stdout:
            raise RuntimeError(
                f"ffmpeg decode failed: {proc.stderr.decode(errors='replace')[:200]}")
        pcm = np.frombuffer(proc.stdout, dtype=np.int16)
        return pcm.astype(np.float32) / 32768.0

    @classmethod
    def _load_mono_16k(cls, audio_path: str):
        """Read audio in 30-second blocks, downmix to mono, resample to 16kHz.

        Block-wise loading keeps peak memory bounded by one block at the
        source sample rate (~10MB at 48kHz stereo) instead of materialising
        the whole file twice (raw + resampled). Important for hour-long
        interviews on 16GB machines.

        Codecs libsndfile can't read (AAC etc.) fall back to an ffmpeg
        decode so the VAD pre-pass never silently drops out.
        """
        import soundfile as sf
        import numpy as np

        try:
            info = sf.info(audio_path)
        except Exception:
            log.info("libsndfile can't read this format; decoding via ffmpeg.")
            return cls._load_mono_16k_ffmpeg(audio_path)
        # The decoder now shares this audio with VAD. Use ffmpeg's filtered
        # resampler for camera audio, as MLX does when given a file path.
        if info.samplerate != 16000 and cls._find_tool("ffmpeg"):
            return cls._load_mono_16k_ffmpeg(audio_path)
        sr = info.samplerate
        target_sr = 16000
        block = sr * 30
        ratio = target_sr / float(sr) if sr != target_sr else 1.0

        chunks = []
        with sf.SoundFile(audio_path, "r") as f:
            while True:
                data = f.read(block, dtype="float32")
                if data.size == 0:
                    break
                if data.ndim > 1:
                    data = data.mean(axis=1)
                if sr != target_sr:
                    new_len = int(round(len(data) * ratio))
                    if new_len == 0:
                        # Sub-sample-length tail block: appending it raw would
                        # inject source-rate samples into a 16kHz stream and
                        # shift every later VAD timestamp. Drop it (<1ms).
                        continue
                    xp = np.arange(len(data), dtype=np.float32)
                    x = np.linspace(0, len(data), num=new_len, endpoint=False, dtype=np.float32)
                    data = np.interp(x, xp, data).astype(np.float32)
                chunks.append(data)

        if not chunks:
            return np.array([], dtype=np.float32)
        return np.concatenate(chunks)

    @staticmethod
    def get_audio_duration(audio_path: str) -> float:
        """Return audio duration in seconds, or 0.0 on failure."""
        import platforminfo
        return platforminfo.audio_duration_s(audio_path)

    def _speech_ranges(self, audio):
        """Half-open sample ranges in the original mono 16 kHz recording."""
        whole = [(0, len(audio))]
        if self._vad is None:
            return whole
        try:
            from silero_vad import get_speech_timestamps

            speech = get_speech_timestamps(
                audio, self._vad, sampling_rate=16000, return_seconds=False,
                speech_pad_ms=200, threshold=0.4,
                # Keep short breaths inside a sentence for decoding context.
                min_silence_duration_ms=1000,
            )
            if not speech:
                # A quiet voice may fall below the detector's threshold.
                log.warning("VAD found no speech regions. Using whole file.")
                return whole
            return [(s["start"], s["end"]) for s in speech]
        except Exception as e:
            log.warning(f"VAD pre-pass failed ({e}). Using whole file.")
            return whole

    def _detect_language(self, audio, ranges):
        """Use up to 30 seconds of speech so a short greeting cannot decide Auto."""
        import mlx.core as mx
        import numpy as np
        from mlx_whisper.audio import N_FRAMES, N_SAMPLES, log_mel_spectrogram, pad_or_trim

        samples = []
        remaining = N_SAMPLES
        for start, end in ranges:
            chunk = audio[start:min(end, start + remaining)]
            samples.append(chunk)
            remaining -= len(chunk)
            if remaining <= 0:
                break
        if self.model is None:
            raise TranscriptionError("MLX model is unavailable")
        # Pad the waveform before converting to log-Mel. Zero features do
        # not represent silence to the language classifier.
        mel = log_mel_spectrogram(np.concatenate(samples), n_mels=self.model.dims.n_mels,
                                  padding=remaining)
        _, probabilities = self.model.detect_language(pad_or_trim(mel, N_FRAMES, axis=-2).astype(mx.float16))
        return max(probabilities, key=probabilities.get)

    def _transcribe_mlx(self, audio_path: str, on_progress=None) -> list:
        audio = self._load_mono_16k(audio_path)
        if not audio.any():
            return []
        language = cfg["language"]
        # mlx-whisper 0.4.3 advances to each clip end but ignores subsequent
        # clip starts. After a pause, the first word can land seconds early.
        # Slice the shared buffer and put each word back on the source clock.
        segments = []
        ranges = self._speech_ranges(audio)
        if language is None and len(ranges) > 1:
            language = self._detect_language(audio, ranges)
            log.info(f"Detected language: {language}")
        for start, end in ranges:
            result = self._mlx.transcribe(
                audio[start:end], path_or_hf_repo=self.model_name,
                language=language, word_timestamps=True,
                condition_on_previous_text=False, initial_prompt=cfg.get("initial_prompt"),
            )
            if language is None and result.get("language"):
                language = result["language"]
                log.info(f"Detected language: {language}")
            for seg in result.get("segments", []):
                words = ((w.get("word") or w.get("text"), w.get("start"),
                          w.get("end"), w.get("probability"))
                         for w in (seg.get("words") or []))
                segment = _caption_segment(seg.get("text", ""), words, language,
                                           start / 16000, end / 16000)
                if segment:
                    segments.append(segment)

        return self._finish_timing(segments, audio, on_progress)
