"""Refine Swedish word times locally. Never change the transcript."""
from functools import lru_cache
import hashlib
from http.client import HTTPException
import logging
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from urllib.request import urlopen

import numpy as np

log = logging.getLogger(__name__)

_URL = ("https://github.com/delarc0/resolve-whisper/releases/download/"
        "v2026.12.29/voxrex-sv-int8.onnx")
_SHA256 = "2c6f3a03b14e126fdeaf097dfdab850ef934601fc5720c30fc1a8d6f5735dd9d"
_SIZE = 356_173_219
# KBLab/wav2vec2-large-voxrex-swedish, ca70e31c. ID 0 is CTC blank.
_IDS = {c: i for i, c in enumerate("|TEANRSILDOMKGUVFHÄÅPÖBJCYXWZÉQ", 4)}
_RATE = 16000
_STEP = 0.020  # 320 samples between predictions


def _verified(path, expected):
    with path.open("rb") as model:
        return hashlib.file_digest(model, "sha256").hexdigest() == expected


def _download(path):
    # Publish only a complete verified model, even if an install is interrupted.
    path.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=path.parent) as tmp:
        part = Path(tmp) / path.name
        with urlopen(_URL, timeout=30) as response, part.open("wb") as file:
            while chunk := response.read(1024 * 1024):
                if file.tell() + len(chunk) > _SIZE:
                    raise ValueError("Swedish timing model exceeds expected size")
                file.write(chunk)
        if part.stat().st_size != _SIZE or not _verified(part, _SHA256):
            raise ValueError("Swedish timing model failed its checksum")
        part.replace(path)


def prepare_model():
    from huggingface_hub import constants, hf_hub_download

    path = Path(constants.HF_HOME) / "resolve-whisper" / f"voxrex-{_SHA256[:12]}.onnx"
    if path.is_file() and _verified(path, _SHA256):
        return str(path)
    if not constants.HF_HUB_OFFLINE:
        try:
            log.info("Downloading the Swedish timing model (356 MB).")
            _download(path)
            return str(path)
        except (OSError, HTTPException) as exc:
            log.warning("Timing download failed (%s). Checking previous cache.", type(exc).__name__)

    # An editor updating offline may still have the previous model.
    old = hf_hub_download(
        "FredrikKarlssonSpeech/wav2vec2-large-voxrex-swedish-onnx", "onnx/model_int8.onnx",
        revision="f71aa92d5cebc58399b2fcd612847ac9f295f5d6", local_files_only=True,
    )
    if not _verified(Path(old), "57f8a97165a3864b2fbc6d222e20c9ac17e5251e39b5fb4f68c45ff1811345f1"):
        raise ValueError("Cached Swedish timing model failed its checksum")
    log.info("Using the previous cached Swedish timing model.")
    return old


@lru_cache(maxsize=1)
def _session():
    import onnxruntime as ort

    options = ort.SessionOptions()
    options.intra_op_num_threads = 4
    return ort.InferenceSession(prepare_model(), options, providers=["CPUExecutionProvider"])


def _path(logits, labels):
    """Best CTC path through the given letters, allowing extra audio at either end."""
    # Odd states emit letters. Even states wait on a blank. A jump over
    # a blank is legal only between different letters (e.g. not the ll in kväll).
    states = np.zeros(2 * len(labels) + 1, dtype=np.int32)
    states[1::2] = labels
    jump = np.zeros_like(states, dtype=bool)
    jump[3::2] = states[3::2] != states[1:-2:2]
    score = np.full(len(states), -np.inf)
    score[0] = 0
    back = np.empty((len(logits), len(states)), dtype=np.int8)
    best, last = -np.inf, -1
    for t, frame in enumerate(logits):
        step = np.roll(score, 1)
        step[0] = -np.inf
        skip = np.roll(score, 2)
        skip[~jump] = -np.inf
        choices = np.stack((score, step, skip))
        back[t] = choices.argmax(axis=0)
        score = choices.max(axis=0) + frame[states] - frame.max()
        score[0] = 0
        if score[-2] > best:
            best, last = score[-2], t
    if last < 0:
        return None
    positions = np.zeros(len(labels), dtype=np.int32)
    state = len(states) - 2
    for t in range(last, -1, -1):
        if state % 2:
            positions[state // 2] = t
        state -= int(back[t, state])
        if not state:
            break
    return positions


def _windows(words):
    """Bound inference memory and keep audio on either side of a pause separate."""
    window = []
    for i, w in enumerate(words):
        text = re.sub(r"[^\w]", "", w.text.upper())
        valid = text and all(c in _IDS for c in text) and 0 <= w.start <= w.end <= w.start + 12
        if window and (not valid or w.start - words[i - 1].end >= 0.6
                       or w.end - words[window[0][0]].start > 12):
            yield window
            window = []
        if valid:
            window.append((i, text))
    if window:
        yield window


def _heard_words(probs):
    """Read whole words without forcing the transcript, to spot repeated takes."""
    letters = []
    previous = 0
    first = last = 0
    for frame, label in enumerate(probs.argmax(axis=1)):
        if label == _IDS["|"] and letters:
            yield letters, first, last
            letters = []
        elif label > _IDS["|"]:
            if not letters:
                first = frame
            if label != previous:
                letters.append(label)
            last = frame
        previous = label
    if letters:
        yield letters, first, last


def _word_peaks(window, words, labels, path, probs, offset):
    """Prefer a complete nearby reading over a better-scoring later take."""
    readings = None
    pos = free = 0
    for index, token in window:
        ids = labels[pos:pos + len(token)]
        first, last = int(path[pos]), int(path[pos + len(token) - 1])
        confidence = probs[first, ids[0]]
        # A soft initial consonant can sit right beside a clear vowel.
        # This can support a local correction, never a distant jump.
        if (len(ids) > 1 and confidence < 0.1 and path[pos + 1] - first <= 2
                and probs[path[pos + 1], ids[1]] >= 0.1):
            confidence = 0.1
        pos += len(token) + 1
        expected = round((words[index].start - offset) / _STEP)
        if first - expected > 30:  # 600 ms
            if readings is None:
                readings = list(_heard_words(probs))
            earlier = [(a, b) for text, a, b in readings if text == ids and
                       free <= a and b < first and abs(a - expected) <= 15
                       and probs[a, ids[0]] >= 0.5]
            if earlier:
                first, last = min(earlier, key=lambda span: abs(span[0] - expected))
                confidence = probs[first, ids[0]]
        free = last + 1
        yield index, first, last, confidence


def _matches(model, audio, words, window, preroll=0.4):
    head = window[0][0]
    start = max(0, round((words[head].start - preroll) * _RATE))
    stop = round((words[window[-1][0]].end + 0.7) * _RATE)
    x = audio[start:stop]
    text = "|".join(t for _, t in window)
    if len(x) < max(1600, len(text) * 320):
        return
    variance = x.var()
    if not np.isfinite(variance) or variance < 1e-10:
        return
    x = (x - x.mean()) / np.sqrt(variance + 1e-7)
    logits = model.run(None, {"input_values": x[None, :]})[0][0]
    if not np.isfinite(logits).all():
        return
    labels = [_IDS[c] for c in text]
    path = _path(logits, labels)
    if path is None:
        return
    probs = np.exp(logits - logits.max(axis=1, keepdims=True))
    probs /= probs.sum(axis=1, keepdims=True)
    # When a weak first sound touches the left edge, the beginning of
    # a word may have been cut off. Retry once with 800 ms of correction
    # room plus the usual 400 ms of context, without reading a prior take.
    if (preroll == 0.4 and start > 0 and path[0] < 10 and probs[path[0], labels[0]] < 0.1
            and (not head or words[head].start - words[head - 1].end >= 1.2)):
        retry = list(_matches(model, audio, words, window, preroll=1.2))
        if retry and retry[0][0] == head:
            yield from retry
            return
    peaks = list(_word_peaks(window, words, labels, path, probs, start / _RATE))
    for k, (index, first, last, confidence) in enumerate(peaks):
        # Lead by one model step. The final letter's peak precedes its
        # release, so leave a short tail unless the next word comes first.
        onset = max(0.0, start / _RATE + int(first) * _STEP - _STEP)
        end = min(len(audio) / _RATE, start / _RATE + int(last) * _STEP + 0.10)
        # Whisper sometimes assigns a pause to the following word and
        # ends it just before speech. Allow one step of rounding at that
        # edge, measured in samples to avoid floating-point boundary errors.
        word = words[index]
        within_span = round((onset - word.end) * _RATE) <= round(_STEP * _RATE)
        shift = onset - word.start
        if confidence < 0.10:
            # A reduced word squeezed between two strong peaks can block
            # its predecessor entirely. Keep it inside that short phrase.
            if not (0 < k < len(peaks) - 1 and 0 < shift <= 0.3):
                continue
            _, prev_first, prev_last, before = peaks[k - 1]
            _, next_first, _, after = peaks[k + 1]
            if (min(before, after) < 0.5 or next_first - prev_last > 15
                    or start / _RATE + prev_first * _STEP < word.start):
                continue
        if abs(shift) > 0.8:
            # To go past Whisper's end, require two adjacent confident
            # words in the same window. A single distant sound is unsafe.
            followed = (k + 1 < len(peaks) and peaks[k + 1][3] >= 0.5
                        and peaks[k + 1][1] - last <= 15)
            if confidence < 0.5 or shift < 0 or shift > 2 or not (within_span or followed):
                continue
        if abs(end - word.end) > 0.8 and shift <= 0.8:
            end = max(onset + _STEP, word.end)
        yield index, onset, end


def _apply(words, matches):
    # Work backwards so a later word with no usable match is a fixed boundary.
    # A previous Whisper end often falls inside the newly aligned word.
    moved = 0
    for i, start, end in reversed(matches):
        word = words[i]
        if i and start <= words[i - 1].start:
            continue
        if i + 1 < len(words):
            end = min(end, words[i + 1].start)
        if round((end - start) * _RATE) < round(_STEP * _RATE):
            continue
        word.start, word.end = start, end
        if i:
            words[i - 1].end = min(words[i - 1].end, start)
        moved += 1
    return moved


def align_swedish(segments, audio, on_progress=None):
    """Align the recognized words, committing only after all windows succeed."""
    words = [w for s in segments for w in s.words]
    if not words:
        return
    matches = []
    for window in _windows(words):
        matches.extend(_matches(_session(), audio, words, window))
        if on_progress:
            on_progress(85 + int(14 * (window[-1][0] + 1) / len(words)))
    moved = _apply(words, matches)
    for segment in segments:
        if segment.words:
            segment.start, segment.end = segment.words[0].start, segment.words[-1].end
    log.info("Swedish speech alignment matched %d of %d words.", moved, len(words))
