"""Refine Swedish word times locally. Never change the transcript."""
from functools import lru_cache
import hashlib
import logging
import re

import numpy as np

log = logging.getLogger(__name__)

_REPO = "FredrikKarlssonSpeech/wav2vec2-large-voxrex-swedish-onnx"
_REVISION = "f71aa92d5cebc58399b2fcd612847ac9f295f5d6"
_SHA256 = "57f8a97165a3864b2fbc6d222e20c9ac17e5251e39b5fb4f68c45ff1811345f1"
# Letter and separator IDs from this revision's vocab.json. ID 0 is CTC blank.
_IDS = {c: i for i, c in enumerate("|TEANRSILDOMKGUVFHÄÅPÖBJCYXWZÉQ", 4)}
_RATE = 16000
_STEP = 0.020  # 320 samples between predictions


def prepare_model():
    from huggingface_hub import hf_hub_download

    path = hf_hub_download(_REPO, "onnx/model_int8.onnx", revision=_REVISION)
    with open(path, "rb") as model:
        if hashlib.file_digest(model, "sha256").hexdigest() != _SHA256:
            raise ValueError("Swedish timing model failed its checksum")
    return path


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


def _matches(model, audio, words, window):
    start = max(0, round((words[window[0][0]].start - 0.4) * _RATE))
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
    labels = [_IDS[c] for c in text]
    path = _path(logits, labels)
    if path is None:
        return
    probs = np.exp(logits - logits.max(axis=1, keepdims=True))
    probs /= probs.sum(axis=1, keepdims=True)
    pos = 0
    for index, token in window:
        first, last = path[pos], path[pos + len(token) - 1]
        confidence = probs[first, labels[pos]]
        pos += len(token) + 1
        # Lead by one model step. The final letter's peak precedes its
        # release, so leave a short tail unless the next word comes first.
        onset = max(0.0, start / _RATE + int(first) * _STEP - _STEP)
        end = min(len(audio) / _RATE, start / _RATE + int(last) * _STEP + 0.10)
        # Whisper sometimes assigns a pause to the following word and
        # ends it just before speech. Allow one step of rounding at that
        # edge, measured in samples to avoid floating-point boundary errors.
        word = words[index]
        within_span = round((onset - word.end) * _RATE) <= round(_STEP * _RATE)
        nearby = abs(onset - word.start) <= 0.8 or (word.start <= onset <= word.start + 2 and within_span)
        if confidence >= 0.5 and nearby:
            if abs(end - word.end) > 0.8:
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
        if end - start < _STEP:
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
