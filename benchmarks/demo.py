"""Rebuild or check the public listening example from the two exported SRTs."""
import io
import json
from pathlib import Path
import sys
import wave

import numpy as np
import soundfile as sf

ROOT = Path(__file__).resolve().parents[1]
EXAMPLES = ROOT / "examples"
DURATION = 3.84


def seconds(timestamp):
    hours, minutes, rest = timestamp.replace(",", ".").split(":")
    return int(hours) * 3600 + int(minutes) * 60 + float(rest)


def read_track(name):
    for block in (EXAMPLES / (name + ".srt")).read_text(encoding="utf-8-sig").strip().split("\n\n"):
        _, times, *text = block.splitlines()
        start, end = map(seconds, times.split(" --> "))
        if not (0 <= start < end <= DURATION):
            raise ValueError(f"{name} captions no longer fit the example excerpt")
        yield start, end, " ".join(text)


def save(name, content):
    path = ROOT / "docs" / name
    if "--check" in sys.argv:
        if path.read_bytes() != content:
            raise SystemExit(f"{name} differs from the example. Run python benchmarks/demo.py")
    else:
        path.write_bytes(content)


def main():
    samples, sr = sf.read(EXAMPLES / "swedish.flac", dtype="int16")
    if sr != 16000 or samples.ndim != 1:
        raise ValueError("Expected the original mono 16 kHz example")
    samples = samples[:round(sr * DURATION)]
    with io.BytesIO() as data:
        with wave.open(data, "wb") as file:
            file.setparams((1, 2, sr, 0, "NONE", "NONE"))
            file.writeframes(samples.astype("<i2").tobytes())
        save("swedish.wav", data.getvalue())
    peaks = np.max(np.abs(samples.astype(np.int32).reshape(-1, 160)), axis=1)
    result: dict[str, object] = {key: list(read_track(key)) for key in ["reels", "podcast"]}
    result["peaks"] = (peaks * 100 // peaks.max()).tolist()
    result["duration"] = DURATION
    save("sample.json", (json.dumps(result, ensure_ascii=False) + "\n").encode())


if __name__ == "__main__":
    main()
