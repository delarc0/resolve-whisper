#!/bin/bash
# Convert KBLab/kb-whisper-large (HF/PyTorch) to MLX for Apple Silicon.
# Runs standalone in a scratch venv so nothing touches the tool's own .venv.
set -euo pipefail

APP_DIR="$(cd "$(dirname "$0")" && pwd)"
WORK="${TMPDIR:-/tmp}/resolve-whisper-kbconv"
OUT="$HOME/.cache/lab37-whisper/kb-whisper-large-mlx"
LOG="$WORK/convert.log"

mkdir -p "$WORK"
exec > >(tee -a "$LOG") 2>&1

echo "=== KB-Whisper -> MLX conversion started $(date) ==="

if [ -f "$OUT/config.json" ] && { [ -f "$OUT/weights.safetensors" ] || [ -f "$OUT/weights.npz" ]; }; then
    echo "Already converted at $OUT"
    exit 0
fi

# 1. Use a separate environment for the conversion dependencies.
if [ ! -d "$WORK/venv" ]; then
    echo "--- creating venv ---"
    python3 -m venv "$WORK/venv"
fi
PY="$WORK/venv/bin/python"
"$PY" -m pip install --quiet --upgrade pip
echo "--- installing deps (mlx, torch, transformers) ---"
"$PY" -m pip install --quiet --upgrade --upgrade-strategy eager \
    -c "$APP_DIR/requirements-mac.txt" mlx numpy tqdm huggingface-hub transformers torch \
    tiktoken scipy more-itertools numba

# 2. mlx-examples carries the whisper converter (not shipped in the pip pkg).
revision=796f5b53cab69a3d48a44233ce21aae889e94a08
converter="$WORK/mlx-examples-$revision"
if [ ! -f "$converter/whisper/convert.py" ]; then
    git init -q "$converter"
    git -C "$converter" fetch --quiet --depth 1 https://github.com/ml-explore/mlx-examples "$revision"
    git -C "$converter" checkout --quiet --detach "$revision"
fi

# 3. Convert. float16 matches the stock mlx-community large-v3 build.
echo "--- converting (this is the long part) ---"
mkdir -p "$(dirname "$OUT")"
cd "$converter/whisper"
"$PY" convert.py \
    --torch-name-or-path KBLab/kb-whisper-large \
    --mlx-path "$OUT" \
    --dtype float16

# mlx-examples' converter writes model.safetensors, but mlx_whisper's
# runtime loader looks for weights.safetensors. Without this rename the
# model converts "successfully" and then never loads.
if [ -f "$OUT/model.safetensors" ] && [ ! -f "$OUT/weights.safetensors" ]; then
    mv "$OUT/model.safetensors" "$OUT/weights.safetensors"
fi

echo "=== conversion finished $(date) ==="
ls -la "$OUT"
