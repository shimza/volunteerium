#!/usr/bin/env bash
# Local LLM + notebook setup for a Radeon VII on Ubuntu 26.04 LTS.
# Usage: ./setup.sh [data-dir]      (default: ~/llm; point it at your NVMe)
# Safe to re-run. Never formats or partitions disks.
set -euo pipefail

LLAMA_COMMIT=92f5e5c9b83623cd51aa3b82ab283db2950c01a2
DATA=$(realpath -m "${1:-$HOME/llm}")
HERE=$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)
SRC=$DATA/llama.cpp
UNITS=$HOME/.config/systemd/user

[ "$(id -u)" -ne 0 ] || [ -n "${ALLOW_ROOT:-}" ] || { echo "Run as your normal user, not root."; exit 1; }
case $DATA in *[[:space:]%]*) echo "Data path must not contain spaces or %."; exit 1;; esac
mkdir -p "$DATA/models" "$DATA/notebooks"

echo "== Packages"
sudo apt-get update
sudo apt-get install -y build-essential cmake ninja-build git curl pciutils python3-venv \
  libssl-dev libvulkan-dev glslc spirv-headers mesa-vulkan-drivers vulkan-tools

if ! lspci -nn | grep -qi '1002:66af'; then
  echo "WARNING: no Radeon VII (1002:66af) found. Continuing anyway."
fi

echo "== llama.cpp (Vulkan, tuned for this CPU)"
if [ ! -d "$SRC/.git" ]; then
  git init -q "$SRC"
  git -C "$SRC" remote add origin https://github.com/ggml-org/llama.cpp
fi
git -C "$SRC" fetch -q --depth 1 origin "$LLAMA_COMMIT"
git -C "$SRC" checkout -q --detach FETCH_HEAD
cmake -S "$SRC" -B "$SRC/build" -G Ninja -DCMAKE_BUILD_TYPE=Release \
  -DGGML_VULKAN=ON -DGGML_NATIVE=ON
cmake --build "$SRC/build" --target llama-server llama-bench llama-cli

echo "== Notebook"
[ -x "$DATA/venv/bin/python" ] || python3 -m venv "$DATA/venv"
"$DATA/venv/bin/pip" install -q --upgrade jupyterlab openai pandas matplotlib
[ -e "$DATA/notebooks/start.ipynb" ] || cp "$HERE/start.ipynb" "$DATA/notebooks/"

echo "== GPU"
DEVICES=$("$SRC/build/bin/llama-server" --list-devices 2>&1)
echo "$DEVICES"
# Choose the Radeon VII by name, so an integrated GPU is not picked instead.
DEV=$(grep -iE 'radeon vii|vega ?20' <<<"$DEVICES" | grep -oE 'Vulkan[0-9]+' | head -1 || true)
[ -n "$DEV" ] || { echo "Radeon VII not visible to Vulkan; using Vulkan0."; DEV=Vulkan0; }
echo "$DEV" > "$DATA/device"

echo "== Services (this computer only: 127.0.0.1)"
mkdir -p "$UNITS"
cat > "$UNITS/llama.service" <<EOF
[Unit]
Description=llama.cpp server (Vulkan)

[Service]
Environment=RADV_PERFTEST=nogttspill
ExecStart=$SRC/build/bin/llama-server --host 127.0.0.1 --port 8080 --models-dir $DATA/models --models-max 1 --device $DEV --parallel 1
Restart=on-failure

[Install]
WantedBy=default.target
EOF
cat > "$UNITS/notebook.service" <<EOF
[Unit]
Description=JupyterLab

[Service]
WorkingDirectory=$DATA/notebooks
ExecStart=$DATA/venv/bin/jupyter lab --no-browser --ip 127.0.0.1 --port 8888
Restart=on-failure

[Install]
WantedBy=default.target
EOF

if [ -n "${SKIP_SERVICES:-}" ]; then echo "Services written, not started."; exit 0; fi
systemctl --user daemon-reload
systemctl --user enable llama.service notebook.service
systemctl --user restart llama.service notebook.service

cat <<EOF

Done.
  1. Put a .gguf model in  $DATA/models  then: systemctl --user restart llama
  2. Chat:      http://127.0.0.1:8080
  3. Notebook:  $DATA/venv/bin/jupyter lab list   (prints the link with its token)
  4. Tune:      $HERE/bench.sh $DATA/models/<model>.gguf $DATA
EOF
