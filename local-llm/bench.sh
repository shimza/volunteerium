#!/usr/bin/env bash
# Compare settings on this GPU. Usage: ./bench.sh model.gguf [data-dir]
set -euo pipefail
MODEL=${1:?usage: bench.sh model.gguf [data-dir]}
DATA=${2:-$HOME/llm}
DEV=$(cat "$DATA/device")
BENCH=$DATA/llama.cpp/build/bin/llama-bench
echo "Stop the server first so it is not using the GPU: systemctl --user stop llama"
# pp = reading the prompt, tg = writing the answer (tokens/second, higher is better)
for perf in "" nogttspill; do
  echo "== RADV_PERFTEST='${perf}'"
  RADV_PERFTEST=$perf "$BENCH" -m "$MODEL" -dev "$DEV" -ngl 99 -fa 0,1 -ub 512,1024 \
    -p "${PP:-2048}" -n "${TG:-128}" -r "${REPS:-3}"
done
