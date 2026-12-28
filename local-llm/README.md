# Local LLM on a Radeon VII

Runs `llama.cpp` (Vulkan) and JupyterLab on **Ubuntu 26.04 LTS**.

- **GPU driver:** the kernel's `amdgpu` plus Mesa RADV, both included with Ubuntu. Do not install AMD's `amdgpu-pro` or ROCm.
- **Storage:** format the NVMe as ext4. The script never formats disks.

## Install

    ./setup.sh /path/on/nvme/llm

Download a model, then restart the server:

    cd /path/on/nvme/llm/models
    # Smarter: 12.1 GB, tight fit on a 16 GB card
    curl -fLO https://huggingface.co/ggml-org/gpt-oss-20b-GGUF/resolve/main/gpt-oss-20b-MXFP4.gguf
    # Lighter: 5.0 GB, leaves room for long documents
    curl -fLO https://huggingface.co/Qwen/Qwen3-8B-GGUF/resolve/main/Qwen3-8B-Q4_K_M.gguf
    systemctl --user restart llama

- Chat: http://127.0.0.1:8080
- Notebook: http://127.0.0.1:8888 (get the token with `<data-dir>/venv/bin/jupyter lab list`)

Both only accept connections from this PC.

## Tune

    systemctl --user stop llama
    ./bench.sh /path/on/nvme/llm/models/MODEL.gguf /path/on/nvme/llm
    systemctl --user start llama

Pick the fastest row, then set `--flash-attn on|off` and `--ubatch-size N` in
`~/.config/systemd/user/llama.service` and run `systemctl --user daemon-reload`.
Re-running `setup.sh` overwrites that file.

## Troubleshooting

- `vulkaninfo --summary` should list the Radeon VII with driver `radv`.
- Logs: `journalctl --user -u llama -e`
- To update `llama.cpp`, change `LLAMA_COMMIT` in `setup.sh` and re-run it.
