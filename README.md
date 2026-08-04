# ⚡ llama.cpp + llama-swap Installer / Updater / Auto-Tuner

A PowerShell script that installs, updates, configures, and auto-tunes [llama.cpp](https://github.com/ggml-org/llama.cpp) and [llama-swap](https://github.com/mostlygeek/llama-swap) on Windows — fully unattended, with a single command.

---

## ✨ What it does

There are no flags or prompts. Every run does the same thing, end to end:

1. 📦 Installs or updates the latest **llama.cpp** and **llama-swap** Windows binaries from GitHub Releases (auto-picks the best build — CUDA if an NVIDIA GPU is detected, otherwise Vulkan/AVX2/AVX)
2. 🧠 Asks [whichllm and/or llmfit](#-model-recommendation) for a hardware-appropriate model recommendation
3. ⬇️ Downloads the recommended model if no models are present yet
4. 🔍 Scans the model directory and generates `config.yaml` (for llama-swap) and `opencode.json` (for [opencode](https://opencode.ai))
5. 🎛️ Auto-tunes each model's runtime flags — flash-attn, batch/ubatch size, threads, mmap — with a real `llama-bench` sweep, and writes the winning flags into `config.yaml`
6. 🕐 Registers a Windows Task Scheduler task so this all happens again daily and at login
7. 🚀 Writes a `start-llama-swap.bat` launcher

Re-run any time to pick up new models or binary updates. Already-tuned models are skipped (cached by llama.cpp version + model file size) so re-runs are fast.

---

## 🧠 Model recommendation

Model selection is delegated to two external tools, never scored locally in this script:

- **whichllm** — queried in both an ambitious (best-fit) and conservative (full-GPU-offload) mode
- **llmfit** — used as a cross-check when installed

The pick is logged to `llama-swap\recommendation.log` for every run.

---

## 🖥️ Requirements

- Windows 10 / 11
- PowerShell 5.1 or later (included with Windows)
- Internet connection (for downloading binaries and models)

> For CUDA builds of llama.cpp: an NVIDIA GPU with up-to-date drivers is required. The necessary CUDA runtime DLLs are downloaded automatically alongside the build — no separate CUDA Toolkit installation needed. The installer detects your GPU via `nvidia-smi` and picks the highest CUDA build supported by your driver.

---

## 🚀 Quick Install

Run this in a PowerShell window:

```powershell
irm https://raw.githubusercontent.com/janvitos/llama-cpp-swap-installer-updater-ps/main/get.ps1 | iex
```

You will be prompted for an install directory (default: `%USERPROFILE%\llama-installer`). The installer downloads to that folder and launches immediately.

---

## 🔧 Manual Install

1. Download `install.ps1` and `install.bat` from this repo.
2. Place both files in the same folder.
3. Double-click `install.bat` — or run in PowerShell:
   ```powershell
   .\install.ps1
   ```

---

## 🔄 Updating / Re-running

Re-run `install.bat` (or `install.ps1`) at any time — it always runs the same full pipeline (step 1-7 above). Binary updates, new models, and auto-tuning are all picked up automatically; nothing is skipped based on flags.

---

## 🕐 Automatic Updates

Every run registers a **Windows Task Scheduler** task that re-runs this same pipeline silently in the background — once daily (at 03:00) and at every login. No administrator rights are required.

To remove the task later, open **Task Scheduler** and delete the task named `llama-cpp-swap-updater`, or run:

```powershell
Unregister-ScheduledTask -TaskName 'llama-cpp-swap-updater' -Confirm:$false
```

---

## 💾 Saved Settings

All choices (model directory, listen host/port, model parameters) are saved to `settings.json` in the install directory and reused on every subsequent run.

---

## 📁 Directory Layout

After install, your chosen directory will look like this:

```
<install dir>\
    install.ps1
    install.bat
    settings.json               <- saved settings (auto-generated)
    start-llama-swap.bat        <- double-click to start llama-swap
    llama.cpp\
        llama-server.exe
        llama-bench.exe
        (+ other llama.cpp binaries and DLLs)
        .version
    llama-swap\
        llama-swap.exe
        config.yaml
        recommendation.log      <- whichllm/llmfit pick log
        .version
```

---

## 🤖 llama-swap config.yaml

For each `.gguf` file found in the model directory, `config.yaml` gets a `llama-server` command entry with:

- Context window size and GPU offloading, sized from the model's GGUF metadata and available VRAM
- Runtime flags (`--flash-attn`, `--batch-size`, `--ubatch-size`, `--threads`, mmap) picked by the `llama-bench` auto-tune sweep
- Sampling parameters (temperature, top_p, top_k, min_p, repeat penalty, presence penalty) from `settings.json`

---

## 🔗 opencode.json

If you use [opencode](https://opencode.ai), the script writes an `opencode.json` to `%USERPROFILE%\.config\opencode\opencode.json` that registers llama-swap as an OpenAI-compatible provider, with each model's context and output limits pre-filled.

---

## 📄 License

[MIT](LICENSE)
