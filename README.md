# pdf-transaction-extraction

Offline desktop tool built for DSG Home Finance to extract transactions from UK bank statements (digital PDFs, scanned PDFs, and phone photos), flag anything at or above a configurable threshold (default `£500.00`), reconcile running balances, and generate a client-ready Word document with blank explanation fields.

No data leaves the machine. Parsing runs through a local `llama.cpp` server using Vulkan.

## Why it's structured this way

The LLM only handles messy layout parsing and field normalisation. Everything that needs to be exact stays in plain Python:

- **Extraction (`src/extractor.py`)** — Pages with at least 50 characters of extractable text go through `pdfplumber` (`layout=True`). Scanned PDF pages and standalone images (`.png`, `.jpg`, `.jpeg`, `.webp`) are EXIF-transposed, capped at `1280px` on the longest edge, encoded as lossless PNG, and sent to the vision projector.
- **Structured inference (`src/llm_client.py`)** — Calls `llama-server`'s OpenAI-compatible `/v1/chat/completions` endpoint with `temperature: 0.0` and strict `json_schema` decoding.
- **Audit (`src/auditor.py`)** — Filters transactions with `amount >= threshold` and checks running balances per statement file. Auto-detects oldest-first vs newest-first banks and skips intermediate rows where banks only print one balance per day.
- **Export (`src/exporter.py`)** — Builds a branded Landscape A4 `.docx` via `python-docx` with fixed OOXML table widths, repeated headers across page breaks, `cantSplit` rows, `Page X of Y` footers, and a client confirmation block. Internal balance warnings stay in the UI/CLI rather than leaking into client paperwork.

## Project layout

```text
├── assets/
│   └── dsg_logo.png          # Tracked; embedded in the UI header and .docx masthead
├── bin/                      # Gitignored — binaries and GGUF weights live locally
│   ├── windows/              # llama-server.exe + sibling DLLs from the Vulkan release zip
│   ├── linux/                # Optional local llama-server binary (otherwise resolved from PATH)
│   └── model/
│       ├── Qwen3.5-9B-UD-Q4_K_XL.gguf
│       └── mmproj-BF16.gguf
├── logs/                     # Gitignored — llama_server.log
├── src/
│   ├── app.py                # pywebview desktop wrapper and AppAPI bridge
│   ├── auditor.py            # Threshold filtering and running-balance reconciliation
│   ├── cli.py                # Headless CLI for batch runs and smoke tests
│   ├── exporter.py           # Branded .docx generator (BrandConfig at top of file)
│   ├── extractor.py          # Digital text vs image rendering/resizing
│   ├── llm_client.py         # Local HTTP client and strict JSON schema payload
│   ├── models.py             # Shared data models
│   ├── pipeline.py           # Two-phase orchestration, cancellation, progress events
│   ├── server.py             # llama-server subprocess manager (auto-start / attach)
│   └── ui/
│       └── index.html        # Single-page frontend loaded by pywebview
├── pyproject.toml
└── uv.lock
```

## Setup

### 1. Python dependencies

Requires [`uv`](https://docs.astral.sh/uv/).

```bash
git clone [https://github.com/tgollick/pdf-transaction-extraction.git](https://github.com/tgollick/pdf-transaction-extraction.git)
cd pdf-transaction-extraction
uv sync
```

On **Windows 10**, install the Microsoft Edge WebView2 Evergreen Runtime if it isn't already present (Windows 11 includes it).

On **Fedora / Linux**, `pywebview` needs system GTK and WebKit2GTK bindings exposed to the venv:

```bash
sudo dnf install python3-gobject gtk3 webkit2gtk4.1
sed -i 's/^include-system-site-packages = false/include-system-site-packages = true/' .venv/pyvenv.cfg
```

*(If WebKit2GTK renders a blank window or flickers on Wayland, prefix the launch command with `WEBKIT_DISABLE_DMABUF_RENDERER=1`.)*

### 2. Local `llama.cpp` and model files

`bin/` is excluded from Git because the weights and runtime binaries exceed GitHub's limits.

1. Download a **Vulkan** release zip from [`ggml-org/llama.cpp`](https://github.com/ggml-org/llama.cpp/releases) (tested on Windows archive `llama-b13648-bin-win-vulkan-x64.zip`). Extract the **entire** contents into `bin/windows/` — `llama-server.exe` expects its sibling `ggml`/`llama`/`mtmd` DLLs in the same directory. On Linux, drop `llama-server` into `bin/linux/` or ensure it's on `PATH`.
2. Download the model and BF16 vision projector into `bin/model/`:
   - `Qwen3.5-9B-UD-Q4_K_XL.gguf` (~5.6 GiB) — default target for 12 GB GPUs (e.g. Intel Arc B580).
   - `mmproj-BF16.gguf` (~879 MiB) — required for scanned PDFs and photos.

If running on an **8 GB card** (e.g. Intel Arc A580), swap in `Qwen3.5-9B-Q4_K_M.gguf` (`server.py` picks up the first non-`mmproj` `.gguf` if `UD-Q4_K_XL` isn't present) and consider launching with `--context-size 4096` to avoid spilling into system RAM.

On Windows, run natively rather than under WSL2, and keep Intel Arc graphics drivers up to date.

## Usage

### Desktop UI

```bash
uv run python -m src.app
```

Flags:

- `--port 8081` — Local `llama-server` port.
- `--context-size 8192` — KV cache context size.
- `--no-mmproj-offload` — Runs the vision projector on CPU instead of the GPU (fallback if a Vulkan driver misbehaves on multimodal prompts).
- `--debug` — Opens WebView DevTools.

If `http://127.0.0.1:<port>/health` is already responding when the app opens, it attaches to that server and leaves it running on exit. Otherwise it spawns `llama-server` in the background (with `CREATE_NO_WINDOW` on Windows) and stops it when the window closes.

Generated documents save to `~/Documents/DSG Explanations/` with collision-safe timestamped filenames.

#### Optional Windows desktop launcher

Save as `Start DSG Statement Tool.bat` in the repo root and create a desktop shortcut pointing to it (with **Start in** set to the repo directory):

```bat
@echo off
cd /d "%~dp0"
start "" ".venv\Scripts\pythonw.exe" -m src.app
```

If it exits silently during troubleshooting, run `.venv\Scripts\python.exe -m src.app` from a terminal instead and check `logs\llama_server.log`.

### CLI

Useful for quick verification or running without the GUI (expects `llama-server` already running):

```bash
uv run python -m src.cli \
  path/to/statement.pdf \
  --client "Mr D. Clarke" \
  --threshold 500.00 \
  --out output/smoke_test.docx
```

Other flags: `--url` (default `http://127.0.0.1:8081`), `--dpi` (default `180`), `--flagged-only`.

## Branding

All Word document styling, logo path, contact details, and compliance footer wording live in the `BrandConfig` dataclass at the top of `src/exporter.py`. If you switch `assets/dsg_logo.png` to a dark-on-light mark, set `dark_masthead = False`.

## Notes and known limitations

- **Use `mmproj-BF16.gguf`, not `mmproj-F16.gguf`.** On Vulkan, FP16 vision projection overflowed into NaNs during testing, causing the model to emit an immediate EOS token on scanned images (empty string / `{"transactions": []}` under schema decoding). BF16 avoids the overflow.
- **Vision prompt order and thinking mode.** `src/llm_client.py` places `image_url` before `text` for Qwen3.5 and passes `"chat_template_kwargs": {"enable_thinking": False}` alongside `--reasoning off` on the server CLI.
- **Subprocess logging.** `src/server.py` writes `llama-server` output to `logs/llama_server.log` rather than `subprocess.PIPE` to avoid deadlocks when the pipe buffer fills on long runs.
- **Multi-account PDFs.** `src/auditor.py` groups transactions by `source_file`. If a single PDF concatenates two separate accounts, expect a balance-mismatch warning at the transition between them.
- **Hardware throughput.** On integrated graphics (tested on Intel Core Ultra Meteor Lake iGPU via Mesa Vulkan), expect slow runs (~2–3 minutes per page). Discrete Intel Arc GPUs have much higher memory bandwidth and run substantially faster; verify `llama-server --list-devices` picks the discrete card if the host also has an iGPU, and check `logs/llama_server.log` for full layer offloading.
- **Drag-and-drop paths.** Full disk paths on drop rely on `pywebview`'s `pywebviewFullPath` (supported on Windows WebView2). On Linux/WebKitGTK builds where that isn't exposed, use **Browse Files…**.
- **Repository hygiene.** `.gitignore` blocks `bin/`, `.venv/`, `logs/`, `output/`, `*.docx`, `*.pdf`, and image extensions (with `!assets/dsg_logo.png`). Double-check before committing anything that contains client statements.
