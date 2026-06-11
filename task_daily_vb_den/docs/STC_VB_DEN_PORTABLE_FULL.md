# STC VB Den Portable Full

## Goal

This portable bundle is the standard full version of `task_daily_vb_den`.

It is meant to support:

- local run
- detached production run
- sync to `AIAGENT-PROJECT`
- backup before core changes
- portable packaging with source, docs, logs, processed data, backups, and machine-local environment bootstrap

## Standard Commands

Run from the project root:

```bat
setup.bat prepare
setup.bat repair
setup.bat run
setup.bat sync
setup.bat backup
setup.bat package
setup.bat config
setup.bat docs
setup.bat reset
setup.bat reset-all
```

User-facing launchers live under `launchers\`.
Default Windows entrypoints: `launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat` and `launchers\TASK DAILY VB DEN - CLASSIC RUN.08.06.26.bat`

`TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat` opens the GUI control center first:

- `launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat` is the GUI launcher
- `launchers\TASK DAILY VB DEN - CLASSIC RUN.08.06.26.bat` is the fastest direct batch launcher
- `launchers\_internal\stc_control_center.py` is the main operator surface
- `setup.bat run` is fallback only when GUI launch is unavailable

The control center is intended to collect the main run choices in one window:

- output folder
- resume / create-new / rewrite mode
- date scope
- post-export download decision
- OCR setup / OCR scan
- soft stop

The current control center is a Python Tkinter GUI that reads runtime locks and live progress directly, instead of a PowerShell WinForms wrapper.
This reduces chained popups and minimizes focus stealing while the runtime is active.

Control-center rule:

- when a new operator-facing feature is added, check whether it should appear in `launchers\_internal\stc_control_center.py`
- if the feature materially changes runtime behavior, output behavior, stop/resume behavior, OCR flow, or any other user decision point, update the GUI in the same change unless there is a documented reason not to
- prefer explicit user decisions in the GUI over chained popups when the choice can be collected safely before runtime starts

## Default Behavior

- `setup.bat` is local-first: it reuses a usable Python already installed on the PC when possible, and only installs the project environment that is still missing
- `setup.bat run` prepares a machine-local `.venv` inside the project, installs dependencies, installs Chromium for Playwright, then starts `daily_task_vb_den.py --detached`
- `setup.bat run` also defaults to resume mode when the project folder already contains a valid local checkpoint/state
- `setup.bat prepare` now includes one automatic self-heal cycle: if the first environment build/check fails, setup moves the broken local `.venv` aside, rebuilds it, reinstalls packages, and retries once
- `setup.bat repair` forces that local self-heal path immediately when you want to repair a machine-specific runtime before running
- `setup.bat sync` mirrors the running workspace into the portable root at `STC_AIAGENT_PROJECT_ROOT`
- `setup.bat package` creates one full portable zip under `portable_build`
- `config.json` beside `daily_task_vb_den.py` is always the active config
- secret overlay is supported through `config.private.json`; when present, it is merged on top of `config.json`
- portable packages are cross-machine by default: they do not embed the source machine's `.venv` or Playwright browser cache unless explicitly enabled by env var

## Full Bundle Contents

The package includes:

- source files
- `docs`
- `backup`
- `logs`
- `processed`
- `stable_point`
- `wheelhouse` metadata or cached wheels
- `portable_manifest.json`
- `run_portable.bat`
- `run_portable.sh`

By default the package does not include:

- `.venv`
- `.ms-playwright`

This avoids carrying machine-specific binaries and broken interpreter paths from one PC to another.
Each target PC creates and keeps its own `.venv` inside the project root when `setup.bat prepare` or `setup.bat run` is executed.
The project also keeps `machine_runtime_manifest.json` so setup can quickly tell whether the existing `.venv` belongs to the current machine/runtime or should be rebuilt locally.

## Shared Project State

The following files and folders are intended to stay in the same project folder and move together with the bundle:

- `checkpoint_new_portal.json`
- `processed/`
- `logs/task_runtime.log`
- `logs/task_progress_state.json`
- generated Excel files under `processed\VBSTC_PORTAL\...`
- `global_output_path.txt`
- `adaptive_timing.json`
- `behavior_telemetry.json`

That means resume state, downloaded output structure, and Excel workbooks remain shared by the project folder itself.
Only the machine runtime is rebuilt per PC:

- `.venv`
- `.ms-playwright`

## Public Repo Safety

Keep these files private and do not publish them:

- `config.private.json`
- `.browser_state/`

Recommended public layout:

- `config.json`: safe public structure, URLs, non-secret defaults
- `config.private.json`: usernames, passwords, API keys, private overrides

Before making the repo public, remove `config.private.json` from the published copy and make sure `.browser_state/` is not included.

## Sync Model

`setup.bat sync` is the standard update path.

It does:

1. backup the target portable root
2. mirror source and runtime assets needed for source portability
3. keep the portable project aligned with the working project

Sync intentionally excludes `.venv` and `.ms-playwright` so the portable root stays safe to copy to another machine.

This is the preferred flow before packaging or handing the project to another machine.

## Portable Run

Windows:

```bat
run_portable.bat
```

macOS/Linux:

```bash
bash run_portable.sh
```

Portable launchers always delegate to `setup.bat run` or `setup.sh run`.
That is intentional: every launch first validates or repairs the local machine runtime before `daily_task_vb_den.py` starts.
It is also the expected path on a new PC.

## Cross-Machine Rule

Use this flow when moving the project to another computer:

1. On the source machine, run `setup.bat package`.
2. Copy the resulting zip or extracted folder to the target machine.
3. On the target machine, run `setup.bat run`.

Result:

- every machine keeps its own `.venv` inside the same project folder
- source code, config, processed data, logs, and backups move with the bundle
- Python interpreter paths and Playwright binaries are rebuilt correctly for the target machine
- if local checkpoint/state is present in that same folder, detached run prefers resume automatically
- if `.venv` and `machine_runtime_manifest.json` already match the current machine, setup reuses them instead of reinstalling from scratch

For a user-facing step-by-step handoff guide, see `RUN_ON_ANOTHER_PC.md` in the project root.

## Optional Overrides

The defaults are tuned for cross-machine safety.
Use these only when you explicitly want a heavier bundle from the source machine:

- `STC_INCLUDE_PORTABLE_VENV=1`: include `.venv` in `setup.bat package`
- `STC_INCLUDE_PORTABLE_BROWSER_CACHE=1`: include `.ms-playwright` in `setup.bat package`

Recommended default for handoff remains leaving both unset.

## OCR / PDF Scanning — New PC Setup

The bundle includes a fully packaged OCR pipeline. To activate it on a new PC:

### One-time system setup (run once per machine)

```bat
launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat
```

This single script automatically:
1. Detects or installs **Tesseract OCR** (via winget or direct installer)
2. Downloads **Vietnamese language data** (`vie.traineddata`)
3. Detects or installs **Ghostscript** (needed by `ocrmypdf` tier)
4. Patches **PATH** and **TESSDATA_PREFIX** persistently in the user registry
5. Writes `ocr_system_config.json` so the scanner finds Tesseract on any shell
6. Installs Python OCR packages into `.venv` (`profile=ocr`)
7. Runs a **final readiness check** and reports what is and isn't ready

Run as Administrator for cleanest install. User-mode install is attempted automatically if not elevated.

### Day-to-day OCR scanning

```bat
:: Scan a folder of PDFs (auto waterfall: native → pdf → ocr)
launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat

:: Scan + build keyword groups
launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat

:: Resume an interrupted scan
launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat

:: Hard Vietnamese scans (heavy, needs PaddleOCR — see OCR stack docs)
set OCR_PROFILE=advanced
launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat
```

### OCR output structure

```
ocr_output/
  text/       <stem>.txt    — extracted plain text
  md/         <stem>.md     — structured markdown (when available)
  meta/       <stem>.json   — per-file metadata (tier, pages, char count)
  report.csv                — summary of all files
  groups.json               — keyword grouping (with --group)
  checkpoint.json           — resume state
```

### Key OCR files in bundle
| File | Purpose |
|------|---------|
| `launchers/TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat` | GUI control center, including OCR setup and scan |
| `launchers/TASK DAILY VB DEN - CLASSIC RUN.08.06.26.bat` | Fast direct batch run launcher |
| `setup.bat ocr-setup` | Canonical OCR system setup command |
| `setup_ocr_system.py` | Python backend: auto-install Tesseract, Ghostscript, vie lang |
| `ocr_pdf_scan.py` | Batch OCR pipeline with 4-tier waterfall + parallel workers |
| `setup.bat ocr-scan --input <folder>` | Canonical OCR scan command |
| `ocr_system_config.json` | Written by setup; stores tesseract_cmd for portable use |
| `docs/STC_VB_DEN_OCR_PDF_STACK.md` | Full stack reference + tier breakdown |

### PaddleOCR (optional, for advanced tier)

PaddleOCR requires a separate `paddlepaddle` runtime (CPU or GPU):

```bat
:: Install paddlepaddle CPU version (check paddle.org for latest URL)
.venv\Scripts\pip install paddlepaddle -i https://pypi.tuna.tsinghua.edu.cn/simple

:: Then install the advanced profile
setup.bat prepare --profile advanced --recreate-venv
```

See `docs/STC_VB_DEN_OCR_PDF_STACK.md` for full details.

---

## Notes

- Visible browser mode may disable background middle-click tab opening to avoid focus stealing.
- Headless mode is the safer path for multi-tab worker logic.
- Logs and backups stay inside the bundle so the portable copy can resume investigation later.
- `ocr_system_config.json` is generated at runtime — it is NOT in version control but IS included in portable bundles if present at package time.
