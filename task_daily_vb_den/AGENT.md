# STC VB Den Agent Rules

This workspace runs the STC incoming-document automation.

Core rules for future agents:

- Back up core task files before changing scrape, Excel export, download, reset, package, or setup logic.
- This project root is `C:\Users\VAIAGENT\OneDrive\Documents\AIAGENT-PROJECT`; do not write backups into `New project` or the D: Hermes task root by accident.
- This `task_daily_vb_den` folder under OneDrive is the canonical source-of-truth. The D: Hermes workspace copy is only a synchronized mirror for development/support tasks.
- Incoming-document backups must live in `backup/VAN_BAN_DEN`; outgoing-document backups, if any, use `backup/VAN_BAN_DI`.
- Before mirroring a backup into this project, run `backup_policy.py --timeout 10` or show the same popup behavior: timeout/Enter/close/default means YES local project backup; only `Khong/No` skips the project-local copy.
- STC canonical backup is still created by default under `D:\OPENCODE\HermesAI\hermes-agent\skills\stc\backup\VAN_BAN_DEN`.
- Unless the user chooses `Khong/No`, mirror the same backup into `backup/VAN_BAN_DEN` and append one short technical entry to both `BACKUP_LOG.md` files.
- Keep raw portal/Excel data lean: remove transport noise, preserve business meaning, and never infer `Sá»‘ Ä‘áº¿n` from STT.
- Use portal naming for mapped Vietnamese columns. Prefer `lÃ½ do káº¿t thÃºc vÄƒn báº£n`; keep `lÃ­ do káº¿t thÃºc vÄƒn báº£n` only as a legacy alias.
- `Daily_Tasks` may have summary rows above the real header. Always scan for the real header row before parsing.
- Preserve user Excel work whenever possible: added columns, rows, sheets, notes, highlights, widths, row heights, and user formatting.
- Write/update by detected header and known mapping only. Do not wipe user formatting just because the task runs again.
- Duplicate handling in this project does not use fixed-field skip rules.
- Partial duplicate review may still consider `trÃ­ch yáº¿u` under the current project-specific logic.
- `Sá»‘ ngÃ y xá»­ lÃ½` must prefer the actual portal `háº¡n xá»­ lÃ½` cell color and include color signal such as `Äá»`, `Äen`, or `Nháº¡t`.
- `XoÃ¡ dá»¯ liá»‡u` means delete only physical downloaded files/folders. It must not delete the Excel row.
- Keep Excel, run log, and `VBDEN_YY` as siblings under the selected `VBSTC_PORTAL` output root.
- Keep logs readable enough for a human or another AI agent to resume after interruption.
- Portable/setup must verify Python packages and Playwright Chromium. Use `dependency_doctor.py`
  or `setup.bat prepare` before production runs on a new PC.
- Each task uses its own `.venv`; Playwright browser binaries should stay local in `.ms-playwright`.
- `setup.bat run` is the canonical cross-machine entrypoint: it repairs local runtime first, then prefers resume from local checkpoint/state when available.
- `machine_runtime_manifest.json` is the local runtime stamp used to decide whether `.venv` can be reused on this machine or should be rebuilt.
- Optional AI tooling integration: `setup.bat headroom-setup`, `setup.bat headroom-check`, and `setup.bat headroom-proxy` install/use `headroom-ai` in the local project `.venv` without changing the core scraper runtime.
- Default AI context policy: read `.headroom/project_context.md`, `HANDOFF_LATEST.md`, `checkpoint_new_portal.json`, and `logs/task_progress_state.json` first. Do not read the full repo or full `logs/task_runtime.log` by default. Only expand to raw files/logs when the user explicitly asks to re-read from scratch or when the compact context is insufficient to answer safely.
- If portal credentials are missing, the bot waits up to 5 minutes. The user can enter credentials in the popup, edit config, or manually log in on the visible browser; the bot should continue automatically.
- The active config must be local to the task folder: `config.json` beside `daily_task_vb_den.py`. Do not silently read parent/global configs unless `STC_ALLOW_EXTERNAL_CONFIG=1` is explicitly set.
- Browser context state is saved under `.browser_state` per portal/browser to reuse cookies/localStorage on later runs.
- Browser contexts use `ignore_https_errors=True`; Chromium launch also ignores certificate errors for internal/self-signed portals.
- Resource blocking should stay enabled for nonessential assets: image, media, font, and stylesheet.
- Normal user launch should use one of two visible launchers only: `launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat` for the GUI control center, or `launchers\TASK DAILY VB DEN - CLASSIC RUN.08.06.26.bat` for the fastest direct batch run. The GUI launcher falls back to `setup.bat run` only if the GUI file is missing. All helper launchers live under `launchers\_internal\` and should stay non-user-facing. The control center is the main operator surface when the user wants multi-lane control, while the classic run file is the low-latency path for simple execution. Do not switch the primary launcher to visible/foreground mode because one focus steal can interrupt meetings or games.
- Launcher naming rule: when a visible launcher is materially updated, rename it using the current date, for example `CONTROL CENTER.dd.mm.yy.bat` or `CLASSIC RUN.dd.mm.yy.bat`.
- GUI rule: whenever a new operator-facing feature is added, evaluate whether it belongs in `launchers\_internal\STC_CONTROL_CENTER.ps1`. If the feature changes run behavior, output behavior, stop/resume behavior, OCR flow, backup, or any other user decision point, update the GUI in the same change unless there is a documented reason not to.
- User decision rule: important runtime branches should not be left as hidden defaults or chained popups when they can be collected safely in the control center. New features should expose a clear user decision mechanism in the GUI whenever the choice materially changes runtime behavior or output.
- The `.bat` launcher is only a visible status wrapper and may briefly focus a console window. Use it for setup/debug visibility, not for no-focus operation.
- Detached operator UI uses a passive `Tkinter/ttk` mini monitor plus non-activating choice popups; keep `Tahoma`, keep `10s` default continuation, and do not reintroduce focus-stealing status popups.
- Full portable packages should include local `config.json`, docs, setup wrappers, `.ms-playwright` when available, and dependency `wheelhouse` when prefetch succeeds; set `STC_PREFETCH_WHEELS=0` only for a smaller online-install package.
- `setup.bat package` must leave exactly one `.zip` in `portable_build`; remove old portable folders/zips before creating a new package.

## OCR / PDF scanning (separate phase)

The project includes a fully packaged OCR pipeline for extracting text from downloaded PDFs.
This phase is completely independent from the portal scrape/download/reconcile flow.

### New PC — one-time OCR system setup
```bat
:: Step 1: Install Tesseract, Vietnamese language data, Ghostscript (auto)
launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat

:: Step 2: Install Python OCR packages (done automatically by the OCR setup lane,
::         or manually if needed)
setup.bat prepare --profile ocr

:: Step 3: Scan PDFs
launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat
```

### Key OCR files
- `launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat` — GUI control center for multi-lane runs and OCR/backup actions
- `launchers\TASK DAILY VB DEN - CLASSIC RUN.08.06.26.bat` — compact classic console menu for normal run/watch/docs/OCR setup, with direct args still supported
- `setup.bat ocr-setup` — canonical OCR system setup command
- `setup_ocr_system.py` — Python backend for system installer (auto-detects, installs, patches PATH)
- `ocr_pdf_scan.py` — batch scanner with 4-tier waterfall and parallel workers
- `setup.bat ocr-scan --input <folder>` — canonical OCR scan command
- `ocr_system_config.json` — written by setup_ocr_system.py; stores tesseract_cmd path for portable use
- `docs/STC_VB_DEN_OCR_PDF_STACK.md` — full OCR stack reference

### OCR dependency profiles
- `pdf`      — born-digital PDFs (fast, no Tesseract needed)
- `ocr`      — scanned PDFs, standard (requires Tesseract + vie)
- `advanced` — hard Vietnamese scans (requires PaddleOCR + marker-pdf, heavy)

Primary docs:

- `RUN_ON_ANOTHER_PC.md`
- `SKILL.md`
- `docs/STC_VB_DEN_AI_AGENT.md`
- `docs/STC_VB_DEN_ARCHITECTURE_SUMMARY.md`
- `docs/STC_VB_DEN_PORTABLE_FULL.md`
- `docs/STC_VB_DEN_HEADROOM.md`
- `docs/STC_VB_DEN_OCR_PDF_STACK.md`
