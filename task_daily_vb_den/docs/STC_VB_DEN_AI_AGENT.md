---
title: STC VB Den AI Agent Overview
tags:
  - stc
  - vbden
  - hermesai
  - obsidian
  - ai-agent
created: 2026-04-26
updated: 2026-04-27
---

# STC VB Den AI Agent Overview

This note is the operational map for the STC "VÄƒn báº£n Ä‘áº¿n" agent.
It is written so a future operator can open the folder in Obsidian and resume work quickly.

## Goal

The agent logs in to the STC portal, scrapes incoming documents, exports Excel, downloads real files, and records run-time evidence.

Primary constraints:

- Keep scraping logic stable.
- Keep download logic traceable.
- Keep output naming deterministic.
- Preserve user edits inside the Excel file when possible.
- Support resume, reset, quarantine, and detached execution.

## Quick Start

1. Place `setup.bat` and `config.template.json` in the task folder.
2. Launch `launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat`.
3. This opens the Python control center, which is the main operator GUI.
4. If config is missing, use `setup.bat config` after the first prepare step. Keep public structure in `config.json`, and keep username/password/API keys in `config.private.json`.
5. In the control center, choose the output folder, run mode, date scope, and post-export download behavior in one place.
6. The runtime reuses a suitable local Python if the PC already has one, creates `.venv` if needed, installs only the missing project dependencies, and starts the task through `setup.bat run`.
7. The first run needs internet access to install packages and the Playwright browser.
8. If the local machine runtime becomes broken, use `setup.bat repair` to rebuild the machine-local `.venv` and reinstall the runtime stack automatically.
9. Use `setup.bat reset` to clear generated artifacts.
10. Use `setup.bat reset-all` only when you really want to wipe all generated Excel output too.
11. Use `setup.bat package` to build a portable bundle for another machine.
12. Use `setup.bat docs` to reopen this note or the portable setup guide.

## Operator Surface

The GUI control center is the preferred operator surface.

- Primary GUI entrypoint: `launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat`
- Fast batch entrypoint: `launchers\TASK DAILY VB DEN - CLASSIC RUN.08.06.26.bat`
- Main GUI implementation: `launchers\_internal\stc_control_center.py`
- Fallback only: `setup.bat run`

Only `launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat` and `launchers\TASK DAILY VB DEN - CLASSIC RUN.08.06.26.bat` should be visible to normal users. Helper launchers stay inside `launchers\_internal\` to avoid duplicate entrypoints.

The goal is to let the user choose the full flow once, then let the runtime continue with fewer focus-stealing popups.
The GUI is responsible for collecting:

- output folder
- resume / create-new / rewrite mode
- date scope
- continue download / save Excel only / stop after Excel
- OCR setup / OCR scan
- soft stop request

Rule for future changes:

- when a new operator-facing feature is added, decide whether it belongs in `launchers\_internal\stc_control_center.py`
- if it changes runtime behavior or output in a meaningful way, expose a clear user decision in the GUI unless there is a documented reason to keep it internal
- avoid reintroducing multi-step popup chains when the same decision can be collected in the control center before the run starts

## Portable Configuration

Config is resolved in this order:

1. `HERMES_AI_CONFIG_PATH`
2. `STC_CONFIG_PATH`
3. `config.json` next to the task files
4. `config.local.json`
5. parent-folder fallbacks
6. the legacy D-drive path for compatibility

Recommended workflow:

- Keep one local `config.json` per machine.
- Use env vars only when you need a temporary override.
- Do not hardcode machine-specific paths in the code.

## Cloud Mode

Cloud mode is for a folder that is already synced by OneDrive, SharePoint, or another cloud client.

Recommended settings:

- Set `download_manager.output_root` or `download_manager.storage_root` to the synced root folder.
- Keep the Excel file and the run log directly under that root.
- Keep the yearly `VBDEN_YY` folder under that same root.
- Turn on `cloud_sync.enabled` only when the output folder is cloud-synced.
- Use a small post-write delay for Excel and download manifests if the cloud client is slow.
- Increase `verify_timeout_sec` only if your machine often holds files open for a while.

The task now expands `~` and environment variables in config paths, so values such as `%USERPROFILE%\\OneDrive\\...` are valid.

Cloud sync config fields:

- `output_root`
- `post_excel_save_delay_sec`
- `post_download_move_delay_sec`
- `post_manifest_write_delay_sec`
- `verify_timeout_sec`
- `poll_interval_sec`
- `stable_checks`

## Folder Layout

```text
task_daily_vb_den/
  daily_task_vb_den.py
  utils.py
  behavior_telemetry.py
  reset_task_test.py
  setup.bat
  config.template.json
  config.json
  docs/
    STC_VB_DEN_AI_AGENT.md
  backup/
    VAN_BAN_DEN/
      BACKUP_LOG.md
      VAN_BAN_DEN.<versioned milestone backups>
  processed/
    <run>.xlsx
    <run>.log
    VBDEN_YY/
      downloads/
      __quarantine/
```

## Runtime Flow

```mermaid
flowchart TD
    A["setup.bat"] --> B["prepare env"]
    B --> C["resolve config"]
    C --> D["launch task detached"]
    D --> E["login"]
    E --> F["navigate menu"]
    F --> G["scrape pages"]
    G --> H["export Excel"]
    H --> I["download physical files"]
    I --> J["write run log"]
    I --> K["update checkpoint"]
    I --> L["quarantine if suspicious"]
```

## Output Rules

### Excel

- File name uses the same stem as the run log.
- The stem is based on the current date.
- If the name already exists, the suffix is incremented in sync for both Excel and log.
- Excel should remain the source of truth for manual review.
- `Daily_Tasks` shows a compact summary block above the real data header: total documents, agency counts, and document-form counts.
- Detailed reporting, filtering, and charts stay in `Report task`.
- Any code that reads `Daily_Tasks` must scan for the real header row because summary rows are allowed above it.
- `Sá»‘ ngÃ y xá»­ lÃ½` is derived from the portal deadline cell and must include the portal color signal such as `Äá»`, `Äen`, or `Nháº¡t` when that signal is available.
- Preserve user formatting, added columns, added rows, notes, highlights, widths, row heights, and added sheets whenever possible.
- The bot should write by the detected header/mapping, then continue appending/updating only task-owned mapped fields.

### Run Log

- A per-run `.log` file is created live.
- It sits next to the year bucket output, not in a random scratch folder.
- It mirrors the console log so the operator can follow the run in real time.

### Downloaded Files

- Physical downloads go under the yearly bucket.
- Naming must sanitize illegal filesystem characters.
- Long paths should fall back to quarantine.
- Suspicious popups or mismatched content should also go to `__quarantine`.
- `XoÃ¡ dá»¯ liá»‡u` means delete physical downloaded files/folders only; it must not delete the Excel row.

## Raw Input Lean Rule

All raw input from the portal and from existing Excel files must be lean before downstream processing.

Lean means:

- Preserve business meaning: symbols, document titles, agencies, dates, urgency, colors, and record IDs.
- Remove transport noise: non-breaking spaces, zero-width characters, control characters, repeated spaces, and empty sentinel values such as `nan`, `none`, or `null`.
- Normalize Unicode to a stable form before matching, exporting, downloading, or comparing duplicates.
- Do not infer important business fields from unsafe positional guesses when the portal header is missing or shifted.
- `Sá»‘ Ä‘áº¿n` must come from a trusted header/attribute mapping; if it cannot be proven, leave it blank and log/review instead of falling back to STT.
- Filename sanitizing is a separate step: free-text filenames may remove accents/special characters, but raw Excel mapping should keep readable Vietnamese content.

## Duplicate Rule

- Fast rerun skip means all 4 fields match: `Sá»‘ Ä‘áº¿n`, `HÃ¬nh thá»©c`, `kÃ½ hiá»‡u`, `cÆ¡ quan ban hÃ nh`.
- Exact duplicates must be skipped on rerun so the bot does not waste time rewriting the same row.
- If only one or some of those fields overlap, keep the rows near each other in Excel and highlight the overlapping mapped cells for manual review.
- Duplicate grouping/highlighting may include `trÃ­ch yáº¿u` for manual review, but rerun skip must use the 4-field rule above.

## Naming Conventions

Current folder convention:

`VBDEN_YY/TEN CO QUAN/SO KY HIEU_TRICH YEU_CO QUAN BAN HANH_SO DEN_RECORD ID(dd.mm)`

Notes:

- Keep the symbol readable.
- Remove accents from free-text content when needed.
- Keep `so_den` intact in the name.
- Use `dd.mm` extracted from `Record_ID`.
- Avoid generating empty subfolders.

## Behavior Telemetry

The agent also records behavior data so later runs can adapt better:

- login latency
- menu render time
- page scrape latency
- download success and failure
- popup mismatch and quarantine events

Important files:

- `behavior_telemetry.json`
- `behavior_events.csv`
- `adaptive_timing.json`

These are generated artifacts and should be reset together with the task when starting fresh.

## Handoff Format

When resuming a run, the operator should know:

- current stage
- last successful stage
- config path
- year bucket
- Excel output directory
- download directory
- quarantine directory
- current failure reason if any
- latest backup version

Suggested handoff block:

```text
Status: running | paused | failed | done
Last stage: login | scrape_page | export_excel | download | quarantine
Config: <absolute path>
Output: <absolute path>
Downloads: <absolute path>
Log: <absolute path>
Checkpoint: <absolute path>
Backup: <backup folder name>
Next step: <exact next action>
```

## Reset Policy

Reset should remove only generated artifacts:

- Excel outputs created by the task
- physical downloads created by the task
- quarantine folders
- telemetry files
- checkpoint files
- temporary browser artifacts if safe

Reset should not remove:

- source code
- user notes
- user-added documentation
- manually edited files unless explicitly requested

## Troubleshooting

### No config found

- Create `config.json` from `config.template.json`.
- Or set `HERMES_AI_CONFIG_PATH` to a different file.

### Browser does not open

- Check `browser.headless`.
- Check Playwright browser installation.
- Check whether the selected browser exists on the machine.

### Log exists but file download is wrong

- Inspect the matching run log.
- Check popup match logic.
- Check row lookup / DOM targeting.
- Check quarantine rules and the `_download_manifest.json` file.

### Excel column mapping is off

- Verify the mapping function that writes rows to Excel.
- Check `so_den`, `so_ky_hieu_col`, `ngay_den_col`, `ngay_van_ban_col`, `don_vi_ban_hanh_col`, `trich_yeu_col`, and `han_xu_ly_col`.
- Preserve user-added columns and notes.

## Operational Rules For Future AI Agents

- Prefer small, traceable changes.
- Back up before changing core logic.
- Use project-local backup root `backup/VAN_BAN_DEN` for incoming documents; never create loose `backups` or `back up task...` folders.
- Append each backup purpose to `backup/VAN_BAN_DEN/BACKUP_LOG.md` in one concise technical line.
- Project-local backup is default-on. Show a 10s popup or run `backup_policy.py --timeout 10`; Enter/timeout/closing the popup means mirror into `backup/VAN_BAN_DEN`, and only explicit `Khong/No` skips the local copy.
- Keep the scrape layer stable unless there is a proven bug.
- Fix row lookup before changing download code if the row target is wrong.
- Keep logs human-readable and file-based.
- Do not rename files in a way that breaks the manifest or quarantine recovery path.

## Reference Files

- `setup.bat`
- `config.template.json`
- `daily_task_vb_den.py`
- `reset_task_test.py`
- `utils.py`
- `behavior_telemetry.py`

