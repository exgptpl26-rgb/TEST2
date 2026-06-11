# GitHub Model Entry

This file is the fastest entrypoint for another model or engineer reading this repository on GitHub.

## Project Purpose

This project scrapes STC outgoing-document portal data (`Văn bản đi`) and exports the result to Excel.

Scope:

- scrape only
- no file download workflow
- Excel export is the final output
- operator can run via GUI control center or classic batch launcher

## Read Order

Read in this order:

1. `GITHUB_MODEL_ENTRY.md`
2. `AGENT.md`
3. `docs/STC_VB_DI_AI_AGENT.md`
4. `docs/STC_VB_DI_ARCHITECTURE_SUMMARY.md`
5. `daily_task_vb_di.py`
6. `vb_di_control_center.py`
7. `portable_setup.py`

## Core Files

- `daily_task_vb_di.py`
  - main scrape pipeline
  - portal navigation
  - phase scrape logic
  - Excel export
  - checkpoint handling
  - Phase C append and dedupe behavior

- `utils.py`
  - shared config, Excel, checkpoint, normalization, and helper utilities
  - loads `config.json` and merges `config.secrets.json` if present

- `vb_di_control_center.py`
  - compact multi-lane Tkinter GUI
  - each action can spawn its own task lane
  - includes status, task logs, checkpoint actions, backup actions

- `portable_setup.py`
  - setup/bootstrap entrypoint
  - prepares local runtime
  - creates config files if missing
  - opens config/docs

## Operator Files

- `TASK_DAILY_VB_DI - CONTROL CENTER.08.06.26.bat`
  - launch GUI control center

- `TASK_DAILY_VB_DI - CLASSIC RUN.08.06.26.bat`
  - direct classic run path

- `TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat`
  - environment/setup entrypoint

## Config Model

Shared non-secret config:

- `config.json`
- `config.template.json`

Local-only secrets:

- `config.secrets.json`
- `config.secrets.template.json`

Important:

- `config.secrets.json` is local-only and should not be committed
- the project is designed to keep public-safe config separate from credentials

## Main Runtime Behavior

There are 3 business phases:

1. `Văn bản đi cần xử lý`
2. `Văn bản đi đã xử lý`
3. `Văn bản đi đã phát hành`

Behavior model:

- Phase A and Phase B are latest-state sheets
- Phase C is append-history
- Phase C never drops old rows just because the current date scope is smaller
- Phase C dedupe key uses 4 normalized fields:
  - `Ký hiệu`
  - `Trích yếu`
  - `Hình thức`
  - `Người soạn thảo`

If all 4 fields match, keep one row.
If any field differs, append a new row.

## Excel / Output Model

Primary output folders:

- `processed/`
- year folder pattern from config, default `VBDI_{YearYY}`

Workbook behavior:

- bilingual headers
- search sheet present
- wrap text for export rows
- preserve user formatting where possible when using previous workbook as append base

## Local State And Non-Public Files

Usually local-only:

- `.venv/`
- `.ms-playwright/`
- `.browser_state/`
- `.tmp/`
- `processed/`
- `logs/`
- `stable_point/`
- `checkpoint_vb_di.json`
- `config.secrets.json`

See:

- `.gitignore`
- `PUBLIC_SCRUB_CHECKLIST.md`

## Backup / Safety

Canonical backup root:

- `backup/VAN_BAN_DI/`

Manual snapshot root:

- `backup/VAN_BAN_DI/manual_snapshots/`

Before changing core scrape/export/setup logic, check:

- `backup/VAN_BAN_DI/BACKUP_LOG.md`

## If Another Model Needs To Modify This Repo

Prefer editing:

- `daily_task_vb_di.py` for scrape/export behavior
- `vb_di_control_center.py` for GUI/operator behavior
- `portable_setup.py` for setup/runtime/config behavior

Be careful with:

- `utils.py`
- `agency_normalization.py`
- `behavior_telemetry.py`
- `backup_policy.py`
- `dependency_doctor.py`

Those are shared/support files and should be changed conservatively.

## Public Sharing

Before publishing the repository:

1. delete local `config.secrets.json`
2. read `PUBLIC_SCRUB_CHECKLIST.md`
3. review `backup/VAN_BAN_DI/`
4. verify `.gitignore`

