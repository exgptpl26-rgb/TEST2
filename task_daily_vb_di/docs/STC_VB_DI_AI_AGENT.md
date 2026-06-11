# STC VB Di AI Agent Overview

This note is the operational map for the STC "VÄƒn Báº£n Äi" agent.

## Goal

Scrape outgoing documents from the STC portal and export to Excel.
No file downloads â€” this is a pure scrape-to-Excel task.

## Quick Start

1. `TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat` â€” build .venv, install deps, install Playwright browser
2. `TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat config` â€” fill shared settings in `config.json`, fill credentials in `config.secrets.json`
3. TASK_DAILY_VB_DI - CONTROL CENTER.08.06.26.bat — start control center fast
4. TASK_DAILY_VB_DI - CLASSIC RUN.08.06.26.bat — direct classic run path

## Folder Layout

```
task_daily_vb_di/
  daily_task_vb_di.py       main scraper
  utils.py                  shared helpers (synced from task_daily_vb_den)
  agency_normalization.py   agency name helpers
  behavior_telemetry.py     telemetry
  backup_policy.py          backup discipline
  TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat / setup.sh      bootstrap
  config.template.json
  config.secrets.template.json
  config.json               shared non-secret settings
  config.secrets.json       local credentials, API keys
  AGENT.md
  docs/
  backup/
    VAN_BAN_DI/
      BACKUP_LOG.md
  processed/
    <run>.xlsx
    <run>.log
    VBDI_YY/
```

## Runtime Flow

```
TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat â†’ resolve config â†’ launch detached
  â†’ login
  â†’ open target VB Äi phase queue
  â†’ resolve active table scope (page or frame)
  â†’ scrape all pages (paginated DataTable)
  â†’ apply A/B latest + C append flow
  â†’ export Excel
  â†’ write checkpoint + run log
```

## Portal Adapter Rules

This task should follow the same portal discipline as `task_daily_vb_den`,
adapted for scrape-only work:

- Never trust URL-only login detection. Use real login-form disappearance.
- Never assume the DataTable lives on the top page. Resolve page vs frame scope first.
- Never assume text click is enough for phase opening. Prefer exact portal action when known.
- Treat phase navigation, table scope resolution, and table scraping as three separate concerns.

## A/B/C Business Flow

- A = draft needs redraft â†’ latest state only.
- B = draft pending signature â†’ latest state only.
- C = official authority letter â†’ append all official rows.
- If a C row matches an earlier A/B identity, append that relationship into `tracelog`.

### Phase C dedupe key

Phase C compares normalized values from these 4 fields:
- Ký hiệu
- Trích yếu
- Hình thức
- Người soạn thảo

If all 4 match, keep 1 row and merge 	racelog. If any 1 field differs, append as a separate row.
## Excel Output

File: `VBDI_YYYYMMDD.xlsx`
Sheet: `Daily_Tasks`

Columns:
- STT
- Sá»‘ Ä‘i
- NgÃ y ban hÃ nh
- KÃ½ hiá»‡u
- TrÃ­ch yáº¿u
- NÆ¡i nháº­n
- NgÆ°á»i kÃ½
- HÃ¬nh thá»©c
- TÃ¬nh tráº¡ng
- tracelog
- Record ID

## Duplicate Rule

Fast rerun skip: all 3 fields match â†’ (Sá»‘ Ä‘i + KÃ½ hiá»‡u + NgÃ y ban hÃ nh).

## Raw Input Lean Rule

Same as VB Äáº¿n: strip noise, preserve business meaning, normalize Unicode.

## Reset Policy

Removes: Excel outputs, checkpoint, telemetry, run logs.
Keeps: source code, config, docs, backup logs.

## Handoff Block

```
Status: running | paused | failed | done
Last stage: login | navigate | scrape_page | export_excel
Config: <path>
Output: <path>
Log: <path>
Checkpoint: <path>
Next step: <exact next action>
```

## Current Engineering State

- Environment/bootstrap is repaired and runnable.
- Login selectors are aligned to the live portal login form.
- DataTable scope resolution is ported from the `vb_den` architecture.
- Remaining portal blocker: exact live opener for the three VB Äi queue phases.



