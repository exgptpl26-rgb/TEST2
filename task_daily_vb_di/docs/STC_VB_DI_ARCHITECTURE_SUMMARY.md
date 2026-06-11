---
title: STC VB Di â€” Architecture Summary & AI Agent Deep Knowledge
tags: [stc, vbdi, architecture, ai-agent]
created: 2026-05-30
---

# STC VB Di â€” Architecture Summary

This document is the single source of truth for any AI agent or developer
continuing work on this task. Read this before touching any file.

---

## 1. What This Task Does

Scrapes **outgoing documents (VÄƒn Báº£n Äi)** from the STC portal and exports
to Excel. **No file downloads** â€” scrape-to-Excel only.

Parent task (incoming docs): `../task_daily_vb_den/`
This task (outgoing docs): `../task_daily_vb_di/`

Both tasks are **fully independent**: separate `.venv`, separate config,
separate output, separate checkpoint, separate backup root.

---

## 2. Architecture Tree

```
STC VB Di Scrape Harness
â”‚
â”œâ”€â”€ CONFIG (config.json)
â”‚   â”œâ”€â”€ portal URL + credentials
â”‚   â”œâ”€â”€ output_root path
â”‚   â””â”€â”€ browser settings (headless, minimize)
â”‚
â”œâ”€â”€ PORTAL ADAPTER (daily_task_vb_di.py)
â”‚   â”œâ”€â”€ [1] login-form detection, not URL-only detection
â”‚   â”œâ”€â”€ [2] page/frame DataTable scope resolution
â”‚   â”œâ”€â”€ [3] menu click via text first, DOM fallback second
â”‚   â”œâ”€â”€ [4] phase opener selection for A/B/C queues
â”‚   â””â”€â”€ [5] table wait/read against the resolved scope
â”‚
â”œâ”€â”€ FLOW (daily_task_vb_di.py)
â”‚   â”œâ”€â”€ [1] load_config â†’ resolve output root
â”‚   â”œâ”€â”€ [2] launch Playwright Chromium (block noise resources)
â”‚   â”œâ”€â”€ [3] login (auto-fill or wait for manual)
â”‚   â”œâ”€â”€ [4] navigate to the phase target
â”‚   â”œâ”€â”€ [5] scrape pages (DataTable pagination)
â”‚   â”œâ”€â”€ [6] apply A/B latest + C append business flow
â”‚   â”œâ”€â”€ [7] export Excel
â”‚   â””â”€â”€ [8] save checkpoint + write run log
â”‚
â”œâ”€â”€ SHARED UTILITIES (copied from task_daily_vb_den)
â”‚   â”œâ”€â”€ utils.py               config, Excel, checkpoint, lean_raw_value
â”‚   â”œâ”€â”€ agency_normalization.py agency name normalization
â”‚   â”œâ”€â”€ behavior_telemetry.py  telemetry
â”‚   â”œâ”€â”€ backup_policy.py       backup discipline
â”‚   â””â”€â”€ dependency_doctor.py   dependency verification
â”‚
â”œâ”€â”€ OUTPUT
â”‚   â”œâ”€â”€ <output_root>/VBDI_YY/<Excel>.xlsx
â”‚   â”œâ”€â”€ <output_root>/VBDI_YY/<run>.log
â”‚   â””â”€â”€ checkpoint_vb_di.json
â”‚
â””â”€â”€ BACKUP
    â””â”€â”€ backup/VAN_BAN_DI/BACKUP_LOG.md
```

---

## 3. Portal Knowledge (STC QLVB Portal)

### Portal type
Legacy ASP.NET Web Forms (ASPX). Uses jQuery DataTables plugin for all data grids.
Self-signed SSL certificate â†’ all browser contexts use `ignore_https_errors=True`.

### Portal URL
| Portal | URL |
|--------|-----|
| Default | https://qlvb.tphcm.gov.vn/qlvbdh/main |

### Login flow
1. Navigate to portal URL
2. Fill `#userName` / fallback username selectors
3. Fill `#passWord` / fallback password selectors
4. Click `#submitBtn` / fallback submit selectors
5. Detect logged-in state by disappearance of the real login form, not only URL
6. If credentials missing or login requires manual action â†’ wait up to 5 min

### Navigation to VB Äi
The portal shell is not enough. The scraper must reach the actual outgoing-document
queue surface before scraping starts.

Practical rules:
- Treat A/B/C as 3 separate queue surfaces, not only 3 text labels.
- Text click is best-effort only. Real navigation may require a portal DOM action,
  runtime JS function, or a queue-specific `href`/`onclick`.
- The outgoing table may live in the main page or inside a frame, so scraping must
  resolve the active DataTable scope before reading headers/rows.
- URL fragment checks are weak evidence only. Table presence in the resolved scope is stronger.

### DataTable structure (VB Äi)
Same jQuery DataTables library as VB Äáº¿n.

Expected table columns (standard Vietnamese document management â€” confirm on live portal):
| Portal header    | Excel column    | Notes |
|-----------------|-----------------|-------|
| STT             | STT             | Row number |
| Sá»‘ Ä‘i           | Sá»‘ Ä‘i           | Outgoing doc number â€” KEY field |
| NgÃ y ban hÃ nh   | NgÃ y ban hÃ nh   | Issue date |
| KÃ½ hiá»‡u / Sá»‘ kÃ½ hiá»‡u | KÃ½ hiá»‡u   | Document symbol |
| TrÃ­ch yáº¿u       | TrÃ­ch yáº¿u       | Summary/title |
| NÆ¡i nháº­n        | NÆ¡i nháº­n        | Recipient(s) |
| NgÆ°á»i kÃ½        | NgÆ°á»i kÃ½        | Signer |
| HÃ¬nh thá»©c       | HÃ¬nh thá»©c       | Document form/type |
| TÃ¬nh tráº¡ng      | TÃ¬nh tráº¡ng      | Status |

**âš ï¸ All column names above are assumptions based on standard VB Äi structure.
MUST verify against live portal with Chrome before production use.**

### Pagination
- Uses DataTables `.paginate_button.next:not(.disabled)` for next page
- Rows per page: configurable via `select[name$='_length']`
- Info text: `.dataTables_info` â€” pattern "Showing X to Y of Z entries"

## 3b. Logical Scrape System

The working scrape system for `vb_di` should mirror the stable ideas from `vb_den`,
but scoped to scrape-only output:

1. Portal session layer
   - resolve config
   - launch Chromium with `ignore_https_errors=True`
   - wait until the login form is truly gone

2. Portal adapter layer
   - locate the active queue surface
   - resolve whether the table is on the page or in a frame
   - open the target phase queue using the best known portal action

3. DataTable layer
   - detect headers from the active scope
   - set page size in the same scope
   - paginate within the same scope
   - never assume top-page DOM ownership after navigation

4. Business flow layer
   - Phase A = draft, keep latest document state
   - Phase B = draft pending signature, keep latest document state
   - Phase C = official authority letter, append every matching history row
   - when C matches A/B identity, append the trace relationship

5. Export layer
   - preserve base column order
   - write multi-sheet workbook
   - keep traceability in `tracelog`

---

## 4. File Map

| File | Purpose |
|------|---------|
| `daily_task_vb_di.py` | Main scraper â€” 594 lines, full architecture |
| `utils.py` | Shared helpers (copy from vb_den, do not edit here) |
| `agency_normalization.py` | Agency name normalization (copy from vb_den) |
| `behavior_telemetry.py` | Telemetry (copy from vb_den) |
| `backup_policy.py` | Backup discipline (copy from vb_den) |
| `portable_setup.py` | Bootstrap + venv + package (adapted from vb_den) |
| `TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat` / `setup.sh` | Shell entry points â†’ delegate to portable_setup.py |
| `config.json` | Public-safe shared config: portal URL, output paths, scrape defaults |
| `config.secrets.json` | Local-only secrets: username, password, API keys |
| `TASK_DAILY_VB_DI - CONTROL CENTER.08.06.26.bat` | User-facing control-center launcher |
| `requirements.txt` | pandas, openpyxl, playwright |
| `docs/STC_VB_DI_AI_AGENT.md` | Operational overview |
| `docs/STC_VB_DI_ARCHITECTURE_SUMMARY.md` | This file |
| `backup/VAN_BAN_DI/BACKUP_LOG.md` | Backup history |
| `AGENT.md` | Agent rules, quick reference |

---

## 5. Key Constants in daily_task_vb_di.py

```python
_TASK_NAME        = "VB_DI"
_FOLDER_TEMPLATE  = "VBDI_{YearYY}"     # output year bucket
_RECORD_ID_PREFIX = "VBDI"              # e.g. 26.5.30.001.VBDI
_CHECKPOINT_FILE  = "checkpoint_vb_di.json"
```

---

## 6. Excel Output Contract

File: `VBDI_YYYYMMDD_HHMM.xlsx`
Location: `<output_root>/` (not in year bucket, beside it)

Sheet: `Daily_Tasks`
Columns in order:
```
STT | Sá»‘ Ä‘i | NgÃ y ban hÃ nh | KÃ½ hiá»‡u | TrÃ­ch yáº¿u |
NÆ¡i nháº­n | NgÆ°á»i kÃ½ | HÃ¬nh thá»©c | TÃ¬nh tráº¡ng | tracelog | Record ID
```

Rules:
- Preserve user-added columns, notes, highlights, widths
- Write only known mapped columns
- tracelog = "scraped page=N row=M" for each row
- Record ID = `yy.m.dd.NNN.VBDI` (e.g. `26.5.30.001.VBDI`)

---

## 7. Duplicate / Rerun Skip Rule

Fast rerun skip: all 3 fields match â†’ skip row (do not re-export)
```
skip_key = f"{Sá»‘ Ä‘i}|{KÃ½ hiá»‡u}|{NgÃ y ban hÃ nh}"
```

Checkpoint stores `processed_ids` as a list of skip_keys.
On resume, rows whose skip_key is already in checkpoint are skipped.

---

## 8. Current State (as of 2026-05-31)

### âœ… Done
- Full folder structure + all config/setup files
- `daily_task_vb_di.py` â€” 3-phase multi-section scraper:
  - Phase A: VÄƒn Báº£n Äi Cáº§n Xá»­ LÃ½
  - Phase B: VÄƒn Báº£n Äi Cáº§n PhÃ¡t HÃ nh
  - Phase C: VÄƒn Báº£n Äi ÄÃ£ Xá»­ LÃ½
- Auto-detects ALL table columns per phase (no hardcoded column list)
- Multi-sheet Excel output: 1 sheet per phase + Tá»•ng Há»£p summary sheet
- Crash-safe checkpoint per page per phase (resume from any point)
- `--phase can_xu_ly|can_phat_hanh|da_xu_ly` CLI to run single phase
- `--reset-checkpoint` CLI to force full re-scrape
- All shared utilities copied from vb_den
- Setup/bootstrap repaired and working
- Login selectors updated to actual portal login fields
- Page/frame-aware DataTable scope detection ported from VB Äáº¿n ideas
- A/B latest-update and C official-append export logic implemented

### âš ï¸ Pending â€” requires exact outgoing-phase opener capture

The current hard blocker is not environment or login. The scraper can start and
authenticate, but still does not know the exact live portal action that opens the
three VB Äi queues after login.

Observed facts:
- login page selectors are now known
- login shell can be detected reliably
- phase text-click alone is insufficient
- the exact A/B/C queue opener still needs to be captured from live DOM or runtime JS

### How to resolve TODOs

1. Open the live portal and log in manually.
2. Navigate to the real VB Äi queue surface.
3. Capture one of these stable opener signals:
   - `href`
   - `onclick`
   - runtime function call
   - queue-specific URL
4. Confirm which queue corresponds to A / B / C.
5. Confirm the live table selector and header texts.
6. Wire those opener signals into `daily_task_vb_di.py`.

---

## 9. Rules for Future AI Agents

1. **Never edit utils.py / agency_normalization.py here** â€” edit in task_daily_vb_den and re-copy.
2. **Backup before any core logic change** â€” use `backup/VAN_BAN_DI/BACKUP_LOG.md`.
3. **Scrape layer stability** â€” do not change scrape logic unless portal DOM change is proven.
4. **Lean raw values** â€” all portal data must pass through `lean_raw_value()` before Excel write.
5. **No Sá»‘ Ä‘i inference** â€” if Sá»‘ Ä‘i cannot be found from a trusted header, leave blank and log.
6. **Checkpoint discipline** â€” save checkpoint after every completed page, not just at end.
7. **Separate from vb_den** â€” this task has its own `.venv`, config, checkpoint, output. Never cross-reference at runtime.
8. **Column order is contract** â€” `_EXCEL_COLUMNS` list order must match Excel file. Do not reorder without migrating existing Excel files.

---

## 10. Handoff Block (copy when resuming)

```
Task: VB Di Scraper
Status: runnable, login-ready, phase opener still unresolved
Stage: awaiting live portal queue action capture
Config: task_daily_vb_di/config.json + task_daily_vb_di/config.secrets.json
Output root: set in config.json â†’ scrape.output_root
Checkpoint: task_daily_vb_di/checkpoint_vb_di.json
Next step: capture the real VB Äi phase opener action and bind it into the portal adapter
```

---

## 11. Quick Start for New Agent

```python
# Read in this order:
1. docs/STC_VB_DI_ARCHITECTURE_SUMMARY.md  â† this file
2. AGENT.md
3. daily_task_vb_di.py  (look for TODO markers first)
4. config.json + config.secrets.template.json

# Then:
5. Fill `config.json` for shared settings and `config.secrets.json` for credentials
6. TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat prepare
7. Capture the queue opener and live table/header selectors
8. Run: TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat run
```


