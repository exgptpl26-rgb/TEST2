# STC VB Di Agent Rules

This workspace runs the STC outgoing-document scrape automation (VÄƒn Báº£n Äi).

## Core rules

- This task is SCRAPE ONLY â€” no file downloads. Output is Excel only.
- Backup root for outgoing docs: `backup/VAN_BAN_DI` (NOT VAN_BAN_DEN).
- Output folder template: `VBDI_{YearYY}` (NOT VBDEN_YY).
- Record ID prefix: `VBDI` (NOT VBDEN).
- Checkpoint file: `checkpoint_vb_di.json`.
- Each task uses its own `.venv` â€” do not share with task_daily_vb_den.
- Config must be local: `config.json` beside `daily_task_vb_di.py`.
- Preserve user Excel work: added columns, highlights, notes, widths.
- Write/update by detected header and known mapping only.
- Keep logs human-readable and file-based.
- Never infer Sá»‘ Ä‘i from STT or positional fallback.
- Fast rerun skip: match on (Sá»‘ Ä‘i + KÃ½ hiá»‡u + NgÃ y ban hÃ nh).

## Portal navigation for VB Äi

- Menu: VÄƒn Báº£n Äi â†’ VÄƒn Báº£n Äi CÃ¡ NhÃ¢n (or equivalent menu item)
- URL signal: "van_ban_di" in current URL after navigation
- Table: same DataTable JS library as VB Äáº¿n

## Excel columns (VB Äi)

```
STT | Sá»‘ Ä‘i | NgÃ y ban hÃ nh | KÃ½ hiá»‡u | TrÃ­ch yáº¿u | NÆ¡i nháº­n |
NgÆ°á»i kÃ½ | HÃ¬nh thá»©c | TÃ¬nh tráº¡ng | tracelog | Record ID
```

## Phase C append rule

- Phase C is append history and must not drop prior rows from previous exports.
- Before dedupe, phase C normalizes these 4 fields:
  - Ký hiệu
  - Trích yếu
  - Hình thức
  - Người soạn thảo
- If all 4 normalized fields match, keep 1 row and append 	racelog.
- If any 1 of the 4 fields differs, keep both rows and append as new history.
## Shared utilities

The following files are symlinked/copied from task_daily_vb_den:
- utils.py
- agency_normalization.py
- behavior_telemetry.py
- backup_policy.py
- dependency_doctor.py

Do NOT edit these copies â€” edit in task_daily_vb_den and re-sync.

## Backup rule

- Back up before changing scrape, Excel export, reset, setup, or browser logic.
- Use `backup/VAN_BAN_DI` as canonical backup root for this task.
- Append one short technical entry to `backup/VAN_BAN_DI/BACKUP_LOG.md`.

## New PC setup

1. `TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat prepare`
2. `TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat config` â€” fill URL, credentials, output_root
3. `TASK_DAILY_VB_DI - CONTROL CENTER.08.06.26.bat`
4. `TASK_DAILY_VB_DI - CLASSIC RUN.08.06.26.bat` â€” direct classic run path

## Primary docs

- `AGENT.md` (this file)
- `docs/STC_VB_DI_AI_AGENT.md`
- `docs/STC_VB_DI_ARCHITECTURE_SUMMARY.md`

