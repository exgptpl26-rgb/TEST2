# Public Scrub Checklist

Use this checklist before publishing `task_daily_vb_den` to GitHub.

## Current Status

- `.gitignore` is already set to public-safe mode.
- `config.json` is now safe for public use.
- `config.private.json` contains real private credentials on this machine.
- This folder is currently **not** an initialized Git repository on this PC, so tracked-vs-untracked status could not be audited yet.

## Must Not Publish

Delete these from the public copy, or keep them only in a private local clone:

- `config.private.json`
- `.browser_state/`
- `logs/`
- `backup/`
- `processed/`
- `outputs/`
- `stable_point/`
- `.venv/`
- `.ms-playwright/`
- `.tmp/`
- `.headroom/`
- `checkpoint.json`
- `checkpoint.json.bak`
- `checkpoint_new_portal.json`
- `checkpoint_new_portal*.bak`
- `checkpoint_new_portal-*.json`
- `adaptive_timing.json`
- `adaptive_timing-*.json`
- `behavior_events.csv`
- `behavior_events-*.csv`
- `behavior_telemetry.json`
- `behavior_telemetry-*.json`
- `global_output_path.txt`
- `machine_runtime_manifest.json`
- `machine_runtime_manifest-*.json`
- `HANDOFF_LATEST-*.md`

## Keep In Public Repo

These are safe and should stay:

- `config.json`
- `config.template.json`
- `config.private.template.json`
- `setup.bat`
- `setup.sh`
- `portable_setup.py`
- `daily_task_vb_den.py`
- `utils.py`
- `launchers/`
- `docs/`
- `requirements*.txt`
- source helper scripts such as `backup_policy.py`, `behavior_telemetry.py`, `dependency_doctor.py`, `stc_progress_monitor.py`

## Sensitive Findings Confirmed

The following private data was found during scrub work:

- `config.private.json` currently contains real portal usernames/passwords.
- `.browser_state/` contains browser session cookies and local storage for the portal.
- historical runtime folders such as `logs/`, `backup/`, and checkpoint files can contain:
  - session URLs
  - portal navigation traces
  - user-specific machine paths
  - runtime state and operator history

## Recommended Publish Flow

1. Make a separate publish copy of the project folder.
2. Remove `config.private.json` from that publish copy.
3. Remove runtime/state folders:
   - `logs/`
   - `backup/`
   - `processed/`
   - `outputs/`
   - `stable_point/`
   - `.browser_state/`
4. Remove machine-local runtime:
   - `.venv/`
   - `.ms-playwright/`
   - `.tmp/`
   - `.headroom/`
5. Remove runtime state files:
   - `checkpoint*.json`
   - `adaptive_timing*.json`
   - `behavior_events*.csv`
   - `behavior_telemetry*.json`
   - `global_output_path.txt`
   - `machine_runtime_manifest*.json`
6. Keep only source, docs, launchers, templates, and requirements files.
7. Initialize git in the publish copy:
   - `git init`
   - `git add .`
   - `git status`
8. Before first commit, manually verify that none of the forbidden paths above appear in `git status`.

## If Git Was Already Initialized Earlier

If you later discover that sensitive files were already tracked in git history, `.gitignore` is not enough.

You must remove them from the index/history, for example:

```powershell
git rm --cached config.private.json
git rm -r --cached .browser_state logs backup processed outputs stable_point
```

Then re-check:

```powershell
git status
```

## Quick Operator Rule

For public GitHub:

- keep `config.json`
- keep `config.private.template.json`
- never publish `config.private.json`
- never publish `.browser_state`
- never publish live runtime data
