# Run On Another PC

Guide for moving this project to another Windows computer and continuing safely.

## What To Copy

Copy the whole project folder:

```text
task_daily_vb_den\
```

Keep these files/folders together because they store shared work state:

- `checkpoint_new_portal.json`
- `processed\`
- `logs\`
- `global_output_path.txt`
- `adaptive_timing.json`
- `behavior_telemetry.json`
- `config.json`

Do not copy only `daily_task_vb_den.py` or only the Excel files. The task needs the full folder to resume correctly.

## What Not To Worry About

These are machine-local runtime folders:

- `.venv\`
- `.ms-playwright\`

They are allowed to be different on each PC. If they are missing or do not match the new machine, setup will rebuild or repair them.

## How To Run On The New PC

1. Copy or extract the whole `task_daily_vb_den` folder to the new PC.
2. Open the folder.
3. Open `launchers`.
4. Double-click `TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat` for the GUI, or `TASK DAILY VB DEN - CLASSIC RUN.08.06.26.bat` for the compact classic console menu.
5. Use the Control Center to choose the run flow.

Normal users should run one of these two launchers:

```bat
launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat
launchers\TASK DAILY VB DEN - CLASSIC RUN.08.06.26.bat

When you open `TASK DAILY VB DEN - CLASSIC RUN.08.06.26.bat` with no argument, it shows a small console menu:
- `1` Run now
- `2` Watch / debug
  This mode now prefers a low-noise watch surface: browser + progress monitor, with extra prompt windows routed to logs by default.
- `3` Open docs
- `4` OCR setup
- `5` OCR setup advanced
- `X` Exit
```

Do not run helper files inside `launchers\_internal\` unless debugging.

## First Run Behavior

On the first run on a new PC, the project checks the local runtime:

- if `.venv` is valid for this PC, it reuses it
- if `.venv` is missing or from another PC/runtime, it repairs or rebuilds it
- if Playwright Chromium is missing, it installs the browser locally
- if checkpoint/state exists in the project folder, the task can continue from that state

This means Excel files, downloaded files, logs, and checkpoint data move with the project folder, while Python/runtime binaries stay local per machine.

## Resume Or Start New

Use the Control Center:

- Resume / Continue: continue from existing checkpoint and output folder.
- New / Reset flow: start a fresh run only when you intentionally want a new scrape state.
- Backup Now: create a timestamped backup before risky changes or before moving the folder.

Backup snapshots are stored under:

```text
backup\operator_snapshots\
```

## If It Does Not Run

Try these in order:

1. Run `launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat` again, or try `launchers\TASK DAILY VB DEN - CLASSIC RUN.08.06.26.bat`.
2. If the GUI does not open, run from project root:

```bat
setup.bat prepare
setup.bat run
```

3. If OCR is needed, open `TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat` and use the OCR setup lane.
4. If login/network fails, check portal access manually in the browser first.

## Important Rule

The normal user launchers are the dated Control Center and the dated Classic Run launchers:

```bat
launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat
launchers\TASK DAILY VB DEN - CLASSIC RUN.08.06.26.bat
```

When the control center is updated in a later release, the visible launcher name may move forward to a newer date in the same format:

```text
CONTROL CENTER.dd.mm.yy.bat
```

Everything else is internal support logic.
