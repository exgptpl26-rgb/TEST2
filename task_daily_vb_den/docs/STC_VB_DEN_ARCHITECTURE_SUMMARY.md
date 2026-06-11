---
title: STC VB Den Architecture Summary
tags:
  - stc
  - vbden
  - architecture
  - obsidian
  - ai-agent
created: 2026-04-26
updated: 2026-05-06
---

# Architecture Summary

STC VB Den Browser Automation Harness v1.0.0

This note is a compact architecture map for users and future agents.
It explains what the system is, how it works, and what must stay stable.

## Why this note exists

- Give a fast mental model of the task.
- Show the relationship between memory, skills, protocols, and harness rules.
- Explain which files and code paths own which responsibility.
- Make future changes safer and easier to hand off.

## Architecture Tree

```text
STC VB Den Browser Automation Harness v1.0.0
|
|-- MEMORY (4 layers)
|   |-- Layer 1: Working Context      - current run state, current row, current page, current browser session
|   |-- Layer 2: Episodic Experience  - checkpoint, run log, manifest history, quarantine history, telemetry
|   |-- Layer 3: Semantic Knowledge   - naming rules, DOM patterns, Excel mapping, download rules, recovery rules
|   `-- Layer 4: Personalized Memory  - user preferences, portal profiles, output root, visibility, cloud mode
|
|-- SKILLS (7 domain skills)
|   |-- Config_Resolver
|   |-- Portal_Login_Manager
|   |-- Row_Target_Resolver
|   |-- Scrape_Normalize_Exporter
|   |-- Download_Validate_Rename_Manager
|   |-- Quarantine_Recovery_Manager
|   `-- Telemetry_And_Handoff_Emitter
|
|-- PROTOCOLS (5 coordination protocols)
|   |-- PR-01: Portal_Profile_Select
|   |-- PR-02: Login_And_Session_Stabilize
|   |-- PR-03: Row_Lookup_And_Popup_Verify
|   |-- PR-04: Download_And_Manifest_Persist
|   `-- PR-05: Export_Reset_Resume_Handoff
|
`-- HARNESS (6 dimensions)
    |-- D1: ReAct loop with human gates on risky actions
    |-- D2: Single task root sandbox per run
    |-- D3: 4-tier oversight: Auto -> Notify -> Confirm -> Manual review
    |-- D4: Observability across console, run log, Excel tracelog, manifest, telemetry
    |-- D5: Config-driven policy and cloud-sync stability waits
    `-- D6: Priority rules: correctness before speed, recovery before retry storms
```

## Memory Layers

### Layer 1: Working Context

What is active right now:

- current browser and session state
- current portal profile
- current page and row target
- current output root and year bucket
- current retry or recovery state

This layer is short-lived. It changes every run.

### Layer 2: Episodic Experience

What happened in previous runs:

- checkpoint.json
- run log files
- success and failure traces
- manifest history for downloads
- quarantine history
- behavior telemetry

This layer helps the task resume after interruption.

### Layer 3: Semantic Knowledge

What should be remembered as stable rules:

- naming convention
- row lookup strategy
- popup validation logic
- Excel column mapping
- raw input lean contract
- quarantine rules
- cloud sync delay policy
- reset policy

This layer should change only when the business rule changes.

### Layer 4: Personalized Memory

What belongs to the user or machine profile:

- chosen portal URL and credentials
- preferred output root
- browser visibility preference
- cloud sync mode
- logging preferences
- detached launch behavior

This layer should not be hardcoded in the task logic.

## Skills

### 1. Config_Resolver

Reads config from the supported sources and resolves the active task paths.

### 2. Portal_Login_Manager

Opens the portal, selects the right profile, and stabilizes the session.

### 3. Row_Target_Resolver

Finds the correct row in the DataTable or DOM before download starts.

### 4. Scrape_Normalize_Exporter

Scrapes data, normalizes columns, and writes the Excel file.

### 5. Download_Validate_Rename_Manager

Downloads the real file, validates it, renames it, and writes the manifest.

### 6. Quarantine_Recovery_Manager

Moves suspicious files to `__quarantine` and restores them when a later run proves they match.

### 7. Telemetry_And_Handoff_Emitter

Writes run log, behavior telemetry, checkpoint, and handoff state.

## Protocols

### PR-01: Portal_Profile_Select

Goal:

- choose the correct portal URL and credentials

Inputs:

- config.json
- user-selected portal profile

Outputs:

- active portal session parameters

### PR-02: Login_And_Session_Stabilize

Goal:

- log in reliably and wait for the portal to settle

Key rule:

- do not continue until the page is stable enough for row lookup

### PR-03: Row_Lookup_And_Popup_Verify

Goal:

- resolve the target row before any download click
- verify the popup belongs to the same row

Key rule:

- row correctness is more important than speed

### PR-04: Download_And_Manifest_Persist

Goal:

- download the real file
- rename it according to the naming convention
- write `_download_manifest.json`

Key rule:

- file identity must match the row identity

### PR-05: Export_Reset_Resume_Handoff

Goal:

- export Excel
- update checkpoint
- write run log
- support reset and resume

Key rule:

- handoff must be enough for a future agent to continue without guesswork

## Harness

### D1: ReAct Loop With Human Gates

- high-risk actions should not happen silently
- if the task is about to do something destructive or ambiguous, notify the user

### D2: Single Task Root Sandbox

- one run should live under one output root
- do not scatter Excel, logs, and downloads across unrelated folders

### D3: 4-Tier Oversight

Recommended levels:

1. Autonomous
2. Notify
3. Confirm
4. Manual review

Use stronger oversight when the task is about to overwrite, quarantine, or reset data.

### D4: Observability Across 5 Signals

Important signals:

- console log
- run log file
- Excel tracelog
- download manifest
- behavior telemetry

If a later agent cannot inspect these signals, the system is too opaque.

### D4b: Operator UI Layer

The detached run now has a small operator-facing monitor layer:

- `Tkinter/ttk` mini monitor for live progress
- non-activating choice popups for browser, portal, date scope, and run mode
- `10s` auto-continue on defaults
- `Enter` accepts the current default quickly
- fixed `Tahoma` font for stable Vietnamese rendering, with room for English helper text
- never use status UI that steals focus during normal detached execution

This UI layer is not the data source of truth.
It is only a passive display over checkpoint, runtime log, and status snapshot state.

### D5: Config-Driven Policy

The task should not depend on machine-specific hardcoded paths.

Rules:

- use `output_root` or `storage_root` as the shared root
- keep Excel and log at the same level as `VBDEN_YY`
- only enable cloud mode when the folder is cloud-synced

### D6: Priority Rules

When tradeoffs appear:

1. correctness
2. traceability
3. recovery
4. performance

That means the task should prefer safe retry, manifest validation, and quarantine over a fast but uncertain action.

## How It Works

```mermaid
flowchart TD
    A["config.json"] --> B["resolve output root"]
    B --> C["launch browser detached or visible"]
    C --> D["login"]
    D --> E["navigate portal"]
    E --> F["scrape rows"]
    F --> G["export Excel"]
    F --> H["download real file"]
    H --> I["validate manifest and file identity"]
    I --> J{"match?"}
    J -- yes --> K["finalize and log success"]
    J -- no --> L["quarantine or restore"]
    K --> M["write checkpoint and handoff"]
    L --> M
    M --> N["cloud sync wait if enabled"]
```

## Implementation Rules

- Keep the scrape layer stable unless there is proven DOM drift.
- Treat all portal/Excel ingress values as lean raw data before matching, exporting, or downloading.
- Lean raw data removes transport noise but preserves business meaning; do not strip Vietnamese text from Excel mapping.
- Never fill `Sá»‘ Ä‘áº¿n` from STT or positional fallback when the portal header/attribute is not trusted.
- Fast rerun skip uses 4 fields: `Sá»‘ Ä‘áº¿n`, `HÃ¬nh thá»©c`, `kÃ½ hiá»‡u`, `cÆ¡ quan ban hÃ nh`.
- Partial duplicate review may also consider `trÃ­ch yáº¿u`, and overlapping mapped cells must stay grouped and highlighted together.
- If row lookup changes, update popup validation and download naming at the same time.
- Deadline handling must prefer the actual portal `háº¡n xá»­ lÃ½` cell color when building `Sá»‘ ngÃ y xá»­ lÃ½`.
- If naming convention changes, update the manifest, quarantine, and reset logic too.
- If output root changes, keep Excel, log, and `VBDEN_YY` as siblings.
- `Daily_Tasks` may contain summary rows above the data header; all Excel readers must locate the real header row before parsing data.
- Excel export must preserve user formatting, notes, added columns, added rows, highlights, column widths, row heights, and extra sheets whenever possible.
- `XoÃ¡ dá»¯ liá»‡u` only purges physical downloaded files/folders; the Excel row stays as audit history.
- If cloud mode is on, wait after file writes so sync clients do not race the task.
- Keep logs human-readable and file-based.
- Prefer small, traceable changes over broad rewrites.

## File Map

The main runtime pieces are:

- [daily_task_vb_den.py](../daily_task_vb_den.py) - main harness and browser workflow
- [utils.py](../utils.py) - config, logging, Excel helpers, and UI helpers
- [stc_progress_monitor.py](../stc_progress_monitor.py) - passive `Tkinter` mini dashboard for detached progress
- [behavior_telemetry.py](../behavior_telemetry.py) - behavior collection and observability
- [reset_task_test.py](../reset_task_test.py) - safe cleanup and reset helper
- [config.template.json](../config.template.json) - user-editable config template
- [setup.bat](../setup.bat) - portable bootstrap and detached launch

## Quick Start For Future Agents

1. Read this note first.
2. Read [STC_VB_DEN_AI_AGENT.md](./STC_VB_DEN_AI_AGENT.md) for the operational rules.
3. Check the active config and output root.
4. Confirm the current checkpoint and last successful stage.
5. Make the smallest safe change that fixes the observed problem.
6. Re-run validation and verify the run log, Excel, and manifest.

## Handoff Block

Use this format when resuming work:

```text
Status: running | paused | failed | done
Last stage: login | scrape_page | export_excel | download | quarantine
Config: <absolute path>
Output root: <absolute path>
Excel: <absolute path>
Log: <absolute path>
Downloads: <absolute path>
Checkpoint: <absolute path>
Backup: backup/VAN_BAN_DEN/<backup folder name>
Next step: <exact next action>
```

## Bottom Line

This harness is a controlled browser automation system with:

- layered memory
- stable skills
- explicit coordination protocols
- strict observability
- config-driven output layout
- safe recovery paths

If a future change breaks one of those properties, the first place to look is the protocol or harness rule, not the scrape loop alone.

