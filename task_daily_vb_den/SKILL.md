---
name: aiagent-project-portable-cleanup
description: Use when building or maintaining a portable AI/browser automation project that needs clean project roots, safe cleanup, backup discipline, per-task virtual environments, local config, Playwright browser packaging, and concise handoff logs.
---

# AI Agent Portable Project Pattern

Use this workflow before editing, cleaning, packaging, or handing off a browser automation project.

## Root Discipline

- Identify the active project root first. Do not write into old renamed roots, parent folders, or unrelated task folders.
- Keep task-local config beside the executable task file. Prefer `config.json` in the same folder as the task entrypoint.
- Put generated user outputs under one selected output container, for example `VBSTC_PORTAL`, so Excel, run logs, and yearly download folders are siblings.
- Treat credentials, runtime output, checkpoints, logs, and browser state as runtime data, not source code.

## Backup Rule

- Back up before changing core scrape, login, download, Excel, reset, setup, package, or browser behavior.
- Use one canonical backup root per domain, for example `backup/VAN_BAN_DEN` for incoming documents and `backup/VAN_BAN_DI` for outgoing documents.
- Backup names must be concise and sortable: `dd.MM.yy.HHmm.version.short_content`.
- Maintain one `BACKUP_LOG.md` per backup root. Each entry should record only version, time, reason, and the key technical risk fixed.
- Do not create loose folders named `backups`, `back up ...`, or root-level backup files.
- If mirroring backups into a user project is optional, default to mirror on Enter, close, or timeout. Only explicit `No/Khong` skips the second backup.

## Safe Cleanup

- Clean only generated artifacts: caches, old portable zips, empty temp folders, smoke outputs, stale runtime downloads, generated Excel/log output, and checkpoints when reset is requested.
- Never delete source code, local config, docs, backup logs, or core browser/session logic during cleanup.
- Before deleting recursively, resolve and inspect the absolute target path. Confirm it stays inside the intended project or output root.
- Keep exactly one current portable package when the user asks for a final package. Remove older package artifacts to avoid user confusion.
- Preserve concise technical logs even if old backup folders are removed.

## Portable Packaging

- Each task owns its own `.venv`; never rely on a global Python environment.
- Setup scripts should create/repair `.venv`, install `requirements.txt`, and install/verify Playwright Chromium.
- Prefer local Playwright browser binaries in `.ms-playwright` for offline or semi-portable runs.
- Include setup wrappers, requirements, docs, local config template, dependency doctor, browser-install checks, and the task entrypoint.
- Keep packages lean: exclude caches, `__pycache__`, `.ruff_cache`, old outputs, old zips, verbose logs, and unrelated backups.
- For cross-platform projects, provide setup entrypoints for Windows and POSIX, but keep one canonical packaging script.

## Browser Automation Pattern

- When the user asks which skills fit this web task, first reference `openai/skills` as the catalog, then map the recommendation to the actual portal surface.
- For this STC family of legacy admin portals, the default shortlist is `playwright`, `playwright-interactive`, `screenshot`, and a Chrome/profile-aware browser skill. Add `openai-docs` only for OpenAI-specific documentation or API work.
- Save browser context state per portal/browser to reuse cookies and localStorage when safe.
- Use `ignore_https_errors=True` and Chromium certificate-ignore flags for internal portals with self-signed certificates.
- Block nonessential resources such as images, media, fonts, and stylesheets only when it does not break row identification or download buttons.
- Keep observable logs for login, scrape totals, row lookup method, download method, retries, quarantine, and final counts.
- Prefer stable data keys over visual position. Never infer business fields like `So den` from row number/STT.

## Excel Preservation Pattern

- Detect the real header row before writing; user summary rows may exist above it.
- Write only known mapped columns and append missing mapped columns deliberately.
- Preserve user-created sheets, notes, rows, widths, highlights, filters, and custom formatting.
- Refresh generated report sheets if they are owned by the bot; do not refresh user-owned sheets.
- Skip exact duplicates by the agreed business key. Group and highlight partial duplicates without deleting user rows.

## Validation Checklist

- Run static checks before packaging, usually `ruff check` and `python -m py_compile` for Python projects.
- Run dependency/setup verification on the current PC before promising portability.
- Verify the portable zip contains the task entrypoint, local config/template, setup scripts, docs, requirements, and browser/dependency assets when available.
- After packaging, clean transient check caches and confirm the package folder contains only the current final zip.

## Handoff Notes

- Keep handoff and backup logs prompt-optimized: short, technical, and specific to the browser/project issue.
- Record the current stable version, active root, output root contract, config file, setup command, package path, and known risks.
- Prefer one canonical `AGENT.md` plus this `SKILL.md`; avoid sprawling docs unless a reference file is truly needed.
