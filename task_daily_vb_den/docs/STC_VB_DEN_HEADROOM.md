# Headroom Integration

This project now includes optional integration hooks for [`chopratejas/headroom`](https://github.com/chopratejas/headroom).

Headroom is not part of the core scrape/download runtime. It is an optional local tool for AI/agent workflows such as:

- compressing logs and tool output before they reach an LLM
- running a local Headroom proxy
- installing a shared local context-compression layer for Codex, Claude, or similar tools

## What was integrated

- `headroom_core.py`
- `requirements-headroom.txt`
- `setup.bat headroom-context`
- `setup.bat headroom-setup`
- `setup.bat headroom-check`
- `setup.bat headroom-proxy --port 8787`

## Usage

### Install or repair Headroom

```bat
setup.bat headroom-setup
```

or:

```bat
setup.bat headroom-context --preset small
```

### Check whether Headroom is installed correctly

```bat
setup.bat headroom-check
```

### Build compact context pack

This is the local "Headroom core" for reducing token waste in this project.

```bat
setup.bat headroom-context
```

Budget presets:

```bat
setup.bat headroom-context --preset small
setup.bat headroom-context --preset medium
setup.bat headroom-context --preset large
```

Outputs:

- `.headroom/project_context.json`
- `.headroom/project_context.md`
- `HANDOFF_LATEST.md` refreshed to point AI/agent work at the compact context first

These files keep only the important snapshot:

- checkpoint summary
- current progress summary
- compact telemetry summary
- sampled runtime rules
- sampled agent rules
- filtered runtime log tail

### Start local proxy

```bat
setup.bat headroom-proxy --port 8787
```

## Notes

- Headroom uses the local project `.venv`.
- This integration is optional and should not affect the production VB Den scraper path.
- Default policy in this project: AI/agent work should start from `.headroom/project_context.md` and `HANDOFF_LATEST.md`, not from the full repo or full runtime log.
- Only re-read raw files, full logs, or the repo from scratch when the user explicitly requests it or the compact context is not enough for a safe answer.
- If the machine has no internet access, `headroom-setup` will not be able to download the package from PyPI.
- Upstream install reference from the Headroom README:
  - `pip install "headroom-ai[all]"`
  - `headroom proxy --port 8787`

## Upstream

- Repo: [chopratejas/headroom](https://github.com/chopratejas/headroom)
- Docs: [headroom-docs.vercel.app](https://headroom-docs.vercel.app/)
