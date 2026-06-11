# Public Scrub Checklist

Use this checklist before pushing this repo to GitHub or sharing a zip outside the team.

## 1. Secrets

- Delete or keep ignored local secret file:
  - `config.secrets.json`
- Confirm shared config is clean:
  - `config.json`
  - `config.template.json`
  - `config.secrets.template.json`
- Search for accidental secrets in source/docs/backups:
  - usernames
  - passwords
  - API keys
  - access tokens
  - session cookies

Suggested local search:

```powershell
rg -n "password|passwd|token|api[_-]?key|secret|username" . -S
```

## 2. Generated Local State

These should stay out of Git and are already in `.gitignore`:

- `.venv/`
- `.ms-playwright/`
- `.browser_state/`
- `.tmp/`
- `.checkpoint_shadow/`
- `runtime/`
- `processed/`
- `logs/`
- `stable_point/`
- `checkpoint_vb_di.json`
- `checkpoint_vb_di.json.bak`

## 3. Excel / Scrape Outputs

- Confirm no real exported workbook is staged for commit.
- Confirm no portal-derived CSV/XLSX/TXT output is left outside ignored folders.

Suggested local search:

```powershell
Get-ChildItem -Recurse -Include *.xlsx,*.xls,*.csv,*.txt
```

## 4. Backups

Review `backup/VAN_BAN_DI/` carefully before publishing.

What to check:

- old config snapshots
- code backups that may embed local paths
- old docs that may mention real operator usernames
- manual snapshots if they contain real exported data

By default, only `backup/VAN_BAN_DI/manual_snapshots/` is ignored automatically.

## 5. Docs / Handoff

Review:

- `docs/`
- `AGENT.md`
- `PUBLIC_SCRUB_CHECKLIST.md`

Remove or redact:

- real usernames
- machine-local absolute paths if they should not be public
- internal-only operational notes

## 6. Git Sanity Check

Before publish, run:

```powershell
git status --short
```

Then verify:

- no secret files are staged
- no generated outputs are staged
- only source/docs you actually want to publish are staged

## 7. If A File Was Already Tracked Once

`.gitignore` does not untrack an already committed file.

If needed:

```powershell
git rm --cached <path>
```

Then commit again.

## 8. Publish Decision

Safe default:

1. keep `config.secrets.template.json`
2. delete `config.secrets.json`
3. review `backup/VAN_BAN_DI/`
4. run the search commands above
5. check `git status --short`
6. push
