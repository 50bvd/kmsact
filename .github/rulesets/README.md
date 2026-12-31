# Branch rulesets

Versioned copies of this repository's branch protection, so it is documented and
easy to re-apply.

- `main.json` — protects the default branch: no deletion, no force-push, requires a
  pull request (0 approvals — solo friendly) and green CI checks. Repository
  admins can bypass.
- `develop.json` — lighter: no deletion, no force-push.

## Apply them (choose one)

### A. Import in the UI (easiest)

**Settings → Rules → Rulesets → New ruleset → Import a ruleset**, then select the
JSON file. Repeat for each file. Review and **Save**.

### B. GitHub CLI

```bash
gh api --method POST repos/50bvd/kmsact/rulesets --input .github/rulesets/main.json
gh api --method POST repos/50bvd/kmsact/rulesets --input .github/rulesets/develop.json
```

## Note on required checks

`main.json` requires these checks from `.github/workflows/`: `Build WPF (net48)`.
If a job name changes, update the matching `context` value (or pick it from the
dropdown when importing) so pull requests are not blocked waiting on a
non-existent check.
