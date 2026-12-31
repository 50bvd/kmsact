# Contributing to KMS Activator

Thanks for your interest! Bug reports, translations and code are all welcome.

This tool is intended for **legitimate volume activation** against a KMS host you are
authorized to use. Please do not open issues or pull requests asking for help with piracy
or with evading antivirus / SmartScreen detection.

## Project layout

| Path | Purpose |
|------|---------|
| `app/App.xaml` | Application entry point |
| `app/MainWindow.xaml` (+ `.cs`) | Main window and UI wiring |
| `app/SettingsWindow.xaml`, `EditionWindow.xaml`, `OfficeInstallWindow.xaml` | Dialogs |
| `app/Services/` | Activation, Office install, edition change, updater, i18n, theme, logging |
| `app/KmsActivator.csproj` | Project (net48, single native EXE) |
| `locales/*.json` | Translations (en, fr, de, es, it), embedded into the EXE |

## Branches

| Branch | Role |
|--------|------|
| `main` | Stable releases only. Never commit directly. |
| `develop` | Pre-production. Every pull request targets this branch. |
| `feature/<name>`, `fix/<name>`, `docs/<name>` | Your work, created from `develop`. |
| `hotfix/<name>` | Urgent fix for a released version, created from `main` and merged into `main` **and** `develop`. |

## Workflow

1. Fork the repository (or create a branch if you are a maintainer).
2. Create your branch from `develop`:
   ```bash
   git checkout develop && git pull
   git checkout -b feature/my-feature
   ```
3. Make your change, then build it on Windows (.NET SDK 8.0+; the app targets .NET Framework 4.8,
   preinstalled on Windows) and try the app:
   ```powershell
   dotnet build app/KmsActivator.csproj -c Release   # -> app/bin/Release/net48/KMS_Activator.exe
   dotnet run --project tests/SmokeTest/SmokeTest.csproj -c Release
   ```
4. Open a pull request **against `develop`** and fill in the template.
5. CI must be green and the maintainer must approve before merging.

## Coding style

- Follow the existing style and the rules in [.editorconfig](.editorconfig).
- Keep methods small and add short comments for non-obvious logic.
- Any new user-facing string must be added to **all** `locales/*.json` (English
  is the fallback).

## Commit messages

Use [Conventional Commits](https://www.conventionalcommits.org/):

```
feat: add an edition to the edition changer
fix: keep the custom KMS server after an upgrade
docs: explain the auto-renewal task
```

Types: `feat`, `fix`, `perf`, `refactor`, `docs`, `test`, `chore`, `ci`, `i18n`.

## Releases (maintainer)

See the [developer guide](docs/DEVELOPER_GUIDE.md#release-process). Release builds are signed,
see [CODE_SIGNING.md](CODE_SIGNING.md).

## Code of conduct

By participating you agree to follow the [Code of Conduct](CODE_OF_CONDUCT.md).
