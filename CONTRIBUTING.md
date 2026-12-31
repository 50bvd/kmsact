# Contributing to KMS Activator

Thanks for taking the time to contribute! This project is a native
**C# / .NET Framework 4.8 WPF** GUI for activating Windows and Office against a
**KMS host you control**.

## Ground rules

- Be respectful — see [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md).
- This tool is intended for **legitimate volume-activation** against a KMS host
  you are authorized to use. Please do not open issues/PRs asking for help with
  piracy or with evading antivirus/SmartScreen detection.
- Report security issues privately — see [SECURITY.md](SECURITY.md).

## Project layout

| Path | Purpose |
|------|---------|
| `app/App.xaml` | Application entry point |
| `app/MainWindow.xaml` (+ `.cs`) | Main window and UI wiring |
| `app/SettingsWindow.xaml`, `EditionWindow.xaml`, `OfficeInstallWindow.xaml` | Dialogs |
| `app/Services/` | Activation, Office install, edition change, updater, i18n, theme, logging |
| `app/KmsActivator.csproj` | Project (net48, single native EXE) |
| `locales/*.json` | Translations (en, fr, de, es, it), embedded into the EXE |

## Branch & PR flow

- `main` — released code. `dev` — integration branch.
- Branch from `dev`, keep changes focused, open a PR into `dev`.
- Describe **what** changed and **why**; link any related issue.
- Make sure the build works (`dotnet build app/KmsActivator.csproj -c Release`) before requesting review.

## Coding style

- Follow the existing style and the rules in [.editorconfig](.editorconfig).
- Keep methods small and add short comments for non-obvious logic.
- Any new user-facing string must be added to **all** `locales/*.json` (English
  is the fallback).

## Building locally (Windows)

```powershell
# Requires the .NET SDK 8.0+ (the app targets .NET Framework 4.8, preinstalled on Windows)
dotnet build app/KmsActivator.csproj -c Release   # -> app/bin/Release/net48/KMS_Activator.exe
```

The release build additionally signs the executable; see
[CODE_SIGNING.md](CODE_SIGNING.md).
