# Developer Guide

Technical documentation for MS KMS Activator (native build, v4.0.0+)

## Architecture

### Tech Stack
- **C# / .NET Framework 4.8** — application logic
- **WPF** — user interface (XAML)
- **JSON** — localization files (`locales/*.json`), embedded into the EXE
- Single native executable, no runtime download (net48 is preinstalled on Windows 10/11)

### Project Structure

```
kmsact/
├── app/
│   ├── KmsActivator.csproj        # Project (net48, WPF, single native EXE)
│   ├── app.manifest               # requireAdministrator + per-monitor DPI
│   ├── App.xaml / App.xaml.cs      # Application entry point
│   ├── MainWindow.xaml (+ .cs)     # Main window + UI wiring
│   ├── SettingsWindow.xaml (+ .cs) # Settings (language / theme / KMS server)
│   ├── EditionWindow.xaml (+ .cs)  # Edition picker
│   ├── OfficeInstallWindow.xaml    # Office component picker
│   └── Services/
│       ├── AppConfig.cs            # Version, repo, KMS server, edition/Office keys
│       ├── Localization.cs         # i18n (loads embedded locales, English fallback)
│       ├── ThemeManager.cs         # Light/dark palette swap
│       ├── Logger.cs               # Console output + status (UI-thread safe)
│       ├── SystemInfo.cs           # Windows edition/build/arch detection
│       ├── CommandRunner.cs        # Async cscript/schtasks runner (live output)
│       ├── ActivationService.cs    # Activate Windows/Office, uninstall, schedule
│       ├── EditionService.cs       # Edition change + Core/Home -> Pro (changepk)
│       ├── OfficeInstallService.cs # Office install/uninstall via ODT
│       ├── UpdateChecker.cs        # GitHub Releases update check
│       ├── AppSettings.cs          # Persisted settings (%APPDATA%\KMSActivator)
│       └── Dialogs.cs              # Localized message boxes
├── locales/                        # JSON translations (en, fr, de, es, it)
└── icon.ico                        # Application icon
```

## Building

### Local build

```powershell
# Requires the .NET SDK 8.0+ (the app targets .NET Framework 4.8)
dotnet build app/KmsActivator.csproj -c Release
# Output: app/bin/Release/net48/KMS_Activator.exe
```

### CI / CD

- `.github/workflows/dotnet.yml` — builds the app on every push/PR to `main`/`develop`
  and uploads a preview EXE artifact.
- `.github/workflows/build-release.yml` — on a `v*` tag or manual dispatch: builds,
  signs (self-signed, SignPath-gated), writes `RELEASE_INFO.txt` (SHA256) and
  publishes the GitHub release.

## Development

### Adding a new language

1. Create `locales/xx.json` mirroring `en.json` (English is the fallback):
```json
{
  "name": "LanguageName",
  "activateWindows": "Translation...",
  "...": "..."
}
```
2. That's it — `app/KmsActivator.csproj` embeds `locales/*.json` automatically and
   `Localization` loads every embedded locale at startup. The Settings dropdown is
   populated from the available locales.

### Code style

**C#**:
- PascalCase for classes/methods, camelCase for locals, `_camelCase` for fields
- Keep services UI-agnostic; marshal UI updates through `Logger`/the Dispatcher

**XAML**:
- Element names: PascalCase
- Themed brushes via `{DynamicResource App*Brush}` (swapped by `ThemeManager`)

## Testing

CI validates a full `dotnet build` (compiles all XAML + C#). Manual checklist on a
real Windows machine:
- [ ] Windows activation
- [ ] Office activation
- [ ] Edition change / Core→Pro upgrade
- [ ] Office installation (ODT)
- [ ] Language switching
- [ ] Theme switching
- [ ] Settings persistence
- [ ] Update check

## Release process

1. Bump the version in `app/KmsActivator.csproj` (`Version`/`AssemblyVersion`/`FileVersion`)
   and `app/Services/AppConfig.cs` (`AppVersion`).
2. Update `CHANGELOG.md`.
3. Merge to `main`, then run **Actions → Build Release** (workflow_dispatch) with the
   version, or push a `v<version>` tag. The workflow builds, signs and publishes the
   release (and creates the tag when dispatched).

**Questions?** [Open an issue](https://github.com/50bvd/kmsact/issues)
