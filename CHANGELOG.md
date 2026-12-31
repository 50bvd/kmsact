# Changelog

All notable changes to this project are documented here.
The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and the project uses [Semantic Versioning](https://semver.org/).

## [Unreleased]

## [4.0.1] - 2026-12-31

### Security
- The auto-renewal task created by 4.0.0 ran, as SYSTEM, a script stored in
  `C:\ProgramData\KMSActivator`, which a standard user could take over to gain
  SYSTEM rights. The command now lives in the task itself. An affected task is
  detected and replaced when 4.0.1 starts.

### Fixed
- Success is only reported when Windows or Office is actually licensed; failures
  (including after an edition change) now show an error.
- A custom KMS server saved by 3.x is kept after upgrading (4.0.0 ignored it).
- Accented characters display correctly in the console.
- A failed Office uninstall no longer continues with the installation, and
  installer errors are reported.

### Changed
- CI now runs the app's window, command runner and renewal task on Windows.

## [4.0.0] - 2026-12-31

### Changed
- **Breaking**: the app is now a native **C# / .NET Framework 4.8 WPF**
  application. PowerShell is no longer used at runtime; the app ships as a single
  native EXE (no payload extraction, no launcher).
- Fixes the PowerShell taskbar icon and removes the runtime dependency on a
  PowerShell execution policy.
- Responsive UI: real asynchronous process handling replaces the `DoEvents` pump.

Ported from 3.x, with full feature parity:

- Activate Windows / Activate Office (ospp.vbs disk detection + retry)
- Uninstall product keys, schedule auto-renewal (schtasks)
- Change edition + Home/Core → Pro upgrade (changepk)
- Install Office via the Office Deployment Tool (component picker)
- Update checker (GitHub Releases) + silent startup check
- i18n (5 embedded locales), light/dark theme, persisted settings
- Real-time console, system info, EXE metadata + icon + admin manifest

Repository:

- CI now builds the C# project (`dotnet`); the release workflow builds, signs and
  publishes the native EXE.

### Removed
- Legacy PowerShell sources, build scripts and launcher.

## [3.6.0] - 2026-09-27

### Added
- Update checker, and a verbose console.
- Version metadata in the EXE, and optional SignPath signing.

### Changed
- Refreshed interface.
- The taskbar shows the app icon instead of the PowerShell one.

### Fixed
- Office activation.
- The console stayed empty: log lines are now written synchronously.
- Blurry taskbar icon.

## [3.5.0] - 2025-12-28

Complete rewrite as a modular application with a WPF interface. It is not compatible with the configuration of 2.0: download 3.5.0, run it as administrator and set your preferences again.

### Added
- Modern WPF interface with beautiful design
- Dark/Light theme support with automatic detection
- Responsive layout with proper window sizing
- Custom styled buttons with hover effects and animations
- Professional message boxes (no more ugly Windows native dialogs)
- Settings window with icon and proper theming
- 5 languages supported: English, French, Spanish, German, Italian
- JSON-based translation system
- Automatic language detection from Windows
- Easy to add more languages
- Modular structure with separate modules:
  - ActivationCore.ps1 - Windows/Office activation logic
  - EditionChanger.ps1 - Edition changing with WPF interface
  - MessageBoxHelper.ps1 - Styled WPF message boxes
  - OfficeInstaller.ps1 - Office installation with component selection
  - UIHelper.ps1 - Logging and UI utilities
- Resources folder for configurations and themes
- Separate UI folder for XAML definitions
- Better error handling and real-time logging
- Beautiful WPF interface with colored edition cards (Pro/Education/Enterprise)
- Automatic Core/Home detection with upgrade prompt
- Upgrade Core/Home to Pro using changepk.exe
- Service configuration (License Manager, Windows Update)
- Proper icons and theming
- Fully translated interface
- Modern WPF interface with checkboxes
- Component selection (Word, Excel, PowerPoint, Outlook, Access, Visio, Publisher, OneNote)
- Custom icons for each component (36px)
- Existing Office detection and uninstall prompt
- Auto-activation after installation
- Fully translated
- Dedicated settings window with WPF styling
- Language selector (5 languages)
- Theme selector (Light/Dark)
- KMS Server configuration
- Save/Cancel buttons with proper order
- key.ico icon in window
- GitHub Actions workflow for automatic builds
- Professional README with documentation
- Proper .gitignore
- Build directory with RELEASE_INFO.txt
- Professional README.md with features, usage, installation
- CHANGELOG.md (this file)
- Inline code comments
- Developer documentation
- GitHub Actions workflow for automatic releases
- Automatic .exe build on tag push
- Release artifacts (exe + info)
- Proper versioning

### Changed
- Real-time command output with UTF-8 encoding
- Better process handling with exit codes
- Responsive UI during long operations
- Proper file paths and resource management
- Proper UTF-8 encoding everywhere
- Consistent code style

### Removed
- All temporary fix scripts
- Hardcoded text (100% translated)
- Unused functions
- Legacy code

### Fixed
- MessageBox placeholders showing {0} instead of actual values
- Settings button not working
- Console not showing real-time output
- Encoding issues with emojis
- Double Get-String calls
- All MessageBox now use WPF instead of native Windows dialogs
- Edition changer format strings
- Module loading issues

## [2.0] - 2025-02-28

Single PowerShell script with an interactive menu. See the [release notes](https://github.com/50bvd/kmsact/releases/tag/2.0).

## [1.1] - 2023-04-10

### Added
- The script sets its own execution policy at startup.
- Function to rearm the Office GVLK key.

## [1.0] - 2023-01-10

First release: activation script.

[Unreleased]: https://github.com/50bvd/kmsact/compare/v4.0.1...develop
[4.0.1]: https://github.com/50bvd/kmsact/compare/v4.0.0...v4.0.1
[4.0.0]: https://github.com/50bvd/kmsact/compare/v3.6.0...v4.0.0
[3.6.0]: https://github.com/50bvd/kmsact/compare/v3.5.0...v3.6.0
[3.5.0]: https://github.com/50bvd/kmsact/compare/2.0...v3.5.0
[2.0]: https://github.com/50bvd/kmsact/releases/tag/2.0
[1.1]: https://github.com/50bvd/kmsact/releases/tag/1.1
[1.0]: https://github.com/50bvd/kmsact/releases/tag/Release
