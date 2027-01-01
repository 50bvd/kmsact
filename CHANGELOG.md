# Changelog

## Version 4.2.0

### ✨ New: activate without KMS
- **License status**: type (KMS, MAK, OEM, retail, digital), validity, key ending
  and KMS host of Windows and every Office product.
- **Original license**: puts back what the PC already owns - the Windows key the
  manufacturer stored in the BIOS/UEFI, the key Windows kept, or the digital
  license Microsoft has on record (the previous key is restored if there is none).
- **Activation tools**: activate by phone, test the KMS server, remove the KMS
  configuration, repair activation, open the Windows activation settings.
- **License report**: export the license status to a text file.
- **Enter a key**: installs and activates a retail, OEM or MAK key for Windows or
  Office. Keys are never written to the console or to a command line.

## Version 4.1.0

### ✨ Changes
- Redesigned main window: sidebar, large activation buttons, system info tiles,
  terminal-style console, and a progress indicator while a task runs.
- Settings, edition, Office and message windows now follow the app's light/dark
  theme, and size themselves to their content (the Project checkbox was cut off).
- French texts have their accents.
- The 50bvd owls are back in the console.
- Office: the app now installs **and** activates Office LTSC 2024 only. It
  installed 2024 but activated it with the Office 2021 key. Visio and Project
  2024 get their own keys.

## Version 4.0.1

### 🔒 Security
- The auto-renewal task created by 4.0.0 ran, as SYSTEM, a script stored in
  `C:\ProgramData\KMSActivator`, which a standard user could take over to gain
  SYSTEM rights. The command now lives in the task itself. An affected task is
  detected and replaced when 4.0.1 starts.

### 🐛 Fixes
- Success is only reported when Windows or Office is actually licensed; failures
  (including after an edition change) now show an error.
- A custom KMS server saved by 3.x is kept after upgrading (4.0.0 ignored it).
- Accented characters display correctly in the console.
- A failed Office uninstall no longer continues with the installation, and
  installer errors are reported.

### Repository
- CI now runs the app's window, command runner and renewal task on Windows.

## Version 4.0.0

### 🚀 Native rewrite
- **BREAKING/MAJOR**: the app is now a native **C# / .NET Framework 4.8 WPF**
  application. PowerShell is no longer used at runtime; the app ships as a single
  native EXE (no payload extraction, no launcher).
- Fixes the PowerShell taskbar icon and removes the runtime dependency on a
  PowerShell execution policy.
- Responsive UI: real asynchronous process handling replaces the `DoEvents` pump.

### Ported (full feature parity)
- Activate Windows / Activate Office (ospp.vbs disk detection + retry)
- Uninstall product keys, schedule auto-renewal (schtasks)
- Change edition + Home/Core → Pro upgrade (changepk)
- Install Office via the Office Deployment Tool (component picker)
- Update checker (GitHub Releases) + silent startup check
- i18n (5 embedded locales), light/dark theme, persisted settings
- Real-time console, system info, EXE metadata + icon + admin manifest

### Repository
- Removed the legacy PowerShell sources, build scripts and launcher.
- CI now builds the C# project (`dotnet`); the release workflow builds, signs and
  publishes the native EXE.

## Version 3.5.0 - 2025-12-28

### 🎨 Complete UI Overhaul
- **NEW**: Modern WPF interface with beautiful design
- **NEW**: Dark/Light theme support with automatic detection
- **NEW**: Responsive layout with proper window sizing
- **NEW**: Custom styled buttons with hover effects and animations
- **NEW**: Professional message boxes (no more ugly Windows native dialogs)
- **NEW**: Settings window with icon and proper theming

### 🌍 Full Internationalization (i18n)
- **NEW**: 5 languages supported: English, French, Spanish, German, Italian
- **NEW**: JSON-based translation system
- **NEW**: Automatic language detection from Windows
- **NEW**: Easy to add more languages

### 🏗️ Complete Architecture Refactor
- **NEW**: Modular structure with separate modules:
  - ActivationCore.ps1 - Windows/Office activation logic
  - EditionChanger.ps1 - Edition changing with WPF interface
  - MessageBoxHelper.ps1 - Styled WPF message boxes
  - OfficeInstaller.ps1 - Office installation with component selection
  - UIHelper.ps1 - Logging and UI utilities
- **NEW**: Resources folder for configurations and themes
- **NEW**: Separate UI folder for XAML definitions
- **NEW**: Better error handling and real-time logging

### 🔧 Edition Changer Improvements
- **NEW**: Beautiful WPF interface with colored edition cards (Pro/Education/Enterprise)
- **NEW**: Automatic Core/Home detection with upgrade prompt
- **NEW**: Upgrade Core/Home to Pro using changepk.exe
- **NEW**: Service configuration (License Manager, Windows Update)
- **NEW**: Proper icons and theming
- **NEW**: Fully translated interface

### 📦 Office Installer Enhancements
- **NEW**: Modern WPF interface with checkboxes
- **NEW**: Component selection (Word, Excel, PowerPoint, Outlook, Access, Visio, Publisher, OneNote)
- **NEW**: Custom icons for each component (36px)
- **NEW**: Existing Office detection and uninstall prompt
- **NEW**: Auto-activation after installation
- **NEW**: Fully translated

### ⚙️ Settings Window
- **NEW**: Dedicated settings window with WPF styling
- **NEW**: Language selector (5 languages)
- **NEW**: Theme selector (Light/Dark)
- **NEW**: KMS Server configuration
- **NEW**: Save/Cancel buttons with proper order
- **NEW**: key.ico icon in window

### 🛠️ Technical Improvements
- **IMPROVED**: Real-time command output with UTF-8 encoding
- **IMPROVED**: Better process handling with exit codes
- **IMPROVED**: Responsive UI during long operations
- **IMPROVED**: Proper file paths and resource management
- **NEW**: GitHub Actions workflow for automatic builds
- **NEW**: Professional README with documentation
- **NEW**: Proper .gitignore
- **NEW**: Build directory with RELEASE_INFO.txt

### 🐛 Bug Fixes
- **FIXED**: MessageBox placeholders showing {0} instead of actual values
- **FIXED**: Settings button not working
- **FIXED**: Console not showing real-time output
- **FIXED**: Encoding issues with emojis
- **FIXED**: Double Get-String calls
- **FIXED**: All MessageBox now use WPF instead of native Windows dialogs
- **FIXED**: Edition changer format strings
- **FIXED**: Module loading issues

### 🗑️ Code Cleanup
- **REMOVED**: All temporary fix scripts
- **REMOVED**: Hardcoded text (100% translated)
- **REMOVED**: Unused functions
- **REMOVED**: Legacy code
- **CLEANED**: Proper UTF-8 encoding everywhere
- **CLEANED**: Consistent code style

### 📚 Documentation
- **NEW**: Professional README.md with features, usage, installation
- **NEW**: CHANGELOG.md (this file)
- **NEW**: Inline code comments
- **NEW**: Developer documentation

### 🚀 Build & Deployment
- **NEW**: GitHub Actions workflow for automatic releases
- **NEW**: Automatic .exe build on tag push
- **NEW**: Release artifacts (exe + info)
- **NEW**: Proper versioning

---

## Migration from v2.0

**Breaking Changes:**
- Complete rewrite - not compatible with v2.0 config
- New module structure
- New file organization

**What's Changed:**
- v2.0 was a single PowerShell script
- v3.5 is a full modular application with WPF UI
- v2.0 had basic CLI interface
- v3.5 has beautiful graphical interface with dark theme

**Upgrade Steps:**
1. Download v3.5 from Releases
2. Run as Administrator
3. All your settings will be fresh (no migration needed)

---

## Credits

- **Original v1.0-2.0**: Basic CLI activation script
- **v3.5 Complete Refactor**: Modern WPF application with full i18n
- **Developer**: 50bvd

---

**Full Changelog**: https://github.com/50bvd/kmsact/compare/2.0...v3.5.0
