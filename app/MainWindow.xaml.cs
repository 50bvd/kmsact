using System;
using System.Diagnostics;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using KmsActivator.Services;
using Localization = KmsActivator.Services.Localization;

namespace KmsActivator
{
    public partial class MainWindow : Window
    {
        private Logger _log;
        private AppSettings _settings;
        private Button[] _actionButtons;
        private readonly Brush _readyDot;

        public MainWindow()
        {
            _settings = AppSettings.Load();
            ThemeManager.Apply(_settings.Theme);
            InitializeComponent();
            ThemeManager.StyleTitleBar(this);
            _readyDot = StatusDot.Fill;

            Localization.CurrentLanguage = _settings.Language;
            AppConfig.KmsServer = _settings.KmsServer;

            _log = new Logger(LogTextBox, StatusText);

            _actionButtons = new[]
            {
                ActivateWindowsBtn, ActivateOfficeBtn, ChangeEditionBtn, InstallOfficeBtn,
                ScheduleTaskBtn, UninstallKeysBtn, ClearLogBtn, CheckUpdateBtn,
                LicenseStatusBtn, PcKeyBtn, EnterKeyBtn
            };

            WireEvents();
            Loaded += OnLoaded;
        }

        private void OnLoaded(object sender, RoutedEventArgs e)
        {
            ApplyTexts();
            PopulateSystemInfo();
            PrintBanner();
            _ = ActivationService.RepairInsecureRenewalTaskAsync(_log);
            _ = CheckForUpdatesAsync(silent: true);
        }

        private void ApplyTexts()
        {
            VersionBadge.Text = "v" + AppConfig.AppVersion;
            SystemInfoText.Text = Localization.Get("systemInfo");
            QuickActionsText.Text = Localization.Get("quickActions");
            ToolsText.Text = Localization.Get("tools");
            ConsoleOutputText.Text = Localization.Get("consoleOutput");
            StatusText.Text = Localization.Get("ready");

            ActivateWindowsText.Text = Localization.Get("activateWindows");
            ActivateOfficeText.Text = Localization.Get("activateOffice");
            ChangeEditionText.Text = Localization.Get("changeEdition");
            InstallOfficeText.Text = Localization.Get("installOffice");
            ScheduleTaskText.Text = Localization.Get("scheduleTasks");
            UninstallKeysText.Text = Localization.Get("uninstallKeys");
            ClearLogText.Text = Localization.Get("clearLog");
            CheckUpdateText.Text = Localization.Get("checkUpdate");

            LicensesText.Text = Localization.Get("licenses");
            LicenseStatusText.Text = Localization.Get("licenseStatus");
            PcKeyText.Text = Localization.Get("pcKey");
            EnterKeyText.Text = Localization.Get("enterKey");
            SettingsText.Text = Localization.Get("settings");
        }

        private void PopulateSystemInfo()
        {
            var info = SystemInfo.Get();
            VersionLabel.Text = info.Family;
            ActivateWindowsSub.Text = "KMS - " + info.Family + " " + info.EditionId;
            EditionLabel.Text = info.EditionId;
            BuildLabel.Text = info.CurrentBuild + (string.IsNullOrEmpty(info.Ubr) ? "" : "." + info.Ubr);
            ArchLabel.Text = info.Architecture;
        }

        private const string AsciiArt =
@"  ___                       ___
 (o o)                     (o o)
(  V  ) MS KMS Activation (  V  )
--m-m-----------------------m-m--
    https://github.com/50bvd";

        private void PrintBanner()
        {
            _log.LogRaw(AsciiArt.Replace("\r\n", "\n"));
            var info = SystemInfo.Get();
            _log.LogHeader(Localization.Get("started"));
            _log.LogStep("System: " + info.Family + " " + info.EditionId, "INFO");
            _log.LogStep("Build: " + info.CurrentBuild + "." + info.Ubr, "INFO");
            _log.LogStep("Architecture: " + info.Architecture, "INFO");
            _log.LogStep(Localization.Get("ready"), "SUCCESS");
        }

        private void WireEvents()
        {
            ActivateWindowsBtn.Click += async (s, e) => await RunAction(() => ActivationService.ActivateWindowsAsync(_log));
            ActivateOfficeBtn.Click += async (s, e) => await RunAction(() => ActivationService.ActivateOfficeAsync(_log));
            UninstallKeysBtn.Click += async (s, e) =>
            {
                if (Dialogs.Confirm(Localization.Get("uninstallKeysConfirm")))
                    await RunAction(() => ActivationService.UninstallKeysAsync(_log));
            };
            ScheduleTaskBtn.Click += async (s, e) => await RunAction(() => ActivationService.ScheduleRenewalAsync(_log));
            CheckUpdateBtn.Click += async (s, e) => await RunAction(() => CheckForUpdatesAsync(silent: false));

            ClearLogBtn.Click += (s, e) =>
            {
                _log.Clear();
                _log.LogRaw(AsciiArt.Replace("\r\n", "\n"));
                _log.LogHeader(Localization.Get("logCleared"));
                _log.LogStep(Localization.Get("ready"), "SUCCESS");
            };

            SettingsBtn.Click += (s, e) => OpenSettings();

            ChangeEditionBtn.Click += async (s, e) => await RunAction(ChangeEditionFlow);
            LicenseStatusBtn.Click += async (s, e) => await RunAction(ShowLicensesFlow);
            PcKeyBtn.Click += async (s, e) => await RunAction(PcKeyFlow);
            EnterKeyBtn.Click += async (s, e) => await RunAction(EnterKeyFlow);
            InstallOfficeBtn.Click += async (s, e) => await RunAction(InstallOfficeFlow);
        }

        private async Task ShowLicensesFlow()
        {
            _log.LogStep("Reading licenses...", "INFO");
            var products = await Task.Run(() => LicenseStatus.GetProducts());
            new LicenseWindow(products) { Owner = this }.ShowDialog();
        }

        private async Task PcKeyFlow()
        {
            _log.LogStep("Looking for a Windows key in the PC firmware...", "INFO");
            var description = "";
            var key = await Task.Run(() => ProductKeyService.ReadFirmwareKey(out description));
            if (key == null)
            {
                _log.LogStep("No key found in the firmware", "WARNING");
                Dialogs.Info(Localization.Get("pcKeyNotFound"));
                return;
            }

            _log.LogStep("Key found, ending in " + key.Substring(key.Length - 5) + " " + description, "SUCCESS");
            if (Dialogs.Confirm(Localization.Get("pcKeyFound", key, description), "pcKey"))
                await ProductKeyService.InstallAndActivateAsync(_log, key);
        }

        private async Task EnterKeyFlow()
        {
            var dlg = new KeyWindow { Owner = this };
            if (dlg.ShowDialog() == true)
                await ProductKeyService.InstallAndActivateAsync(_log, dlg.ProductKey);
        }

        private async Task ChangeEditionFlow()
        {
            var info = SystemInfo.Get();
            var isCore = info.EditionId.IndexOf("Core", StringComparison.OrdinalIgnoreCase) >= 0
                      || info.EditionId.IndexOf("Home", StringComparison.OrdinalIgnoreCase) >= 0;

            if (isCore)
            {
                _log.LogStep("Detected Core/Home edition: " + info.EditionId, "WARNING");
                if (Dialogs.Confirm(Localization.Get("coreHomeDetected")))
                    await EditionService.UpgradeCoreToProAsync(_log);
                return;
            }

            var dlg = new EditionWindow(info.EditionId) { Owner = this };
            if (dlg.ShowDialog() == true)
                await EditionService.ChangeToEditionAsync(_log, dlg.SelectedEdition);
        }

        private async Task InstallOfficeFlow()
        {
            if (OfficeInstallService.TestOfficeInstallation())
            {
                if (!Dialogs.Confirm(Localization.Get("uninstallAndContinue"), "existingOfficeDetected")) return;
                if (!await OfficeInstallService.UninstallExistingOfficeAsync(_log)) return;
            }

            var dlg = new OfficeInstallWindow { Owner = this };
            if (dlg.ShowDialog() == true)
                await OfficeInstallService.InstallOfficeAsync(_log, dlg.SelectedComponents);
        }

        private async Task RunAction(Func<Task> action)
        {
            SetBusy(true);
            try
            {
                await action();
            }
            catch (Exception ex)
            {
                _log.LogStep("Unexpected error: " + ex.Message, "ERROR");
                Dialogs.Error(ex.Message);
            }
            finally
            {
                SetBusy(false);
            }
        }

        private void SetBusy(bool busy)
        {
            BusyBar.Visibility = busy ? Visibility.Visible : Visibility.Hidden;
            StatusDot.Fill = busy ? Brushes.Orange : _readyDot;
            if (!busy) StatusText.Text = Localization.Get("ready");
            foreach (var b in _actionButtons)
                b.IsEnabled = !busy;
        }

        private void OpenSettings()
        {
            var dlg = new SettingsWindow(_settings) { Owner = this };
            if (dlg.ShowDialog() == true)
            {
                _settings.Language = dlg.SelectedLanguage;
                _settings.Theme = dlg.SelectedTheme;
                _settings.KmsServer = dlg.KmsServer;
                _settings.Save();

                Localization.CurrentLanguage = _settings.Language;
                AppConfig.KmsServer = _settings.KmsServer;
                ThemeManager.Apply(_settings.Theme);
                ApplyTexts();
            }
        }

        private async Task CheckForUpdatesAsync(bool silent)
        {
            try
            {
                _log.LogStep("Checking for updates (current v" + AppConfig.AppVersion + ")...", "INFO");
                var result = await UpdateChecker.CheckAsync();
                if (result.UpdateAvailable)
                {
                    _log.LogStep("Update available: " + result.LatestTag, "SUCCESS");
                    var open = Dialogs.Confirm(
                        Localization.Get("updateAvailable", result.LatestTag) + "\n\n" + result.Url, "info");
                    if (open && !string.IsNullOrEmpty(result.Url))
                    {
                        try { Process.Start(result.Url); } catch { }
                    }
                }
                else
                {
                    _log.LogStep("Already up to date (v" + AppConfig.AppVersion + ")", "SUCCESS");
                    if (!silent) Dialogs.Info(Localization.Get("noUpdate"));
                }
            }
            catch (Exception ex)
            {
                _log.LogStep("Update check failed: " + ex.Message, "WARNING");
                if (!silent) Dialogs.Warning(Localization.Get("updateCheckFailed"));
            }
        }
    }
}
