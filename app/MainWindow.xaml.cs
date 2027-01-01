using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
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
            Height = Math.Min(Height, Math.Max(MinHeight, SystemParameters.WorkArea.Height));

            Localization.CurrentLanguage = _settings.Language;
            AppConfig.KmsServer = _settings.KmsServer;

            _log = new Logger(LogTextBox, StatusText);

            _actionButtons = new[]
            {
                ActivateWindowsBtn, ActivateOfficeBtn, ChangeEditionBtn, InstallOfficeBtn,
                ScheduleTaskBtn, UninstallKeysBtn, ClearLogBtn, CheckUpdateBtn,
                LicenseStatusBtn, RestoreBtn, EnterKeyBtn, MoreToolsBtn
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
            RestoreText.Text = Localization.Get("restoreLicense");
            MoreToolsText.Text = Localization.Get("activationTools");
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
            RestoreBtn.Click += async (s, e) => await RunAction(RestoreFlow);
            MoreToolsBtn.Click += async (s, e) => await RunAction(MoreToolsFlow);
            EnterKeyBtn.Click += async (s, e) => await RunAction(EnterKeyFlow);
            InstallOfficeBtn.Click += async (s, e) => await RunAction(InstallOfficeFlow);
        }

        private async Task ShowLicensesFlow()
        {
            _log.LogStep("Reading licenses...", "INFO");
            var products = await Task.Run(() => LicenseStatus.GetProducts());
            new LicenseWindow(products) { Owner = this }.ShowDialog();
        }

        private async Task RestoreFlow()
        {
            _log.LogStep("Looking for the original license of this PC...", "INFO");
            var info = SystemInfo.Get();
            var description = "";
            var firmwareKey = await Task.Run(() => ProductKeyService.ReadFirmwareKey(out description));
            var savedKey = ProductKeyService.ReadSavedKey();
            var current = (await Task.Run(() => LicenseStatus.GetProducts())).FirstOrDefault(p => !p.IsOffice);

            var choices = new List<Choice>();
            if (firmwareKey != null)
                choices.Add(new Choice("firmware", "\uE977", "#4F46E5", Localization.Get("firmwareKey"), firmwareKey + "\n" + description));
            // The key already in use is nothing to restore, unless its activation was lost.
            if (savedKey != null && current != null && savedKey.EndsWith(current.PartialKey) && (current.IsKms || current.IsLicensed))
                savedKey = null;
            if (savedKey != null && savedKey != firmwareKey)
                choices.Add(new Choice("saved", "\uE8D7", "#DB2777", Localization.Get("savedKey"), savedKey));
            if (info.CurrentEdition != null && (current == null || !current.IsPermanent))
                choices.Add(new Choice("digital", "\uE774", "#0284C7", Localization.Get("digitalLicense"), Localization.Get("digitalLicenseDesc")));

            _log.LogStep("Firmware key: " + (firmwareKey != null ? "found " + description : "none") +
                         " - key kept by Windows: " + (savedKey != null ? "found" : "none"), "INFO");
            if (choices.Count == 0)
            {
                Dialogs.Info(Localization.Get(current != null && current.IsPermanent ? "alreadyPermanent" : "originalNotFound"));
                return;
            }

            var dlg = new ChoiceWindow(Localization.Get("restoreLicense"), Localization.Get("restoreIntro"), choices) { Owner = this };
            if (dlg.ShowDialog() != true || !Dialogs.Confirm(Localization.Get("restoreConfirm"))) return;

            if (dlg.SelectedId == "digital")
                await ProductKeyService.RestoreDigitalLicenseAsync(_log, info.CurrentEdition, current);
            else
                await ProductKeyService.InstallAndActivateAsync(_log, dlg.SelectedId == "firmware" ? firmwareKey : savedKey);
        }

        public static List<Choice> ToolChoices()
        {
            return new List<Choice>
            {
                new Choice("phone", "\uE717", "#16A34A", Localization.Get("phoneActivation"), Localization.Get("phoneActivationDesc")),
                new Choice("testKms", "\uE9D9", "#0284C7", Localization.Get("testKms"), AppConfig.KmsServer),
                new Choice("removeKms", "\uE711", "#DC2626", Localization.Get("removeKms"), Localization.Get("removeKmsDesc")),
                new Choice("repair", "\uE90F", "#D97706", Localization.Get("repairActivation"), Localization.Get("repairActivationDesc")),
                new Choice("settings", "\uE713", "#64748B", Localization.Get("windowsSettings"), Localization.Get("windowsSettingsDesc")),
            };
        }

        private async Task MoreToolsFlow()
        {
            var dlg = new ChoiceWindow(Localization.Get("activationTools"), Localization.Get("activationToolsIntro"), ToolChoices()) { Owner = this };
            if (dlg.ShowDialog() != true) return;

            switch (dlg.SelectedId)
            {
                case "phone":
                    ActivationTools.StartPhoneActivation();
                    break;
                case "settings":
                    ActivationTools.OpenWindowsSettings();
                    break;
                case "testKms":
                    var time = await ActivationTools.TestKmsServerAsync(AppConfig.KmsServer, _log);
                    if (time >= 0) Dialogs.Success(Localization.Get("kmsReachable", AppConfig.KmsServer, time));
                    else Dialogs.Error(Localization.Get("kmsUnreachable", AppConfig.KmsServer));
                    break;
                case "removeKms":
                    if (!Dialogs.Confirm(Localization.Get("removeKmsConfirm"))) return;
                    if (await ActivationTools.RemoveKmsAsync(_log)) Dialogs.Success(Localization.Get("kmsRemoved"));
                    else Dialogs.Error(Localization.Get("toolFailed"));
                    break;
                case "repair":
                    if (!Dialogs.Confirm(Localization.Get("repairConfirm"))) return;
                    if (await ActivationTools.RepairAsync(_log)) Dialogs.Success(Localization.Get("repairDone"));
                    else Dialogs.Error(Localization.Get("toolFailed"));
                    break;
            }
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
