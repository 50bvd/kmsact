using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Threading.Tasks;

namespace KmsActivator.Services
{
    /// <summary>
    /// Windows edition change and Core/Home -> Pro upgrade, ported from
    /// EditionChanger.ps1.
    /// </summary>
    public static class EditionService
    {
        private static readonly Dictionary<string, string> UpgradeKeys = new Dictionary<string, string>
        {
            { "Pro",        "W269N-WFGWX-YVC9B-4J6C9-T83GX" },
            { "Education",  "NW6C2-QMPVW-D7KKK-3GKT6-VCFB2" },
            { "Enterprise", "NPPR9-FWDCX-D2C8J-H872K-2YT43" },
        };

        private static string Slmgr => Path.Combine(Environment.SystemDirectory, "slmgr.vbs");
        private static string WinDir => Environment.GetEnvironmentVariable("windir") ?? Environment.SystemDirectory;

        public static async Task ChangeToEditionAsync(Logger log, string edition)
        {
            log.LogHeader("Changing Windows Edition");
            log.SetStatus("Changing edition...");
            try
            {
                string key;
                if (!UpgradeKeys.TryGetValue(edition, out key))
                    throw new Exception(Localization.Get("invalidEdition"));

                log.LogStep(Localization.Get("installingProductKey"), "INFO");
                var code = await CommandRunner.CscriptAsync(Slmgr, "/ipk " + key, WinDir, log);
                if (code != 0) throw new Exception("slmgr /ipk, code " + code);
                log.LogStep(Localization.Get("productKeyInstalled"), "SUCCESS");

                log.LogStep(Localization.Get("settingKmsServer"), "INFO");
                code = await CommandRunner.CscriptAsync(Slmgr, "/skms " + AppConfig.KmsServer, WinDir, log);
                if (code == 0) log.LogStep(Localization.Get("kmsServerConfigured"), "SUCCESS");

                log.LogStep(Localization.Get("activatingWindows", edition), "INFO");
                code = await CommandRunner.CscriptAsync(Slmgr, "/ato", WinDir, log);
                if (code == 0 && LicenseStatus.IsLicensed(LicenseStatus.WindowsAppId, log))
                {
                    log.LogStep(Localization.Get("activationSuccessful"), "SUCCESS");
                    Dialogs.Success(Localization.Get("editionChangeSuccess", edition));
                }
                else
                {
                    log.LogStep("Windows is not activated - see the output above", "ERROR");
                    Dialogs.Error(Localization.Get("activationFailed"));
                }
            }
            catch (Exception ex)
            {
                log.LogStep(Localization.Get("editionChangeFailed") + ": " + ex.Message, "ERROR");
                Dialogs.Error(Localization.Get("editionChangeFailed") + ": " + ex.Message);
            }
            finally
            {
                log.SetStatus("Ready");
            }
        }

        public static async Task UpgradeCoreToProAsync(Logger log)
        {
            log.LogHeader(Localization.Get("upgradingToPro"));
            log.SetStatus("Upgrading edition...");
            try
            {
                log.LogStep(Localization.Get("usingDismUpgrade"), "INFO");

                log.LogStep("Configuring License Manager service...", "INFO");
                await CommandRunner.RunAsync("cmd.exe", "/c sc config licensemanager start= auto & net start licensemanager", null, log);

                log.LogStep("Configuring Windows Update service...", "INFO");
                await CommandRunner.RunAsync("cmd.exe", "/c sc config wuauserv start= auto & net start wuauserv", null, log);

                const string genericProKey = "VK7JG-NPHTM-C97JM-9MPGT-3V66T";
                var changePk = Path.Combine(Environment.SystemDirectory, "changepk.exe");
                if (!File.Exists(changePk))
                    throw new Exception("changepk.exe not found at " + changePk);

                log.LogStep("Applying Windows Pro generic key...", "INFO");
                var code = await CommandRunner.RunAsync(changePk, "/ProductKey " + genericProKey, null, log);

                if (code == 0 || code == 3010)
                {
                    log.LogStep(Localization.Get("upgradeSuccessful"), "SUCCESS");
                    log.LogStep(Localization.Get("systemWillRestart"), "WARNING");
                    Dialogs.Success(Localization.Get("upgradeCompleteMessage"));
                    try
                    {
                        Process.Start(new ProcessStartInfo("shutdown.exe", "/r /t 60 /c \"Windows Pro upgrade - restart required\"")
                        {
                            CreateNoWindow = true,
                            UseShellExecute = false,
                        });
                    }
                    catch { }
                }
                else
                {
                    throw new Exception("changepk.exe failed with exit code: " + code);
                }
            }
            catch (Exception ex)
            {
                log.LogStep(Localization.Get("upgradeFailed") + ": " + ex.Message, "ERROR");
                Dialogs.Error(Localization.Get("upgradeFailedMessage", ex.Message));
            }
            finally
            {
                log.SetStatus("Ready");
            }
        }
    }
}
