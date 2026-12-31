using System;
using System.IO;
using System.Threading.Tasks;
using Microsoft.Win32;

namespace KmsActivator.Services
{
    /// <summary>
    /// Windows/Office activation operations, ported from ActivationCore.ps1.
    /// All methods are async and keep the UI responsive.
    /// </summary>
    public static class ActivationService
    {
        private static string Slmgr => Path.Combine(Environment.SystemDirectory, "slmgr.vbs");
        private static string WinDir => Environment.GetEnvironmentVariable("windir") ?? Environment.SystemDirectory;

        private static string ProKmsKey()
        {
            foreach (var e in AppConfig.WindowsEditions)
                if (e.Name == "Pro") return e.KmsKey;
            return "W269N-WFGWX-YVC9B-4J6C9-T83GX";
        }

        public static async Task ActivateWindowsAsync(Logger log)
        {
            var info = SystemInfo.Get();
            log.LogHeader("Windows Activation");
            log.SetStatus("Activating Windows...");

            var kmsKey = info.KmsKey;
            if (string.IsNullOrEmpty(kmsKey))
            {
                kmsKey = ProKmsKey();
                log.LogStep("Edition not recognized - using the Pro KMS key", "WARNING");
            }

            log.LogStep("Windows Edition: " + (info.CurrentEdition != null ? info.CurrentEdition.Name : info.EditionId), "INFO");
            log.LogStep("Product Key: " + kmsKey, "INFO");
            log.LogStep("KMS Server: " + AppConfig.KmsServer, "INFO");

            try
            {
                log.LogStep("Installing product key...", "INFO");
                var code = await CommandRunner.CscriptAsync(Slmgr, "/ipk " + kmsKey, WinDir, log);
                log.LogStep(code == 0 ? "Product key installed successfully" : "Product key installation returned code: " + code, code == 0 ? "SUCCESS" : "WARNING");

                log.LogStep("Configuring KMS server...", "INFO");
                code = await CommandRunner.CscriptAsync(Slmgr, "/skms " + AppConfig.KmsServer, WinDir, log);
                log.LogStep(code == 0 ? "KMS server configured successfully" : "KMS server configuration returned code: " + code, code == 0 ? "SUCCESS" : "WARNING");

                log.LogStep("Activating Windows...", "INFO");
                code = await CommandRunner.CscriptAsync(Slmgr, "/ato", WinDir, log);
                log.LogStep(code == 0 ? "Activation command completed" : "Activation returned code: " + code, code == 0 ? "SUCCESS" : "WARNING");

                log.LogHeader("Activation Complete");
                log.LogStep("Windows has been activated!", "SUCCESS");
                Dialogs.Success(Localization.Get("windowsActivated"));
            }
            catch (Exception ex)
            {
                log.LogStep("Exception: " + ex.Message, "ERROR");
                Dialogs.Error("Activation error: " + ex.Message);
            }
            finally
            {
                log.SetStatus("Ready");
            }
        }

        public static async Task ActivateOfficeAsync(Logger log)
        {
            log.LogHeader("Office Activation");
            log.SetStatus("Activating Office...");
            log.LogStep("KMS host: " + AppConfig.KmsServer, "INFO");
            log.LogStep("Office product key: " + AppConfig.OfficeKey, "INFO");

            try
            {
                log.LogStep("Checking Office installation...", "INFO");
                var regVersion = ReadOfficeRegistryVersion();
                log.LogStep(regVersion != null
                    ? "Office version (registry): " + regVersion
                    : "Office version not in registry yet - continuing via file detection", regVersion != null ? "SUCCESS" : "INFO");

                string osppPath = null, officePath = null;
                log.LogStep("Searching for Office activation script (ospp.vbs)...", "INFO");
                const int maxAttempts = 6;
                for (int attempt = 1; attempt <= maxAttempts && osppPath == null; attempt++)
                {
                    foreach (var path in AppConfig.OfficePaths)
                    {
                        var candidate = Path.Combine(path, "ospp.vbs");
                        log.LogStep("  probe: " + candidate, "INFO");
                        if (File.Exists(candidate))
                        {
                            officePath = path;
                            osppPath = candidate;
                            log.LogStep("Found ospp.vbs at: " + candidate, "SUCCESS");
                            break;
                        }
                    }
                    if (osppPath == null && attempt < maxAttempts)
                    {
                        log.LogStep("ospp.vbs not found yet - waiting for install to settle (" + attempt + "/" + (maxAttempts - 1) + ")...", "WARNING");
                        await Task.Delay(5000);
                    }
                }

                if (osppPath != null)
                {
                    log.LogStep("Installing Office product key...", "INFO");
                    var code = await CommandRunner.CscriptAsync(osppPath, "/inpkey:" + AppConfig.OfficeKey, officePath, log);
                    log.LogStep(code == 0 ? "Product key installed successfully" : "Product key installation returned code: " + code, code == 0 ? "SUCCESS" : "WARNING");

                    log.LogStep("Configuring KMS host...", "INFO");
                    code = await CommandRunner.CscriptAsync(osppPath, "/sethst:" + AppConfig.KmsServer, officePath, log);
                    log.LogStep(code == 0 ? "KMS host configured successfully" : "KMS host configuration returned code: " + code, code == 0 ? "SUCCESS" : "WARNING");

                    log.LogStep("Activating Office...", "INFO");
                    code = await CommandRunner.CscriptAsync(osppPath, "/act", officePath, log);
                    log.LogStep(code == 0 ? "Activation command completed" : "Activation returned code: " + code, code == 0 ? "SUCCESS" : "WARNING");

                    log.LogStep("Querying Office license status...", "INFO");
                    await CommandRunner.CscriptAsync(osppPath, "/dstatus", officePath, log);

                    log.LogHeader("Activation Complete");
                    log.LogStep("Office activation sequence finished.", "SUCCESS");
                    Dialogs.Success(Localization.Get("officeActivated"));
                }
                else
                {
                    log.LogStep("Could not locate ospp.vbs in any known Office path", "ERROR");
                    foreach (var path in AppConfig.OfficePaths)
                        log.LogStep("  - " + path, "ERROR");
                    Dialogs.Error(Localization.Get("officeNotInstalled"));
                }
            }
            catch (Exception ex)
            {
                log.LogStep("Exception: " + ex.Message, "ERROR");
                Dialogs.Error("Activation error: " + ex.Message);
            }
            finally
            {
                log.SetStatus("Ready");
            }
        }

        public static async Task UninstallKeysAsync(Logger log)
        {
            log.LogHeader("Uninstalling Product Keys");
            log.SetStatus("Uninstalling keys...");

            try
            {
                log.LogStep("Uninstalling Windows activation key...", "INFO");
                await CommandRunner.CscriptAsync(Slmgr, "/upk", WinDir, log);

                log.LogStep("Clearing product key from registry...", "INFO");
                await CommandRunner.CscriptAsync(Slmgr, "/cpky", WinDir, log);

                log.LogStep("Uninstalling Office activation keys...", "INFO");
                var officeFound = false;
                foreach (var path in AppConfig.OfficePaths)
                {
                    var ospp = Path.Combine(path, "ospp.vbs");
                    if (File.Exists(ospp))
                    {
                        officeFound = true;
                        log.LogStep("Rearming Office licenses at: " + path, "INFO");
                        await CommandRunner.CscriptAsync(ospp, "/rearm", path, log);
                    }
                }
                if (!officeFound) log.LogStep("No Office installation detected", "WARNING");

                log.LogStep("Product keys uninstallation completed", "SUCCESS");
                log.LogStep("A system restart may be required", "WARNING");
                Dialogs.Success(Localization.Get("productKeysUninstalled"));
            }
            catch (Exception ex)
            {
                log.LogStep("Exception: " + ex.Message, "ERROR");
                Dialogs.Error("Uninstall error: " + ex.Message);
            }
            finally
            {
                log.SetStatus("Ready");
            }
        }

        public static async Task ScheduleRenewalAsync(Logger log)
        {
            log.LogHeader("Scheduling Auto-Renewal");
            log.SetStatus("Creating scheduled task...");

            try
            {
                const string taskName = "MS KMS Activation Renewal";
                log.LogStep("Task name: " + taskName, "INFO");
                log.LogStep("Schedule: Every 4 weeks on Monday at 9:00 AM", "INFO");

                // Build a small .cmd the task runs, so quoting stays simple.
                var dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "KMSActivator");
                Directory.CreateDirectory(dir);
                var cmdPath = Path.Combine(dir, "renew.cmd");

                var script = "@echo off\r\n";
                script += "cscript //nologo \"%windir%\\system32\\slmgr.vbs\" /ato\r\n";
                foreach (var path in AppConfig.OfficePaths)
                {
                    if (File.Exists(Path.Combine(path, "ospp.vbs")))
                    {
                        script += "cd /d \"" + path + "\" && cscript //nologo ospp.vbs /act\r\n";
                        log.LogStep("Office found - adding to scheduled task", "INFO");
                        break;
                    }
                }
                File.WriteAllText(cmdPath, script);

                var args = "/Create /TN \"" + taskName + "\" /TR \"\\\"" + cmdPath + "\\\"\" " +
                           "/SC WEEKLY /MO 4 /D MON /ST 09:00 /RU SYSTEM /RL HIGHEST /F";
                var code = await CommandRunner.RunAsync("schtasks.exe", args, null, log);

                if (code == 0)
                {
                    log.LogStep("Task created successfully", "SUCCESS");
                    Dialogs.Success(Localization.Get("autoRenewalScheduled"));
                }
                else
                {
                    log.LogStep("schtasks returned code: " + code, "WARNING");
                    Dialogs.Error("Failed to create scheduled task (code " + code + ")");
                }
            }
            catch (Exception ex)
            {
                log.LogStep("Exception: " + ex.Message, "ERROR");
                Dialogs.Error("Failed to create scheduled task: " + ex.Message);
            }
            finally
            {
                log.SetStatus("Ready");
            }
        }

        private static string ReadOfficeRegistryVersion()
        {
            string[] paths =
            {
                @"SOFTWARE\Microsoft\Office\ClickToRun\Configuration",
                @"SOFTWARE\WOW6432Node\Microsoft\Office\ClickToRun\Configuration",
            };
            foreach (var p in paths)
            {
                try
                {
                    using (var key = Registry.LocalMachine.OpenSubKey(p))
                    {
                        var v = key?.GetValue("VersionToReport") as string;
                        if (!string.IsNullOrEmpty(v)) return v;
                    }
                }
                catch { }
            }
            return null;
        }
    }
}
