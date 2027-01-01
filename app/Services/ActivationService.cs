using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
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

                if (code == 0 && LicenseStatus.IsLicensed(LicenseStatus.WindowsAppId, log))
                {
                    log.LogHeader("Activation Complete");
                    log.LogStep("Windows has been activated!", "SUCCESS");
                    Dialogs.Success(Localization.Get("windowsActivated"));
                }
                else
                {
                    log.LogStep("Windows is not activated - see the output above", "ERROR");
                    Dialogs.Error(Localization.Get("activationFailed"));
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

        public static async Task ActivateOfficeAsync(Logger log)
        {
            log.LogHeader("Office 2024 Activation");
            log.SetStatus("Activating Office...");
            log.LogStep("KMS host: " + AppConfig.KmsServer, "INFO");

            try
            {
                log.LogStep("Checking Office installation...", "INFO");
                var regVersion = ReadOfficeRegistryValue("VersionToReport");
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
                    var products = GetOffice2024Products(ReadOfficeRegistryValue("ProductReleaseIds"));
                    if (products.Count == 0)
                    {
                        log.LogStep("The installed Office is not Office LTSC 2024", "ERROR");
                        Dialogs.Error(Localization.Get("office2024Required"));
                        return;
                    }

                    int code;
                    foreach (var product in products)
                    {
                        log.LogStep("Installing the product key of " + product + "...", "INFO");
                        code = await CommandRunner.CscriptAsync(osppPath, "/inpkey:" + AppConfig.Office2024Keys[product], officePath, log);
                        log.LogStep(code == 0 ? "Product key command completed" : "Product key installation returned code: " + code, code == 0 ? "SUCCESS" : "WARNING");
                    }

                    log.LogStep("Configuring KMS host...", "INFO");
                    code = await CommandRunner.CscriptAsync(osppPath, "/sethst:" + AppConfig.KmsServer, officePath, log);
                    log.LogStep(code == 0 ? "KMS host configured successfully" : "KMS host configuration returned code: " + code, code == 0 ? "SUCCESS" : "WARNING");

                    log.LogStep("Activating Office...", "INFO");
                    // ospp.vbs exits with 0 even when activation fails, so watch its output.
                    var reportedError = false;
                    code = await CommandRunner.CscriptAsync(osppPath, "/act", officePath, log, line =>
                    {
                        if (line.IndexOf("ERROR CODE", StringComparison.OrdinalIgnoreCase) >= 0) reportedError = true;
                    });
                    log.LogStep(code == 0 ? "Activation command completed" : "Activation returned code: " + code, code == 0 ? "SUCCESS" : "WARNING");

                    log.LogStep("Querying Office license status...", "INFO");
                    await CommandRunner.CscriptAsync(osppPath, "/dstatus", officePath, log);

                    if (code == 0 && !reportedError && LicenseStatus.IsLicensed(LicenseStatus.OfficeAppId, log))
                    {
                        log.LogHeader("Activation Complete");
                        log.LogStep("Office has been activated!", "SUCCESS");
                        Dialogs.Success(Localization.Get("officeActivated"));
                    }
                    else
                    {
                        log.LogStep("Office is not activated - see the output above", "ERROR");
                        Dialogs.Error(Localization.Get("activationFailed"));
                    }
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
                log.LogStep("Task name: " + RenewalTaskName, "INFO");
                log.LogStep("Schedule: Every 4 weeks on Monday at 9:00 AM", "INFO");

                var osppPath = FindOspp();
                if (osppPath != null) log.LogStep("Office found - adding to scheduled task", "INFO");
                var code = await CreateRenewalTaskAsync(log, osppPath);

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

        public const string RenewalTaskName = "MS KMS Activation Renewal";

        public static string FindOspp()
        {
            foreach (var path in AppConfig.OfficePaths)
            {
                var candidate = Path.Combine(path, "ospp.vbs");
                if (File.Exists(candidate)) return candidate;
            }
            return null;
        }

        /// <summary>
        /// Registers the renewal task. It runs as SYSTEM, so its command lives in
        /// the task itself and only uses admin-protected paths: never point it at a
        /// file in a folder that standard users can create or modify.
        /// </summary>
        public static Task<int> CreateRenewalTaskAsync(Logger log, string osppPath)
        {
            var system = Environment.SystemDirectory;
            var cscript = Path.Combine(system, "cscript.exe");
            var command = Path.Combine(system, "cmd.exe") + " /c " + cscript + " //nologo " + Slmgr + " /ato";
            if (osppPath != null)
                command += " & " + cscript + " //nologo \\\"" + osppPath + "\\\" /act";

            var args = "/Create /TN \"" + RenewalTaskName + "\" /TR \"" + command + "\" " +
                       "/SC WEEKLY /MO 4 /D MON /ST 09:00 /RU SYSTEM /RL HIGHEST /F";
            return CommandRunner.RunAsync(Path.Combine(system, "schtasks.exe"), args, null, log);
        }

        /// <summary>
        /// Version 4.0.0 made the task run a script from ProgramData, which a
        /// standard user could tamper with. Replace such a task with a safe one.
        /// </summary>
        public static async Task RepairInsecureRenewalTaskAsync(Logger log)
        {
            try
            {
                if (!await Task.Run(() => IsRenewalTaskInsecure())) return;

                log.LogStep("The renewal task created by version 4.0.0 is insecure - replacing it", "WARNING");
                var code = await CreateRenewalTaskAsync(log, FindOspp());
                log.LogStep(code == 0
                    ? "Renewal task replaced"
                    : "Could not replace it: delete the task \"" + RenewalTaskName + "\" manually",
                    code == 0 ? "SUCCESS" : "ERROR");
            }
            catch (Exception ex)
            {
                log.LogStep("Could not check the renewal task: " + ex.Message, "WARNING");
            }
        }

        public static bool IsRenewalTaskInsecure()
        {
            var xml = QueryRenewalTask();
            return xml != null && xml.IndexOf("renew.cmd", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        /// <summary>The XML of the renewal task, or null when there is none.</summary>
        public static string QueryRenewalTask()
        {
            var psi = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "schtasks.exe"),
                "/Query /TN \"" + RenewalTaskName + "\" /XML")
            {
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
            };
            using (var proc = Process.Start(psi))
            {
                var xml = proc.StandardOutput.ReadToEnd();
                proc.WaitForExit();
                return proc.ExitCode == 0 ? xml : null;
            }
        }

        /// <summary>
        /// The Office 2024 products in a ProductReleaseIds registry value (e.g.
        /// "ProPlus2024Volume,VisioPro2024Volume"). When the value is missing,
        /// assumes the main suite; empty means another Office version.
        /// </summary>
        public static List<string> GetOffice2024Products(string productReleaseIds)
        {
            if (string.IsNullOrEmpty(productReleaseIds))
                return new List<string> { "ProPlus2024Volume" };

            var installed = productReleaseIds.Split(',').Select(id => id.Trim());
            return AppConfig.Office2024Keys.Keys
                .Where(id => installed.Contains(id, StringComparer.OrdinalIgnoreCase)).ToList();
        }

        private static string ReadOfficeRegistryValue(string name)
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
                        var v = key?.GetValue(name) as string;
                        if (!string.IsNullOrEmpty(v)) return v;
                    }
                }
                catch { }
            }
            return null;
        }
    }
}
