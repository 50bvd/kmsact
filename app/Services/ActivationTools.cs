using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net.Sockets;
using System.Text;
using System.Threading.Tasks;

namespace KmsActivator.Services
{
    /// <summary>Maintenance tools around Microsoft's own activation features.</summary>
    public static class ActivationTools
    {
        private static string SystemFile(string name) => Path.Combine(Environment.SystemDirectory, name);

        /// <summary>Opens the phone activation wizard of Windows (for PCs without Internet).</summary>
        public static void StartPhoneActivation() => Process.Start(SystemFile("slui.exe"), "4");

        public static void OpenWindowsSettings() => Process.Start("ms-settings:activation");

        /// <summary>
        /// Connects to a KMS host ("name" or "name:port"). Returns the time in
        /// milliseconds, or -1 when it cannot be reached.
        /// </summary>
        public static async Task<long> TestKmsServerAsync(string server, Logger log)
        {
            var port = 1688;
            var host = server.Trim();
            var colon = host.LastIndexOf(':');
            if (colon > 0 && int.TryParse(host.Substring(colon + 1), out var custom))
            {
                port = custom;
                host = host.Substring(0, colon);
            }

            log.LogStep("Connecting to " + host + " on port " + port + "...", "INFO");
            using (var client = new TcpClient())
            {
                var watch = Stopwatch.StartNew();
                var connect = client.ConnectAsync(host, port);
                if (await Task.WhenAny(connect, Task.Delay(5000)) != connect)
                {
                    // Observe the failure raised once the client is disposed.
                    _ = connect.ContinueWith(t => t.Exception, TaskContinuationOptions.OnlyOnFaulted);
                    log.LogStep("No answer after 5 seconds", "ERROR");
                    return -1;
                }
                try
                {
                    await connect;
                }
                catch (SocketException ex)
                {
                    log.LogStep("Connection failed: " + ex.Message, "ERROR");
                    return -1;
                }
                log.LogStep("Connected in " + watch.ElapsedMilliseconds + " ms", "SUCCESS");
                return watch.ElapsedMilliseconds;
            }
        }

        /// <summary>Removes the KMS host from Windows and Office, and the renewal task.</summary>
        public static async Task<bool> RemoveKmsAsync(Logger log)
        {
            log.LogHeader("Removing the KMS configuration");
            var windir = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
            var ok = await CommandRunner.CscriptAsync(SystemFile("slmgr.vbs"), "/ckms", windir, log) == 0;

            var ospp = ActivationService.FindOspp();
            if (ospp != null)
                ok &= await CommandRunner.CscriptAsync(ospp, "/remhst", Path.GetDirectoryName(ospp), log) == 0;

            if (await Task.Run(() => ActivationService.QueryRenewalTask()) != null)
                ok &= await CommandRunner.RunAsync(SystemFile("schtasks.exe"),
                    "/Delete /TN \"" + ActivationService.RenewalTaskName + "\" /F", null, log) == 0;

            log.LogStep(ok ? "KMS configuration removed" : "Some steps failed - see the output above", ok ? "SUCCESS" : "ERROR");
            return ok;
        }

        /// <summary>Restarts the licensing service, reinstalls its license files and activates again.</summary>
        public static async Task<bool> RepairAsync(Logger log)
        {
            log.LogHeader("Repairing Windows activation");
            var windir = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
            var slmgr = SystemFile("slmgr.vbs");

            // Stopping fails when the service is already stopped, which is fine.
            await CommandRunner.RunAsync(SystemFile("net.exe"), "stop sppsvc /y", null, log);
            log.LogStep("Reinstalling the license files (this can take a few minutes)...", "INFO");
            if (await CommandRunner.CscriptAsync(slmgr, "/rilc", windir, log) != 0) return false;
            if (await CommandRunner.CscriptAsync(slmgr, "/ato", windir, log) != 0) return false;
            return await Task.Run(() => LicenseStatus.IsLicensed(LicenseStatus.WindowsAppId, log));
        }

        /// <summary>Plain-text license report. Only the last 5 characters of the keys are included.</summary>
        public static string BuildReport(IEnumerable<LicenseInfo> products)
        {
            var windows = SystemInfo.Get();
            var report = new StringBuilder();
            report.AppendLine("KMS Activator v" + AppConfig.AppVersion + " - license report");
            report.AppendLine("Date: " + DateTime.Now.ToString("yyyy-MM-dd HH:mm"));
            report.AppendLine("Computer: " + Environment.MachineName);
            report.AppendLine("System: " + windows.Family + " " + windows.EditionId + ", build " + windows.CurrentBuild + "." + windows.Ubr);
            foreach (var p in products)
            {
                report.AppendLine();
                report.AppendLine(p.Name);
                report.AppendLine("  State:    " + (p.IsLicensed ? "licensed" : "not licensed (" + p.Status + ")"));
                report.AppendLine("  Channel:  " + p.Channel + (p.IsDigital ? " (digital license)" : ""));
                report.AppendLine("  Validity: " + (p.IsPermanent ? "permanent"
                    : p.MinutesLeft > 0 ? "until " + DateTime.Now.AddMinutes(p.MinutesLeft).ToString("yyyy-MM-dd") : "-"));
                report.AppendLine("  Key:      XXXXX-XXXXX-XXXXX-XXXXX-" + p.PartialKey);
                if (p.IsKms && p.KmsHost.Length > 0) report.AppendLine("  KMS host: " + p.KmsHost);
            }
            return report.ToString();
        }
    }
}
