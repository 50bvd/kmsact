using System;
using System.IO;
using System.Net;
using System.Threading.Tasks;

namespace KmsActivator.Services
{
    /// <summary>
    /// Office install/uninstall via the Office Deployment Tool (ODT), ported
    /// from OfficeInstaller.ps1. Runs on the user's machine at runtime; the ODT
    /// download host is only reached there, not in CI.
    /// </summary>
    public static class OfficeInstallService
    {
        private const string OdtUrl =
            "https://download.microsoft.com/download/2/7/A/27AF1BE6-DD20-4CB4-B154-EBAB8A7D4A7E/officedeploymenttool_18129-20030.exe";

        public static bool TestOfficeInstallation()
        {
            return Directory.Exists(@"C:\Program Files\Microsoft Office")
                || Directory.Exists(@"C:\Program Files (x86)\Microsoft Office");
        }

        public static async Task<string> DownloadAndExtractOdtAsync(Logger log)
        {
            var temp = Environment.GetEnvironmentVariable("TEMP") ?? Path.GetTempPath();
            var odtPath = Path.Combine(temp, "ODT.exe");
            var extractPath = Path.Combine(temp, "ODT");

            if (Directory.Exists(extractPath)) Directory.Delete(extractPath, true);
            Directory.CreateDirectory(extractPath);

            log.LogStep("Downloading Office Deployment Tool...", "INFO");
            try { ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12; } catch { }
            using (var wc = new WebClient())
                await wc.DownloadFileTaskAsync(new Uri(OdtUrl), odtPath).ConfigureAwait(true);
            log.LogStep("Download complete", "SUCCESS");

            log.LogStep("Extracting ODT...", "INFO");
            await CommandRunner.RunAsync(odtPath, "/quiet /extract:\"" + extractPath + "\"", null, log);
            return extractPath;
        }

        /// <summary>Returns true only when the uninstaller reported success.</summary>
        public static async Task<bool> UninstallExistingOfficeAsync(Logger log)
        {
            try
            {
                var extractPath = await DownloadAndExtractOdtAsync(log);
                var xml = "<Configuration>\r\n  <Remove All=\"TRUE\" />\r\n  <Display Level=\"Full\" AcceptEULA=\"TRUE\" />\r\n</Configuration>";
                var xmlPath = Path.Combine(extractPath, "uninstall.xml");
                File.WriteAllText(xmlPath, xml);

                log.LogStep("Launching Office uninstaller...", "INFO");
                var setup = Path.Combine(extractPath, "setup.exe");
                var code = await CommandRunner.RunAsync(setup, "/configure \"" + xmlPath + "\"", null, log);
                if (code != 0) throw new Exception("setup.exe, code " + code);
                log.LogStep("Uninstallation completed", "SUCCESS");
                return true;
            }
            catch (Exception ex)
            {
                log.LogStep("Failed to uninstall Office: " + ex.Message, "ERROR");
                Dialogs.Error(Localization.Get("failedToUninstall") + ": " + ex.Message);
                return false;
            }
        }

        /// <summary>ODT configuration for the given Office 2024 products, each with its own key.</summary>
        public static string BuildInstallXml(string[] components)
        {
            var products = "";
            foreach (var c in components)
                products += "\r\n    <Product ID=\"" + c + "\" PIDKEY=\"" + AppConfig.Office2024Keys[c] + "\">" +
                            "\r\n      <Language ID=\"en-us\" />\r\n    </Product>";

            return "<Configuration>\r\n  <Add OfficeClientEdition=\"64\" Channel=\"PerpetualVL2024\">" + products +
                   "\r\n  </Add>\r\n  <Display Level=\"Full\" AcceptEULA=\"TRUE\" />\r\n</Configuration>";
        }

        public static async Task InstallOfficeAsync(Logger log, string[] components)
        {
            log.LogHeader("Installing Office LTSC 2024");
            log.SetStatus("Installing Office...");
            try
            {
                var extractPath = await DownloadAndExtractOdtAsync(log);

                var xmlPath = Path.Combine(extractPath, "install.xml");
                File.WriteAllText(xmlPath, BuildInstallXml(components));

                log.LogStep("Launching Office 2024 installer (this can take 15-30 min)...", "INFO");
                var setup = Path.Combine(extractPath, "setup.exe");
                var code = await CommandRunner.RunAsync(setup, "/configure \"" + xmlPath + "\"", null, log);
                if (code != 0) throw new Exception("setup.exe, code " + code);
                log.LogStep("Installation completed", "SUCCESS");

                if (TestOfficeInstallation())
                {
                    log.LogStep("Office installed successfully!", "SUCCESS");
                    if (Dialogs.Confirm(Localization.Get("officeActivateNow")))
                        await ActivationService.ActivateOfficeAsync(log);
                    else
                        log.LogStep("Activation skipped - you can activate Office later from the main menu", "INFO");
                }
                else
                {
                    throw new Exception("Installation verification failed");
                }
            }
            catch (Exception ex)
            {
                log.LogStep("Office installation failed: " + ex.Message, "ERROR");
                Dialogs.Error("Failed to install Office: " + ex.Message);
            }
            finally
            {
                log.SetStatus("Ready");
            }
        }
    }
}
