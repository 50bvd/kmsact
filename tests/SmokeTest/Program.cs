using System;
using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Controls;
using System.Windows.Threading;
using KmsActivator;
using KmsActivator.Services;

/// <summary>
/// Runs the real app code on Windows. Meant for CI: it writes the app's config
/// and creates/deletes the renewal task, but never activates anything.
/// </summary>
internal static class Program
{
    [STAThread]
    private static int Main()
    {
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        var frame = new DispatcherFrame();
        Exception error = null;
        Dispatcher.CurrentDispatcher.InvokeAsync(async () =>
        {
            try { await RunTests(); }
            catch (Exception ex) { error = ex; }
            finally { frame.Continue = false; }
        });
        Dispatcher.PushFrame(frame);

        Console.WriteLine(error == null ? "SMOKE TEST OK" : "SMOKE TEST FAILED: " + error);
        return error == null ? 0 : 1;
    }

    private static void Check(bool ok, string what)
    {
        Console.WriteLine((ok ? "ok    " : "FAIL  ") + what);
        if (!ok) throw new Exception(what);
    }

    private static async Task RunTests()
    {
        var box = new TextBox();
        var log = new Logger(box, new TextBlock());
        var temp = Path.Combine(Path.GetTempPath(), "kms-smoke-" + Guid.NewGuid());
        Directory.CreateDirectory(temp);

        // Settings written by 3.x (key "KMSServer").
        var configDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "KMSActivator");
        Directory.CreateDirectory(configDir);
        File.WriteAllText(Path.Combine(configDir, "config.json"),
            "{\"KMSServer\":\"kms.example.test\",\"Language\":\"fr\",\"Theme\":\"Dark\"}");
        Check(AppSettings.Load().KmsServer == "kms.example.test", "3.x KMS server setting is kept");

        foreach (var lang in new[] { "en", "fr", "de", "es", "it" })
        {
            Localization.CurrentLanguage = lang;
            Check(Localization.Get("activationFailed") != "activationFailed", "locale " + lang);
        }

        // Command output: accents, exit code, line callback.
        var script = Path.Combine(temp, "echo.vbs");
        File.WriteAllText(script, "WScript.Echo \"accent:\" & ChrW(233)\r\nWScript.Quit 7\r\n");
        var seen = "";
        var code = await CommandRunner.CscriptAsync(script, "", temp, log, line => seen += line);
        Check(code == 7, "exit code is returned");
        Check(seen.Contains("accent:\u00e9"), "accents are decoded: " + seen);
        Check(box.Text.Contains("accent:\u00e9"), "output reaches the console");

        Console.WriteLine("Windows licensed: " + LicenseStatus.IsLicensed(LicenseStatus.WindowsAppId, log));
        Check(!box.Text.Contains("Could not read the license state"), "license state is readable");

        try
        {
            // The insecure 4.0.0 task is detected and replaced.
            await CommandRunner.RunAsync("schtasks.exe", "/Create /TN \"" + ActivationService.RenewalTaskName +
                "\" /TR \"\\\"C:\\ProgramData\\KMSActivator\\renew.cmd\\\"\" /SC WEEKLY /RU SYSTEM /F", null, log);
            Check(ActivationService.IsRenewalTaskInsecure(), "insecure task is detected");
            await ActivationService.RepairInsecureRenewalTaskAsync(log);
            Check(!ActivationService.IsRenewalTaskInsecure(), "insecure task is replaced");

            // Longest Office path, which contains spaces.
            const string ospp = @"C:\Program Files (x86)\Microsoft Office\Office16\ospp.vbs";
            Check(await ActivationService.CreateRenewalTaskAsync(log, ospp) == 0, "task with Office is created");
            var xml = QueryTask();
            Console.WriteLine(xml);
            Check(xml.Contains("slmgr.vbs /ato &amp; "), "task runs slmgr");
            Check(xml.Contains("//nologo \"" + ospp + "\" /act"), "task runs ospp with a quoted path");
            Check(xml.Contains("<WeeksInterval>4</WeeksInterval>"), "task runs every 4 weeks");
        }
        finally
        {
            await CommandRunner.RunAsync("schtasks.exe", "/Delete /TN \"" + ActivationService.RenewalTaskName + "\" /F", null, log);
        }

        // Every window really loads; the main one is shown so that Loaded runs.
        new SettingsWindow(AppSettings.Load());
        new EditionWindow("Professional");
        new OfficeInstallWindow();
        var main = new MainWindow();
        main.Show();
        await Task.Delay(3000);
        var console = (TextBox)main.FindName("LogTextBox");
        Console.WriteLine(console.Text);
        Check(console.Text.Contains("[SUCCESS]"), "main window starts and logs");
        main.Close();

        Directory.Delete(temp, true);
    }

    private static string QueryTask()
    {
        var psi = new ProcessStartInfo("schtasks.exe", "/Query /TN \"" + ActivationService.RenewalTaskName + "\" /XML")
        {
            UseShellExecute = false,
            RedirectStandardOutput = true,
        };
        using (var proc = Process.Start(psi))
        {
            var xml = proc.StandardOutput.ReadToEnd();
            proc.WaitForExit();
            return xml.Replace("&quot;", "\"");
        }
    }
}
