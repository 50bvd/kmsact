using System;
using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using KmsActivator;
using KmsActivator.Services;
using Localization = KmsActivator.Services.Localization;

/// <summary>
/// Runs the real app code on Windows. Meant for CI: it writes the app's config
/// and creates/deletes the renewal task, but never activates anything.
/// </summary>
internal static class Program
{
    [STAThread]
    private static int Main()
    {
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        app.Resources.MergedDictionaries.Add(new ResourceDictionary
        {
            Source = new Uri("pack://application:,,,/KMS_Activator;component/Theme.xaml"),
        });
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

        // Office: 2024 is installed and activated with its own keys.
        var all = new[] { "ProPlus2024Volume", "VisioPro2024Volume", "ProjectPro2024Volume" };
        var xmlDoc = System.Xml.Linq.XDocument.Parse(OfficeInstallService.BuildInstallXml(all));
        Check((string)xmlDoc.Root.Element("Add").Attribute("Channel") == "PerpetualVL2024", "Office 2024 channel");
        foreach (var product in xmlDoc.Descendants("Product"))
            Check((string)product.Attribute("PIDKEY") == AppConfig.Office2024Keys[(string)product.Attribute("ID")], "key of " + product.Attribute("ID"));
        Check(ActivationService.GetOffice2024Products("ProPlus2024Volume,VisioPro2024Volume").Count == 2, "2024 products are detected");
        Check(ActivationService.GetOffice2024Products("ProPlus2021Volume").Count == 0, "Office 2021 is refused");
        Check(ActivationService.GetOffice2024Products(null).Count == 1, "unknown products fall back to the suite");
        var odt = await OfficeInstallService.DownloadAndExtractOdtAsync(log);
        Check(File.Exists(Path.Combine(odt, "setup.exe")), "Office Deployment Tool downloads and extracts");

        // Product keys: format, firmware lookup, and a clean refusal of a bad key.
        const string fakeKey = "BCDFG-HJKMP-QRTVW-XY234-6789B";
        Check(ProductKeyService.Normalize(" bcdfghjkmp qrtvw-xy2346789b ") == fakeKey, "key is normalized");
        Check(ProductKeyService.Normalize("BCDFG-HJKMP") == null, "incomplete key is refused");
        string description;
        Console.WriteLine("firmware key present: " + (ProductKeyService.ReadFirmwareKey(out description) != null));
        var before = LicenseStatus.GetProducts();
        foreach (var p in before)
            Console.WriteLine("product: " + p.Name + " | " + p.Channel + " | status " + p.Status + " | minutes " + p.MinutesLeft);
        Check(before.Count > 0, "licenses are listed");
        Localization.CurrentLanguage = "fr";
        try
        {
            ProductKeyService.InstallKey(fakeKey);
            Check(false, "fake key is refused");
        }
        catch (System.Runtime.InteropServices.COMException ex)
        {
            Check(ProductKeyService.FriendlyError(ex) == Localization.Get("keyInvalid"), "fake key is refused: 0x" + ex.ErrorCode.ToString("X8"));
        }
        Check(LicenseStatus.GetProducts()[0].PartialKey == before[0].PartialKey, "the current key is kept");
        var samples = new System.Collections.Generic.List<LicenseInfo>
        {
            new LicenseInfo { Name = "Windows(R), Professional edition", Status = 1, Channel = "Retail", PartialKey = "3V66T", KmsHost = "" },
            new LicenseInfo { Name = "Office 24, Office24ProPlus2024VL_KMS_Client_AE edition", IsOffice = true, Status = 1, Channel = "Volume:GVLK", PartialKey = "GCVGB", MinutesLeft = 259200, KmsHost = "kms.example.test" },
        };
        Check(samples[0].IsDigital && !samples[1].IsPermanent, "license types are recognized");

        var original = new System.Collections.Generic.List<Choice>
        {
            new Choice("firmware", "\uE977", "#4F46E5", Localization.Get("firmwareKey"), fakeKey + "\n[4.0] Professional OEM:DM"),
            new Choice("digital", "\uE774", "#0284C7", Localization.Get("digitalLicense"), Localization.Get("digitalLicenseDesc")),
        };
        Console.WriteLine("key kept by Windows: " + (ProductKeyService.ReadSavedKey() != null));

        // KMS server test, against a local port that answers and one that does not.
        var listener = new System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0);
        listener.Start();
        var port = ((System.Net.IPEndPoint)listener.LocalEndpoint).Port;
        Check(await ActivationTools.TestKmsServerAsync("127.0.0.1:" + port, log) >= 0, "KMS server is reachable");
        listener.Stop();
        Check(await ActivationTools.TestKmsServerAsync("127.0.0.1:" + port, log) == -1, "closed KMS port is reported");
        Check(await ActivationTools.TestKmsServerAsync("kms.invalid", log) == -1, "unknown KMS server is reported");

        var report = ActivationTools.BuildReport(samples);
        Check(report.Contains("KMS host: kms.example.test") && report.Contains("(digital license)"), "license report is complete");

        // Changes the machine, so only on a disposable CI runner.
        if (Environment.GetEnvironmentVariable("GITHUB_ACTIONS") == "true")
        {
            await ActivationService.CreateRenewalTaskAsync(log, null);
            Check(await ActivationTools.RemoveKmsAsync(log), "KMS configuration is removed");
            Check(ActivationService.QueryRenewalTask() == null, "renewal task is removed with it");
        }

        // Every window loads in both themes with nothing cut off.
        foreach (var theme in new[] { "Light", "Dark" })
        {
            ThemeManager.Apply(theme);
            var settings = AppSettings.Load();
            settings.Theme = theme;
            await CheckDialog(new SettingsWindow(settings), "settings-" + theme);
            await CheckDialog(new EditionWindow("Professional"), "edition-" + theme);
            await CheckDialog(new LicenseWindow(samples), "licenses-" + theme);
            await CheckDialog(new KeyWindow(), "key-" + theme);
            await CheckDialog(new ChoiceWindow(Localization.Get("activationTools"), Localization.Get("activationToolsIntro"), MainWindow.ToolChoices()), "tools-" + theme);
            await CheckDialog(new ChoiceWindow(Localization.Get("restoreLicense"), Localization.Get("restoreIntro"), original), "restore-" + theme);
            await CheckDialog(new OfficeInstallWindow(), "office-" + theme);
            await CheckDialog(new MessageWindow(Localization.Get("coreHomeDetected"), Localization.Get("confirm"), MessageKind.Question), "question-" + theme);
            await CheckDialog(new MessageWindow(Localization.Get("activationFailed"), Localization.Get("error"), MessageKind.Error), "error-" + theme);
        }

        var main = new MainWindow();
        main.Show();
        await Task.Delay(3000);
        var console = (TextBox)main.FindName("LogTextBox");
        Console.WriteLine(console.Text);
        Check(console.Text.Contains("[SUCCESS]"), "main window starts and logs");
        Check(console.Text.Contains("(  V  ) MS KMS Activation (  V  )"), "owls are in the console");
        foreach (var theme in new[] { "Light", "Dark" })
        {
            ThemeManager.Apply(theme);
            await Task.Delay(300);
            SaveScreenshot((FrameworkElement)main.Content, "main-" + theme);
        }
        main.Width = main.MinWidth;
        main.Height = main.MinHeight;
        await Task.Delay(300);
        SaveScreenshot((FrameworkElement)main.Content, "main-small");
        main.Close();

        Directory.Delete(temp, true);
    }

    private static async Task CheckDialog(Window window, string name)
    {
        window.Show();
        await Task.Delay(300);
        CheckNotClipped((Visual)window.Content, name);
        SaveScreenshot((FrameworkElement)window.Content, name);

        var combo = window.FindName("LanguageCombo") as ComboBox;
        if (combo != null)
        {
            combo.IsDropDownOpen = true;
            await Task.Delay(300);
            var popup = (System.Windows.Controls.Primitives.Popup)combo.Template.FindName("PART_Popup", combo);
            SaveScreenshot((FrameworkElement)popup.Child, name + "-list");
            combo.IsDropDownOpen = false;
        }
        window.Close();
        Console.WriteLine("ok    window " + name);
    }

    private static void CheckNotClipped(Visual visual, string name)
    {
        var element = visual as FrameworkElement;
        if (element is StackPanel || element is CheckBox || element is Button)
            Check(System.Windows.Controls.Primitives.LayoutInformation.GetLayoutClip(element) == null,
                name + ": " + element.GetType().Name + " " + element.Name + " is not cut off");
        for (var i = 0; i < VisualTreeHelper.GetChildrenCount(visual); i++)
        {
            var child = VisualTreeHelper.GetChild(visual, i) as Visual;
            if (child != null) CheckNotClipped(child, name);
        }
    }

    private static void SaveScreenshot(FrameworkElement element, string name)
    {
        var dir = Environment.GetEnvironmentVariable("SMOKE_SCREENSHOTS");
        if (string.IsNullOrEmpty(dir)) return;
        Directory.CreateDirectory(dir);
        var bitmap = new RenderTargetBitmap((int)element.ActualWidth, (int)element.ActualHeight, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(element);
        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(bitmap));
        using (var file = File.Create(Path.Combine(dir, name + ".png"))) encoder.Save(file);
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
