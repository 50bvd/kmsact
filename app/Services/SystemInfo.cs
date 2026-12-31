using System;
using Microsoft.Win32;

namespace KmsActivator.Services
{
    /// <summary>Windows information, ported from Get-WindowsInfo (UIHelper.ps1).</summary>
    public sealed class WindowsInfo
    {
        public string ProductName = "Unknown Windows Version";
        public string EditionId = "";
        public string CurrentBuild = "";
        public string Ubr = "";
        public string Architecture = Environment.Is64BitOperatingSystem ? "64-bit" : "32-bit";
        public string Family = "Unknown";
        public WindowsEdition CurrentEdition;
        public string KmsKey;
        public bool IsHome;
    }

    public static class SystemInfo
    {
        public static WindowsInfo Get()
        {
            var info = new WindowsInfo();
            try
            {
                using (var key = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Windows NT\CurrentVersion"))
                {
                    if (key != null)
                    {
                        info.ProductName = (key.GetValue("ProductName") as string) ?? info.ProductName;
                        info.EditionId = (key.GetValue("EditionID") as string) ?? "";
                        info.CurrentBuild = (key.GetValue("CurrentBuild") as string) ?? "";
                        var ubr = key.GetValue("UBR");
                        info.Ubr = ubr != null ? ubr.ToString() : "";
                    }
                }

                info.IsHome = info.EditionId.IndexOf("Core", StringComparison.OrdinalIgnoreCase) >= 0;

                int build;
                if (!int.TryParse(info.CurrentBuild, out build))
                    build = Environment.OSVersion.Version.Build;
                info.Family = build >= 22000 ? "Windows 11" : "Windows 10";

                foreach (var edition in AppConfig.WindowsEditions)
                {
                    if (string.Equals(edition.EditionId, info.EditionId, StringComparison.OrdinalIgnoreCase))
                    {
                        info.CurrentEdition = edition;
                        info.KmsKey = edition.KmsKey;
                        break;
                    }
                }
            }
            catch
            {
                // Return whatever we have; callers tolerate partial info.
            }
            return info;
        }
    }
}
