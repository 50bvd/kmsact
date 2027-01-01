using System;
using System.Collections.Generic;
using System.Linq;
using System.Management;

namespace KmsActivator.Services
{
    /// <summary>A Windows or Office product that has a key installed.</summary>
    public sealed class LicenseInfo
    {
        public string Name;
        public bool IsOffice;
        public int Status;          // 1 = licensed
        public string Channel;      // e.g. "Volume:GVLK", "Volume:MAK", "Retail", "OEM:DM"
        public string PartialKey;   // last 5 characters
        public long MinutesLeft;    // 0 when the activation does not expire
        public string KmsHost;

        public bool IsLicensed => Status == 1;
        public bool IsPermanent => IsLicensed && MinutesLeft == 0;
        public bool IsKms => Channel.IndexOf("GVLK", StringComparison.OrdinalIgnoreCase) >= 0;

        /// <summary>Windows digital licenses use a generic key that is the same on every PC.</summary>
        public bool IsDigital => !IsOffice && !IsKms && IsPermanent &&
                                 AppConfig.DigitalLicenseKeyEndings.Contains(PartialKey);
    }

    /// <summary>Reads the real license state from the Windows licensing service.</summary>
    public static class LicenseStatus
    {
        public const string WindowsAppId = "55c92734-d682-4d71-983e-d6ec3f16059f";
        public const string OfficeAppId = "0ff1ce15-a989-479d-af46-f275c6370663";

        /// <summary>Every Windows and Office product with a key. Slow (seconds): call it off the UI thread.</summary>
        public static List<LicenseInfo> GetProducts()
        {
            var products = new List<LicenseInfo>();
            using (var searcher = new ManagementObjectSearcher(
                "SELECT Name, ApplicationID, LicenseStatus, ProductKeyChannel, PartialProductKey, GracePeriodRemaining, " +
                "KeyManagementServiceMachine, DiscoveredKeyManagementServiceMachineName " +
                "FROM SoftwareLicensingProduct WHERE PartialProductKey IS NOT NULL"))
            using (var results = searcher.Get())
            {
                foreach (ManagementObject product in results)
                {
                    using (product)
                    {
                        var appId = product["ApplicationID"] as string;
                        var isOffice = string.Equals(appId, OfficeAppId, StringComparison.OrdinalIgnoreCase);
                        if (!isOffice && !string.Equals(appId, WindowsAppId, StringComparison.OrdinalIgnoreCase)) continue;

                        var host = product["KeyManagementServiceMachine"] as string;
                        if (string.IsNullOrEmpty(host)) host = product["DiscoveredKeyManagementServiceMachineName"] as string;
                        products.Add(new LicenseInfo
                        {
                            Name = product["Name"] as string ?? "",
                            IsOffice = isOffice,
                            Status = Convert.ToInt32(product["LicenseStatus"]),
                            Channel = product["ProductKeyChannel"] as string ?? "",
                            PartialKey = product["PartialProductKey"] as string ?? "",
                            MinutesLeft = Convert.ToInt64(product["GracePeriodRemaining"]),
                            KmsHost = host ?? "",
                        });
                    }
                }
            }
            return products.OrderBy(p => p.IsOffice).ThenBy(p => p.Name).ToList();
        }

        /// <summary>
        /// True when a product of this application has a key and is licensed.
        /// False when it is not, or when the state cannot be read.
        /// </summary>
        public static bool IsLicensed(string applicationId, Logger log)
        {
            try
            {
                var products = GetProducts().Where(p => p.IsOffice == (applicationId == OfficeAppId)).ToList();
                foreach (var p in products)
                    log.LogStep("License state: " + p.Name + " = " +
                                (p.IsLicensed ? "licensed" : "not licensed (" + p.Status + ")"), "INFO");
                return products.Any(p => p.IsLicensed);
            }
            catch (Exception ex)
            {
                log.LogStep("Could not read the license state: " + ex.Message, "WARNING");
                return false;
            }
        }
    }
}
