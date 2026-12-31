using System;
using System.Management;

namespace KmsActivator.Services
{
    /// <summary>Reads the real license state from the Windows licensing service.</summary>
    public static class LicenseStatus
    {
        public const string WindowsAppId = "55c92734-d682-4d71-983e-d6ec3f16059f";
        public const string OfficeAppId = "0ff1ce15-a989-479d-af46-f275c6370663";

        /// <summary>
        /// True when a product of this application has a key and is licensed.
        /// False when it is not, or when the state cannot be read.
        /// </summary>
        public static bool IsLicensed(string applicationId, Logger log)
        {
            try
            {
                using (var searcher = new ManagementObjectSearcher(
                    "SELECT Name, LicenseStatus FROM SoftwareLicensingProduct WHERE ApplicationID='" +
                    applicationId + "' AND PartialProductKey IS NOT NULL"))
                using (var results = searcher.Get())
                {
                    var licensed = false;
                    foreach (ManagementObject product in results)
                    {
                        using (product)
                        {
                            var status = Convert.ToInt32(product["LicenseStatus"]);
                            log.LogStep("License state: " + product["Name"] + " = " +
                                        (status == 1 ? "licensed" : "not licensed (" + status + ")"), "INFO");
                            if (status == 1) licensed = true;
                        }
                    }
                    return licensed;
                }
            }
            catch (Exception ex)
            {
                log.LogStep("Could not read the license state: " + ex.Message, "WARNING");
                return false;
            }
        }
    }
}
