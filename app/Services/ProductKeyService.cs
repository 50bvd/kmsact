using System;
using System.Collections.Generic;
using System.Linq;
using System.Management;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using Microsoft.Win32;

namespace KmsActivator.Services
{
    /// <summary>
    /// Installs and activates a key the user owns (retail, OEM or MAK), including
    /// the one the manufacturer stored in the PC firmware. Keys go straight to the
    /// licensing service and are never written to the log or to a command line.
    /// </summary>
    public static class ProductKeyService
    {
        /// <summary>Returns the key as XXXXX-XXXXX-XXXXX-XXXXX-XXXXX, or null when it is not a valid format.</summary>
        public static string Normalize(string text)
        {
            var key = Regex.Replace(text ?? "", @"[\s\-]", "").ToUpperInvariant();
            return Regex.IsMatch(key, "^[BCDFGHJKMNPQRTVWXY2346789]{25}$")
                ? Regex.Replace(key, "(.{5})(?!$)", "$1-")
                : null;
        }

        /// <summary>The Windows key stored in the PC firmware (BIOS/UEFI), or null.</summary>
        public static string ReadFirmwareKey(out string description)
        {
            using (var service = GetService())
            {
                description = service["OA3xOriginalProductKeyDescription"] as string ?? "";
                return Normalize(service["OA3xOriginalProductKey"] as string);
            }
        }

        /// <summary>
        /// The key Windows kept from its installation, or null. Keys that are the
        /// same on every PC (generic and KMS client keys) are not returned.
        /// </summary>
        public static string ReadSavedKey()
        {
            var key = ReadBackupKey();
            return key == null || AppConfig.WindowsEditions.Any(e => e.GenericKey == key || e.KmsKey == key) ? null : key;
        }

        private static string ReadBackupKey()
        {
            using (var registry = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Windows NT\CurrentVersion\SoftwareProtectionPlatform"))
                return Normalize(registry?.GetValue("BackupProductKeyDefault") as string);
        }

        /// <summary>
        /// Gets back the digital license Microsoft already has on record for this
        /// PC, like the Windows activation troubleshooter: installs the public key
        /// of the edition and asks the activation server. It creates no license; if
        /// there is none, the previous key is put back.
        /// </summary>
        public static async Task RestoreDigitalLicenseAsync(Logger log, WindowsEdition edition, LicenseInfo current)
        {
            log.LogHeader("Restoring the digital license");
            log.SetStatus("Activating...");

            string previous = null;
            if (current != null)
                previous = new[] { ReadBackupKey() }.Concat(AppConfig.WindowsEditions.Select(e => e.KmsKey))
                    .FirstOrDefault(k => k != null && k.EndsWith(current.PartialKey));

            string product = null;
            var installed = false;
            try
            {
                await Task.Run(() => InstallKey(edition.GenericKey));
                installed = true;
                log.LogStep("Asking Microsoft for the digital license of this PC...", "INFO");
                product = await Task.Run(() => Activate(Ending(edition.GenericKey)));
            }
            catch (Exception ex)
            {
                log.LogStep("No digital license restored: " + Describe(ex), "WARNING");
            }

            if (product != null)
            {
                log.LogStep(product + " has been activated!", "SUCCESS");
                Dialogs.Success(Localization.Get("keyActivated", product));
                return;
            }

            if (installed && previous != null)
            {
                try
                {
                    await Task.Run(() => InstallKey(previous));
                    log.LogStep("The previous key has been put back", "INFO");
                    await Task.Run(() => Activate(Ending(previous)));
                }
                catch (Exception ex)
                {
                    log.LogStep("Reactivating the previous key failed: " + Describe(ex), "WARNING");
                }
            }
            Dialogs.Warning(Localization.Get("digitalNotFound"));
        }

        private static string Ending(string key) => key.Substring(key.Length - 5);

        /// <summary>Installs the key, then activates the Windows or Office product it belongs to.</summary>
        public static async Task InstallAndActivateAsync(Logger log, string key)
        {
            var ending = Ending(key);
            log.LogHeader("Product Key Activation");
            log.SetStatus("Activating...");
            try
            {
                log.LogStep("Installing the product key ending in " + ending + "...", "INFO");
                await Task.Run(() => InstallKey(key));
                log.LogStep("Product key installed successfully", "SUCCESS");

                log.LogStep("Activating with Microsoft (Internet required)...", "INFO");
                var product = await Task.Run(() => Activate(ending));
                if (product == null)
                {
                    log.LogStep("No licensed product uses this key after activation", "ERROR");
                    Dialogs.Error(Localization.Get("activationFailed"));
                    return;
                }

                log.LogStep(product + " has been activated!", "SUCCESS");
                Dialogs.Success(Localization.Get("keyActivated", product));
            }
            catch (Exception ex)
            {
                log.LogStep("Key activation failed: " + Describe(ex), "ERROR");
                Dialogs.Error(FriendlyError(ex));
            }
        }

        public static void InstallKey(string key)
        {
            using (var service = GetService())
            {
                service.InvokeMethod("InstallProductKey", new object[] { key });
                service.InvokeMethod("RefreshLicenseStatus", null);
            }
        }

        /// <summary>Returns the name of the product once it is licensed, otherwise null.</summary>
        private static string Activate(string keyEnding)
        {
            using (var searcher = new ManagementObjectSearcher(
                "SELECT ID, Name FROM SoftwareLicensingProduct WHERE PartialProductKey='" + keyEnding + "'"))
            using (var results = searcher.Get())
                foreach (ManagementObject product in results)
                    using (product)
                        product.InvokeMethod("Activate", null);

            foreach (var product in LicenseStatus.GetProducts())
                if (product.PartialKey == keyEnding && product.IsLicensed) return product.Name;
            return null;
        }

        private static ManagementObject GetService()
        {
            using (var results = new ManagementClass("SoftwareLicensingService").GetInstances())
                foreach (ManagementObject service in results)
                    return service;
            throw new InvalidOperationException("SoftwareLicensingService is not available");
        }

        private static readonly Dictionary<uint, string> KnownErrors = new Dictionary<uint, string>
        {
            { 0xC004F050, "keyInvalid" },      // the licensing service reports an invalid key
            { 0xC004F069, "keyWrongEdition" }, // no installed product accepts this key
            { 0xC004C001, "keyInvalid" },      // rejected by the activation server
            { 0xC004C003, "keyBlocked" },      // blocked by the activation server
            { 0xC004C060, "keyBlocked" },
            { 0xC004C008, "keyLimitReached" }, // retail key used too many times
            { 0xC004C020, "keyLimitReached" }, // MAK limit exceeded
        };

        public static string FriendlyError(Exception ex)
        {
            string textKey;
            var com = ex as COMException;
            if (com != null && KnownErrors.TryGetValue((uint)com.ErrorCode, out textKey))
                return Localization.Get(textKey);
            return Localization.Get("activationFailed") + "\n\n" + Describe(ex);
        }

        private static string Describe(Exception ex)
        {
            var com = ex as COMException;
            return com != null ? "0x" + com.ErrorCode.ToString("X8") : ex.Message;
        }
    }
}
