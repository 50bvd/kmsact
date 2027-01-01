using System.Collections.Generic;

namespace KmsActivator.Services
{
    /// <summary>A Windows edition and its GVLK / KMS client key.</summary>
    public sealed class WindowsEdition
    {
        public string Name;
        public string EditionId;
        public string GenericKey;
        public string KmsKey;
    }

    /// <summary>
    /// Static application configuration, ported from Resources/GlobalInit.ps1.
    /// </summary>
    public static class AppConfig
    {
        public const string AppVersion = "4.2.0";
        public const string AppRepo = "50bvd/kmsact";

        public static string KmsServer = "kms.50bvd.com";

        /// <summary>
        /// Office LTSC 2024 products (ODT product id -> KMS client key published by
        /// Microsoft). The app installs and activates this version only.
        /// </summary>
        public static readonly Dictionary<string, string> Office2024Keys = new Dictionary<string, string>
        {
            { "ProPlus2024Volume",    "XJ2XN-FW8RK-P4HMP-DKDBV-GCVGB" },
            { "VisioPro2024Volume",   "B7TN8-FJ8V3-7QYCP-HQPMV-YY89G" },
            { "ProjectPro2024Volume", "FQQ23-N4YCY-73HQ3-FM9WC-76HF4" },
        };

        public static readonly string[] OfficePaths =
        {
            @"C:\Program Files\Microsoft Office\Office16",
            @"C:\Program Files (x86)\Microsoft Office\Office16",
            @"C:\Program Files\Microsoft Office\Office15",
            @"C:\Program Files (x86)\Microsoft Office\Office15",
        };

        /// <summary>Endings of the generic keys Windows shows for a digital license (Home, Pro, Enterprise, Education).</summary>
        public static readonly HashSet<string> DigitalLicenseKeyEndings = new HashSet<string> { "8HVX7", "3V66T", "8HV2C", "7CFBY" };

        public static readonly List<WindowsEdition> WindowsEditions = new List<WindowsEdition>
        {
            new WindowsEdition { Name = "Pro",        EditionId = "Professional", GenericKey = "VK7JG-NPHTM-C97JM-9MPGT-3V66T", KmsKey = "W269N-WFGWX-YVC9B-4J6C9-T83GX" },
            new WindowsEdition { Name = "Education",  EditionId = "Education",    GenericKey = "YNMGQ-8RYV3-4PGQ3-C8XTP-7CFBY", KmsKey = "NW6C2-QMPVW-D7KKK-3GKT6-VCFB2" },
            new WindowsEdition { Name = "Enterprise", EditionId = "Enterprise",  GenericKey = "XGVPP-NMH47-7TTHJ-W3FW7-8HV2C", KmsKey = "NPPR9-FWDCX-D2C8J-H872K-2YT43" },
            new WindowsEdition { Name = "Home",       EditionId = "Core",        GenericKey = "YTMG3-N6DKC-DKB77-7M9GH-8HVX7", KmsKey = "TX9XD-98N7V-6WMQ6-BX7FG-H8Q99" },
        };
    }
}
