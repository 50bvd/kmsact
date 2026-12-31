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
        public const string AppVersion = "4.0.1";
        public const string AppRepo = "50bvd/kmsact";

        public static string KmsServer = "kms.50bvd.com";

        public const string OfficeKey = "FXYTK-NJJ8C-GB6DW-3DYQT-6F7TH";

        public static readonly string[] OfficePaths =
        {
            @"C:\Program Files\Microsoft Office\Office16",
            @"C:\Program Files (x86)\Microsoft Office\Office16",
            @"C:\Program Files\Microsoft Office\Office15",
            @"C:\Program Files (x86)\Microsoft Office\Office15",
        };

        public static readonly List<WindowsEdition> WindowsEditions = new List<WindowsEdition>
        {
            new WindowsEdition { Name = "Pro",        EditionId = "Professional", GenericKey = "VK7JG-NPHTM-C97JM-9MPGT-3V66T", KmsKey = "W269N-WFGWX-YVC9B-4J6C9-T83GX" },
            new WindowsEdition { Name = "Education",  EditionId = "Education",    GenericKey = "YNMGQ-8RYV3-4PGQ3-C8XTP-7CFBY", KmsKey = "NW6C2-QMPVW-D7KKK-3GKT6-VCFB2" },
            new WindowsEdition { Name = "Enterprise", EditionId = "Enterprise",  GenericKey = "XGVPP-NMH47-7TTHJ-W3FW7-8HV2C", KmsKey = "NPPR9-FWDCX-D2C8J-H872K-2YT43" },
            new WindowsEdition { Name = "Home",       EditionId = "Core",        GenericKey = null,                            KmsKey = "TX9XD-98N7V-6WMQ6-BX7FG-H8Q99" },
        };
    }
}
