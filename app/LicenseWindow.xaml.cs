using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using KmsActivator.Services;
using Microsoft.Win32;
using Localization = KmsActivator.Services.Localization;

namespace KmsActivator
{
    /// <summary>Shows the license type and validity of Windows and Office.</summary>
    public partial class LicenseWindow : Window
    {
        public LicenseWindow(List<LicenseInfo> products)
        {
            InitializeComponent();
            ThemeManager.StyleTitleBar(this);

            Title = Localization.Get("licenseStatus");
            TitleText.Text = Localization.Get("licenseStatus");
            CloseBtn.Content = Localization.Get("close");
            ExportBtn.Content = Localization.Get("exportReport");
            ExportBtn.Click += (s, e) => Export(products);
            CloseBtn.Click += (s, e) => Close();

            ProductList.ItemsSource = products.Select(p => new Row(p)).ToList();
            if (products.Count == 0)
            {
                EmptyText.Text = Localization.Get("noLicense");
                EmptyText.Visibility = Visibility.Visible;
            }
        }

        private void Export(List<LicenseInfo> products)
        {
            var dialog = new SaveFileDialog { FileName = "licenses-" + Environment.MachineName + ".txt", Filter = "Text (*.txt)|*.txt" };
            if (dialog.ShowDialog(this) != true) return;
            try
            {
                File.WriteAllText(dialog.FileName, ActivationTools.BuildReport(products));
            }
            catch (Exception ex)
            {
                Dialogs.Error(ex.Message);
            }
        }

        private sealed class Row
        {
            public string Name { get; }
            public string State { get; }
            public string BadgeColor { get; }
            public string Type { get; }
            public string Validity { get; }
            public string Key { get; }
            public string Kms { get; }
            public Visibility KmsVisibility { get; }

            public string TypeLabel => Localization.Get("licenseType");
            public string ValidityLabel => Localization.Get("licenseValidity");
            public string KeyLabel => Localization.Get("productKey");
            public string KmsLabel => Localization.Get("kmsServer");

            public Row(LicenseInfo p)
            {
                Name = p.Name;
                State = Localization.Get(p.IsLicensed ? "licensed" : "notLicensed");
                BadgeColor = p.IsLicensed ? "#15803D" : "#D13438";
                Type = TypeName(p);
                Key = "XXXXX-XXXXX-XXXXX-XXXXX-" + p.PartialKey;
                Kms = p.KmsHost;
                KmsVisibility = p.IsKms && p.KmsHost.Length > 0 ? Visibility.Visible : Visibility.Collapsed;

                if (p.IsPermanent) Validity = Localization.Get("permanent");
                else if (p.MinutesLeft > 0)
                    Validity = Localization.Get("expiresOn", DateTime.Now.AddMinutes(p.MinutesLeft).ToString("d"), p.MinutesLeft / 1440);
                else Validity = "-";
            }

            private static string TypeName(LicenseInfo p)
            {
                if (p.IsDigital) return Localization.Get("typeDigital");
                if (p.IsKms) return Localization.Get("typeKms");
                if (p.Channel.IndexOf("MAK", StringComparison.OrdinalIgnoreCase) >= 0) return Localization.Get("typeMak");
                if (p.Channel.StartsWith("OEM", StringComparison.OrdinalIgnoreCase)) return Localization.Get("typeOem");
                if (p.Channel.StartsWith("Retail", StringComparison.OrdinalIgnoreCase)) return Localization.Get("typeRetail");
                return p.Channel.Length > 0 ? p.Channel : "-";
            }
        }
    }
}
