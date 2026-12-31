using System.Collections.Generic;
using System.Windows;
using Localization = KmsActivator.Services.Localization;

namespace KmsActivator
{
    public partial class OfficeInstallWindow : Window
    {
        public string[] SelectedComponents { get; private set; }

        public OfficeInstallWindow()
        {
            InitializeComponent();

            Title = Localization.Get("installOfficeLTSC");
            TitleText.Text = Localization.Get("installOfficeLTSC");
            SubtitleText.Text = Localization.Get("selectComponents");
            SuiteHeader.Text = Localization.Get("officeSuite");
            AdditionalHeader.Text = Localization.Get("additionalApps");
            InstallBtn.Content = Localization.Get("install");
            CancelBtn.Content = Localization.Get("cancel");

            InstallBtn.Click += (s, e) =>
            {
                var components = new List<string>();
                if (ProPlusCheck.IsChecked == true) components.Add("ProPlus2024Volume");
                if (VisioCheck.IsChecked == true) components.Add("VisioPro2024Volume");
                if (ProjectCheck.IsChecked == true) components.Add("ProjectPro2024Volume");

                if (components.Count == 0)
                {
                    MessageBox.Show(Localization.Get("selectOneComponent"), Localization.Get("noSelection"),
                        MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                SelectedComponents = components.ToArray();
                DialogResult = true;
                Close();
            };
        }
    }
}
