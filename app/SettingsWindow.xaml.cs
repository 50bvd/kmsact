using System.Linq;
using System.Windows;
using System.Windows.Controls;
using KmsActivator.Services;
using Localization = KmsActivator.Services.Localization;

namespace KmsActivator
{
    public partial class SettingsWindow : Window
    {
        public string SelectedLanguage { get; private set; }
        public string SelectedTheme { get; private set; }
        public string KmsServer { get; private set; }

        public SettingsWindow(AppSettings current)
        {
            InitializeComponent();

            // Localized labels.
            Title = Localization.Get("settings");
            TitleText.Text = Localization.Get("settings");
            LanguageLabel.Text = Localization.Get("language");
            ThemeLabel.Text = Localization.Get("theme");
            KmsLabel.Text = Localization.Get("kmsServer");
            SaveBtn.Content = Localization.Get("save");
            CancelBtn.Content = Localization.Get("cancel");

            foreach (var lang in Localization.AvailableLanguages.OrderBy(l => l))
                LanguageCombo.Items.Add(lang);
            LanguageCombo.SelectedItem = current.Language;
            if (LanguageCombo.SelectedItem == null && LanguageCombo.Items.Count > 0)
                LanguageCombo.SelectedIndex = 0;

            ThemeCombo.SelectedIndex = (current.Theme == "Dark") ? 1 : 0;
            KmsBox.Text = current.KmsServer;

            SaveBtn.Click += (s, e) =>
            {
                var kms = (KmsBox.Text ?? "").Trim();
                if (kms.Length == 0)
                {
                    MessageBox.Show(Localization.Get("kmsServerEmpty"), Localization.Get("error"),
                        MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }
                SelectedLanguage = LanguageCombo.SelectedItem as string ?? current.Language;
                SelectedTheme = (ThemeCombo.SelectedItem as ComboBoxItem)?.Content as string ?? "Light";
                KmsServer = kms;
                DialogResult = true;
                Close();
            };
        }
    }
}
