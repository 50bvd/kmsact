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
            ThemeManager.StyleTitleBar(this);

            // Localized labels.
            Title = Localization.Get("settings");
            TitleText.Text = Localization.Get("settings");
            LanguageLabel.Text = Localization.Get("language");
            ThemeLabel.Text = Localization.Get("theme");
            KmsLabel.Text = Localization.Get("kmsServer");
            SaveBtn.Content = Localization.Get("save");
            CancelBtn.Content = Localization.Get("cancel");

            KmsDefaultText.Text = Localization.Get("kmsServerDefault");

            foreach (var lang in Localization.AvailableLanguages.OrderBy(l => l))
                AddItem(LanguageCombo, Localization.NameOf(lang), lang, lang == current.Language);
            AddItem(ThemeCombo, Localization.Get("light"), "Light", current.Theme != "Dark");
            AddItem(ThemeCombo, Localization.Get("dark"), "Dark", current.Theme == "Dark");

            KmsBox.Text = current.KmsServer;

            SaveBtn.Click += (s, e) =>
            {
                var kms = (KmsBox.Text ?? "").Trim();
                if (kms.Length == 0)
                {
                    Dialogs.Error(Localization.Get("kmsServerEmpty"));
                    return;
                }
                SelectedLanguage = SelectedTag(LanguageCombo) ?? current.Language;
                SelectedTheme = SelectedTag(ThemeCombo) ?? "Light";
                KmsServer = kms;
                DialogResult = true;
                Close();
            };
        }

        private static void AddItem(ComboBox combo, string text, string value, bool selected)
        {
            var item = new ComboBoxItem { Content = text, Tag = value };
            combo.Items.Add(item);
            if (selected) combo.SelectedItem = item;
        }

        private static string SelectedTag(ComboBox combo) => (combo.SelectedItem as ComboBoxItem)?.Tag as string;
    }
}
