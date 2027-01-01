using System.Windows;
using KmsActivator.Services;
using Localization = KmsActivator.Services.Localization;

namespace KmsActivator
{
    /// <summary>Asks for a product key the user owns.</summary>
    public partial class KeyWindow : Window
    {
        public string ProductKey { get; private set; }

        public KeyWindow()
        {
            InitializeComponent();
            ThemeManager.StyleTitleBar(this);

            Title = Localization.Get("enterKey");
            TitleText.Text = Localization.Get("enterKey");
            IntroText.Text = Localization.Get("enterKeyIntro");
            KeyLabel.Text = Localization.Get("productKey");
            WarningText.Text = Localization.Get("keyReplaceWarning");
            CancelBtn.Content = Localization.Get("cancel");
            ActivateBtn.Content = Localization.Get("activate");

            KeyBox.TextChanged += (s, e) =>
            {
                ProductKey = ProductKeyService.Normalize(KeyBox.Text);
                ActivateBtn.IsEnabled = ProductKey != null;
                if (ProductKey != null && KeyBox.Text != ProductKey)
                {
                    KeyBox.Text = ProductKey;
                    KeyBox.CaretIndex = ProductKey.Length;
                }
            };
            ActivateBtn.Click += (s, e) => DialogResult = true;
            Loaded += (s, e) => KeyBox.Focus();
        }
    }
}
