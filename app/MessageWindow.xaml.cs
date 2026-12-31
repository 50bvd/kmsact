using System.Windows;
using System.Windows.Media;
using KmsActivator.Services;
using Localization = KmsActivator.Services.Localization;

namespace KmsActivator
{
    public enum MessageKind { Info, Success, Warning, Error, Question }

    /// <summary>Message box that follows the app theme (see Dialogs).</summary>
    public partial class MessageWindow : Window
    {
        public MessageWindow(string message, string title, MessageKind kind)
        {
            InitializeComponent();
            ThemeManager.StyleTitleBar(this);

            Title = title;
            TitleText.Text = title;
            MessageText.Text = message;

            switch (kind)
            {
                case MessageKind.Success: SetBadge("#107C10", "\u2713"); break;
                case MessageKind.Warning: SetBadge("#C77700", "!"); break;
                case MessageKind.Error: SetBadge("#D13438", "\u2715"); break;
                case MessageKind.Question: SetBadge("#0078D4", "?"); break;
                default: SetBadge("#0078D4", "i"); break;
            }

            if (kind == MessageKind.Question)
            {
                YesBtn.Content = Localization.Get("yes");
                NoBtn.Content = Localization.Get("no");
            }
            else
            {
                YesBtn.Content = Localization.Get("ok");
                YesBtn.IsCancel = true;
                NoBtn.IsCancel = false;
                NoBtn.Visibility = Visibility.Collapsed;
            }
            YesBtn.Click += (s, e) => DialogResult = true;
        }

        private void SetBadge(string color, string glyph)
        {
            Badge.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString(color));
            BadgeText.Text = glyph;
        }
    }
}
