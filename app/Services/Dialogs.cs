using System.Windows;

namespace KmsActivator.Services
{
    /// <summary>Localized message boxes, ported from Show-StyledMessageBox.</summary>
    public static class Dialogs
    {
        public static void Info(string message)
        {
            MessageBox.Show(message, Localization.Get("info"), MessageBoxButton.OK, MessageBoxImage.Information);
        }

        public static void Success(string message)
        {
            MessageBox.Show(message, Localization.Get("success"), MessageBoxButton.OK, MessageBoxImage.Information);
        }

        public static void Error(string message)
        {
            MessageBox.Show(message, Localization.Get("error"), MessageBoxButton.OK, MessageBoxImage.Error);
        }

        public static void Warning(string message)
        {
            MessageBox.Show(message, Localization.Get("warning"), MessageBoxButton.OK, MessageBoxImage.Warning);
        }

        /// <summary>Yes/No confirmation. Returns true for Yes.</summary>
        public static bool Confirm(string message)
        {
            return MessageBox.Show(message, Localization.Get("confirm"), MessageBoxButton.YesNo, MessageBoxImage.Question)
                   == MessageBoxResult.Yes;
        }
    }
}
