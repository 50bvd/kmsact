using System.Linq;
using System.Windows;

namespace KmsActivator.Services
{
    /// <summary>Localized message boxes in the app theme.</summary>
    public static class Dialogs
    {
        public static void Info(string message) => Show(message, "info", MessageKind.Info);

        public static void Success(string message) => Show(message, "success", MessageKind.Success);

        public static void Error(string message) => Show(message, "error", MessageKind.Error);

        public static void Warning(string message, string titleKey = "warning") => Show(message, titleKey, MessageKind.Warning);

        /// <summary>Yes/No confirmation. Returns true for Yes.</summary>
        public static bool Confirm(string message, string titleKey = "confirm") => Show(message, titleKey, MessageKind.Question);

        private static bool Show(string message, string titleKey, MessageKind kind)
        {
            // The most recent visible window is the one the user is working in.
            var owner = Application.Current.Windows.Cast<Window>().LastOrDefault(w => w.IsVisible);
            var window = new MessageWindow(message, Localization.Get(titleKey), kind);
            if (owner != null) window.Owner = owner;
            else window.WindowStartupLocation = WindowStartupLocation.CenterScreen;
            return window.ShowDialog() == true;
        }
    }
}
