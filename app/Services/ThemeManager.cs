using System.Collections.Generic;
using System.Windows;
using System.Windows.Media;

namespace KmsActivator.Services
{
    /// <summary>
    /// Swaps the window's theme brush resources for a light or dark palette,
    /// ported from Set-AppThemeResources. Elements bind via {DynamicResource}, so
    /// one swap re-themes the whole window. The header gradient is left as-is.
    /// </summary>
    public static class ThemeManager
    {
        private static readonly Dictionary<string, string> Light = new Dictionary<string, string>
        {
            { "AppWindowBrush",       "#F5F6F8" },
            { "AppCardBrush",         "#FFFFFF" },
            { "AppCardBorderBrush",   "#ECEFF3" },
            { "AppButtonBrush",       "#FFFFFF" },
            { "AppButtonBorderBrush", "#E3E6EA" },
            { "AppTextPrimaryBrush",  "#1F2328" },
            { "AppTextSecondaryBrush","#5B6068" },
            { "AppTextButtonBrush",   "#2B2F36" },
            { "AppAccentBrush",       "#0078D4" },
            { "AppSeparatorBrush",    "#E4E7EC" },
        };

        private static readonly Dictionary<string, string> Dark = new Dictionary<string, string>
        {
            { "AppWindowBrush",       "#1B1B1F" },
            { "AppCardBrush",         "#26262B" },
            { "AppCardBorderBrush",   "#37373D" },
            { "AppButtonBrush",       "#2F2F35" },
            { "AppButtonBorderBrush", "#3C3C43" },
            { "AppTextPrimaryBrush",  "#F3F3F3" },
            { "AppTextSecondaryBrush","#A9A9B2" },
            { "AppTextButtonBrush",   "#ECECEC" },
            { "AppAccentBrush",       "#4CA9FF" },
            { "AppSeparatorBrush",    "#37373D" },
        };

        public static void Apply(Window window, string theme)
        {
            if (window == null) return;
            var palette = (theme == "Dark") ? Dark : Light;
            foreach (var pair in palette)
            {
                try
                {
                    var color = (Color)ColorConverter.ConvertFromString(pair.Value);
                    var brush = new SolidColorBrush(color);
                    brush.Freeze();
                    window.Resources[pair.Key] = brush;
                }
                catch { }
            }
        }
    }
}
