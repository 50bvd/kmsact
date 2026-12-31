using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;

namespace KmsActivator.Services
{
    /// <summary>
    /// Swaps the application's theme brushes (Theme.xaml) for a light or dark
    /// palette. Elements bind via {DynamicResource}, so one swap re-themes every
    /// window. The header gradient is left as-is.
    /// </summary>
    public static class ThemeManager
    {
        private static readonly Dictionary<string, string> Light = new Dictionary<string, string>
        {
            { "AppWindowBrush",        "#F4F6FA" },
            { "AppSidebarBrush",       "#FFFFFF" },
            { "AppCardBrush",          "#FFFFFF" },
            { "AppCardBorderBrush",    "#E3E8F0" },
            { "AppHoverBrush",         "#EEF3FA" },
            { "AppButtonBrush",        "#FFFFFF" },
            { "AppButtonBorderBrush",  "#D5DCE6" },
            { "AppTextPrimaryBrush",   "#1B2430" },
            { "AppTextSecondaryBrush", "#5F6B7C" },
            { "AppTextButtonBrush",    "#2B3442" },
            { "AppAccentBrush",        "#0078D4" },
        };

        private static readonly Dictionary<string, string> Dark = new Dictionary<string, string>
        {
            { "AppWindowBrush",        "#14161B" },
            { "AppSidebarBrush",       "#191C22" },
            { "AppCardBrush",          "#1E2128" },
            { "AppCardBorderBrush",    "#2C313B" },
            { "AppHoverBrush",         "#272C36" },
            { "AppButtonBrush",        "#262A33" },
            { "AppButtonBorderBrush",  "#3A404C" },
            { "AppTextPrimaryBrush",   "#F2F4F8" },
            { "AppTextSecondaryBrush", "#9BA5B5" },
            { "AppTextButtonBrush",    "#E6EAF0" },
            { "AppAccentBrush",        "#4CA9FF" },
        };

        private static bool _dark;

        /// <summary>Re-themes every open window, and the ones opened later.</summary>
        public static void Apply(string theme)
        {
            _dark = theme == "Dark";
            foreach (var pair in _dark ? Dark : Light)
            {
                var brush = new SolidColorBrush((Color)ColorConverter.ConvertFromString(pair.Value));
                brush.Freeze();
                Application.Current.Resources[pair.Key] = brush;
            }
            foreach (Window window in Application.Current.Windows)
                SetTitleBar(window);
        }

        /// <summary>Makes the title bar of a new window match the theme.</summary>
        public static void StyleTitleBar(Window window)
        {
            window.SourceInitialized += (s, e) => SetTitleBar(window);
        }

        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attribute, ref int value, int size);

        private static void SetTitleBar(Window window)
        {
            const int useImmersiveDarkMode = 20; // ignored before Windows 10 2004
            var hwnd = new WindowInteropHelper(window).Handle;
            var dark = _dark ? 1 : 0;
            if (hwnd != IntPtr.Zero) DwmSetWindowAttribute(hwnd, useImmersiveDarkMode, ref dark, sizeof(int));
        }
    }
}
