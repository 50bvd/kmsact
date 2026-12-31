using System;
using System.Windows.Controls;
using System.Windows.Threading;

namespace KmsActivator.Services
{
    /// <summary>
    /// Appends timestamped lines to the console TextBox and updates the status
    /// badge, always on the UI thread. Ported from Write-Log / Update-Status.
    /// </summary>
    public sealed class Logger
    {
        private readonly TextBox _box;
        private readonly TextBlock _status;

        public Logger(TextBox box, TextBlock status)
        {
            _box = box;
            _status = status;
        }

        private void OnUi(Action action)
        {
            if (_box == null) return;
            var disp = _box.Dispatcher;
            if (disp.CheckAccess()) action();
            else disp.Invoke(action, DispatcherPriority.Normal);
        }

        /// <summary>Append one timestamped line.</summary>
        public void Log(string message)
        {
            OnUi(() =>
            {
                _box.AppendText("[" + DateTime.Now.ToString("HH:mm:ss") + "] " + message + "\n");
                _box.ScrollToEnd();
            });
        }

        /// <summary>Append a line without a timestamp (banners, blank lines).</summary>
        public void LogRaw(string message)
        {
            OnUi(() =>
            {
                _box.AppendText(message + "\n");
                _box.ScrollToEnd();
            });
        }

        public void LogStep(string step, string level = "INFO")
        {
            Log("[" + level + "] " + step);
        }

        public void LogHeader(string title)
        {
            LogRaw("");
            LogRaw("===========================================");
            LogRaw("  " + title);
            LogRaw("===========================================");
            LogRaw("");
        }

        public void Clear()
        {
            OnUi(() => _box.Clear());
        }

        public void SetStatus(string status)
        {
            OnUi(() => { if (_status != null) _status.Text = status; });
        }
    }
}
