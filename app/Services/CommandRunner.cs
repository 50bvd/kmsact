using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;

namespace KmsActivator.Services
{
    /// <summary>
    /// Runs an external command, streaming stdout/stderr to the console log, and
    /// returns its exit code. Fully async — the UI thread stays responsive while
    /// the child process runs (replacing the PowerShell DoEvents pump).
    /// </summary>
    public static class CommandRunner
    {
        [DllImport("kernel32.dll")]
        private static extern uint GetOEMCP();

        // Console tools write redirected output in the OEM code page, not UTF-8.
        private static Encoding ConsoleEncoding()
        {
            try { return Encoding.GetEncoding((int)GetOEMCP()); }
            catch { return Encoding.Default; }
        }

        /// <param name="onOutput">Optional callback receiving each stdout line.</param>
        public static async Task<int> RunAsync(string fileName, string arguments, string workingDirectory, Logger log,
            Action<string> onOutput = null)
        {
            log.Log("[CMD] " + fileName + " " + arguments);
            if (!string.IsNullOrEmpty(workingDirectory))
                log.Log("[CWD] " + workingDirectory);

            var encoding = ConsoleEncoding();
            var psi = new ProcessStartInfo
            {
                FileName = fileName,
                Arguments = arguments,
                WorkingDirectory = workingDirectory ?? "",
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
                CreateNoWindow = true,
                StandardOutputEncoding = encoding,
                StandardErrorEncoding = encoding,
            };

            var exited = new TaskCompletionSource<int>();
            var stdoutDone = new TaskCompletionSource<bool>();
            var stderrDone = new TaskCompletionSource<bool>();

            using (var proc = new Process { StartInfo = psi, EnableRaisingEvents = true })
            {
                proc.OutputDataReceived += (s, e) =>
                {
                    if (e.Data == null)
                    {
                        stdoutDone.TrySetResult(true);
                        return;
                    }
                    if (onOutput != null) onOutput(e.Data);
                    log.Log("[OUT] " + e.Data);
                };
                proc.ErrorDataReceived += (s, e) =>
                {
                    if (e.Data == null) stderrDone.TrySetResult(true);
                    else log.Log("[ERR] " + e.Data);
                };
                proc.Exited += (s, e) => exited.TrySetResult(proc.ExitCode);

                try
                {
                    proc.Start();
                    proc.BeginOutputReadLine();
                    proc.BeginErrorReadLine();
                }
                catch (Exception ex)
                {
                    log.LogStep("Failed to start " + fileName + ": " + ex.Message, "ERROR");
                    return -1;
                }

                var code = await exited.Task.ConfigureAwait(true);
                await Task.WhenAll(stdoutDone.Task, stderrDone.Task).ConfigureAwait(true);
                log.Log("[EXIT] code " + code);
                return code;
            }
        }

        /// <summary>Run a .vbs script via cscript //nologo with extra arguments.</summary>
        public static Task<int> CscriptAsync(string scriptPath, string extraArgs, string workingDirectory, Logger log,
            Action<string> onOutput = null)
        {
            var args = "//nologo \"" + scriptPath + "\" " + extraArgs;
            return RunAsync("cscript.exe", args, workingDirectory, log, onOutput);
        }
    }
}
