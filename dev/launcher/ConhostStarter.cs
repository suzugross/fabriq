// ========================================
// Conhost Starter (shared by Launcher.cs and Launcher_IOS.cs)
//
// Right after a sign-in, conhost.exe can end within about 0.1 s without
// starting powershell.exe (0x80070003), and works again a moment later. A
// RunOnce entry fires only once, so that one failure used to end the
// unattended resume without any message. This class starts conhost.exe
// again until the script inside it is really running.
//
// "Running" is reported by the script, not guessed from the exit code:
// conhost.exe returns 0 both when the script ended by itself and in many
// cases when it could not start the program at all. The script sets the
// event named in the FABRIQ_LAUNCH_SIGNAL environment variable as its first
// step. Once the event is set, nothing is started again, so a script that
// ends quickly on its own is never launched twice.
// ========================================

using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Threading;

namespace Fabriq
{
    public static class ConhostStarter
    {
        public const string SignalVariable = "FABRIQ_LAUNCH_SIGNAL";

        // Still alive this long without a signal = started. Covers a slow PC
        // and a script that does not know the signal.
        public const int DefaultWatchMs = 5000;
        public const int DefaultRetryDelayMs = 500;

        // Do not shorten. On a test VM the failures went on for up to 0.9 s at
        // a user's first sign-in and up to 7.4 s (12 attempts) at later ones.
        public const int DefaultBudgetMs = 30000;

        // Returns null when the console is running, otherwise the reason for
        // giving up (for the error dialog).
        public static string Start(ProcessStartInfo psi, int watchMs, int retryDelayMs, int budgetMs)
        {
            string signalName = "Local\\FabriqLaunch_" + Guid.NewGuid().ToString("N");
            using (var signal = new EventWaitHandle(false, EventResetMode.ManualReset, signalName))
            {
                // ShellExecuteEx hands this process's environment to the child.
                Environment.SetEnvironmentVariable(SignalVariable, signalName);

                Stopwatch total = Stopwatch.StartNew();
                int attempts = 0;
                while (true)
                {
                    attempts++;
                    string reason;
                    try
                    {
                        using (Process console = Process.Start(psi))
                        {
                            // No process handle means there is nothing to watch.
                            if (console == null || IsRunning(console, signal, watchMs))
                            {
                                return null;
                            }
                            reason = psi.FileName + " ended with exit code 0x" + console.ExitCode.ToString("X8")
                                + " before the script started.";
                        }
                    }
                    catch (Win32Exception ex)
                    {
                        reason = psi.FileName + " could not be started: " + ex.Message;
                    }

                    if (total.ElapsedMilliseconds + retryDelayMs >= budgetMs)
                    {
                        return reason + "\nAttempts: " + attempts;
                    }
                    Thread.Sleep(retryDelayMs);
                }
            }
        }

        private static bool IsRunning(Process console, EventWaitHandle signal, int watchMs)
        {
            Stopwatch watch = Stopwatch.StartNew();
            while (watch.ElapsedMilliseconds < watchMs)
            {
                if (signal.WaitOne(50))
                {
                    return true;
                }
                if (console.HasExited)
                {
                    // The script may have set the event just before the end.
                    return signal.WaitOne(0);
                }
            }
            return true;
        }
    }
}
