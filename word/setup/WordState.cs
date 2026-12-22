using System.Diagnostics;
using System.Linq;
using Microsoft.Win32;

namespace CheckBeforeSending.Setup
{
    /// <summary>What the setup needs to know about Word.</summary>
    internal class WordState
    {
        public bool Installed;
        public bool Running;

        public static WordState OfThisUser()
        {
            using (var word = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe"))
                return new WordState
                {
                    Installed = word != null,
                    // On a shared server, another user's Word does not hold this user's files.
                    Running = Process.GetProcessesByName("WINWORD").Any(process => process.SessionId == Process.GetCurrentProcess().SessionId)
                };
        }
    }
}
