using System.Diagnostics;
using System.Linq;
using Microsoft.Win32;

namespace ReplyOnWhatsApp.Setup
{
    /// <summary>What the setup needs to know about Outlook.</summary>
    internal class OutlookState
    {
        public bool Installed;
        public bool Running;

        public static OutlookState OfThisUser()
        {
            using (var classic = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE"))
                return new OutlookState
                {
                    Installed = classic != null,
                    // On a shared server, another user's Outlook does not hold this user's files.
                    Running = Process.GetProcessesByName("OUTLOOK").Any(outlook => outlook.SessionId == Process.GetCurrentProcess().SessionId)
                };
        }
    }

    internal static class SetupFlow
    {
        public const string NoOutlook = "NoOutlook", CloseOutlook = "CloseOutlook",
            OfferInstall = "OfferInstall", OfferUpdateOrRemove = "OfferUpdateOrRemove";

        public static string Next(bool outlookInstalled, bool outlookRunning, bool installed) =>
            outlookRunning ? CloseOutlook
            : installed ? OfferUpdateOrRemove
            : outlookInstalled ? OfferInstall
            : NoOutlook;
    }
}
