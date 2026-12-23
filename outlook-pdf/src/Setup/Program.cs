using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Windows.Forms;

namespace AllToOnePdf.Setup
{
    internal static class Program
    {
        /// <summary>Without arguments opens the window. /install and /remove work without one, for IT tools.</summary>
        [STAThread]
        private static int Main(string[] args)
        {
            if (args.Length > 0) return Run(args[0], Installation.ForThisUser(), OutlookState.OfThisUser());

            Application.EnableVisualStyles();
            using (var window = new SetupForm(Installation.ForThisUser(), OutlookState.OfThisUser,
                link => Process.Start(new ProcessStartInfo(link) { UseShellExecute = true })))
                window.ShowDialog();
            return 0;
        }

        /// <returns>0 done, 1 failed or unknown argument, 2 Outlook is open, 3 no classic Outlook to install to.</returns>
        internal static int Run(string argument, Installation installation, OutlookState outlook)
        {
            var install = argument.Equals("/install", StringComparison.OrdinalIgnoreCase);
            if (!install && !argument.Equals("/remove", StringComparison.OrdinalIgnoreCase)) return 1;
            if (outlook.Running) return 2;
            if (install && !outlook.Installed) return 3;
            try
            {
                if (install) installation.Install(CarriedFiles());
                else installation.Remove();
                return 0;
            }
            catch (Exception)
            {
                return 1;
            }
        }

        /// <summary>The add-in and the files it needs, by name.</summary>
        internal static Dictionary<string, byte[]> CarriedFiles()
        {
            const string place = "files/";
            var setup = typeof(Program).Assembly;
            var files = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            foreach (var name in setup.GetManifestResourceNames())
            {
                if (!name.StartsWith(place, StringComparison.Ordinal)) continue;
                using (var stream = setup.GetManifestResourceStream(name))
                using (var copy = new MemoryStream())
                {
                    stream.CopyTo(copy);
                    files.Add(name.Substring(place.Length), copy.ToArray());
                }
            }
            return files;
        }
    }
}
