using System;
using System.IO;
using System.Windows.Forms;

namespace ReplyOnWhatsApp.Setup
{
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            var silent = args.Length > 0;
            try
            {
                var installation = Installation.ForThisUser();
                switch (silent ? args[0].ToLowerInvariant() : Ask(installation.IsInstalled))
                {
                    case "/install": installation.Install(CarriedAddIn()); break;
                    case "/remove": installation.Remove(); break;
                    default: return 1;
                }
                if (!silent) Show("בוצע. פתח את אאוטלוק מחדש.", MessageBoxButtons.OK);
                return 0;
            }
            catch (Exception error)
            {
                if (!silent) Show("לא הצליח: " + error.Message, MessageBoxButtons.OK);
                return 1;
            }
        }

        internal static byte[] CarriedAddIn()
        {
            using (var stream = typeof(Program).Assembly.GetManifestResourceStream("ReplyOnWhatsApp.dll"))
            using (var copy = new MemoryStream())
            {
                stream.CopyTo(copy);
                return copy.ToArray();
            }
        }

        // Trial version. The real window comes in the last task.
        private static string Ask(bool installed)
        {
            var answer = Show((installed ? "להסיר את הכפתור \"ענה בוואטסאפ\"?" : "להתקין את הכפתור \"ענה בוואטסאפ\"?")
                + "\nסגור את אאוטלוק לפני שממשיכים.", MessageBoxButtons.YesNo);
            return answer != DialogResult.Yes ? "" : installed ? "/remove" : "/install";
        }

        private static DialogResult Show(string text, MessageBoxButtons buttons) =>
            MessageBox.Show(text, "ענה בוואטסאפ", buttons, MessageBoxIcon.None, MessageBoxDefaultButton.Button1,
                MessageBoxOptions.RtlReading | MessageBoxOptions.RightAlign);
    }
}
