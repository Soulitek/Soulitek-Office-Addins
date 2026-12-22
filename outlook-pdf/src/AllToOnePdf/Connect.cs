using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using PdfMaker;

namespace AllToOnePdf
{
    /// <summary>What Outlook loads. No exception may leave a method that Outlook calls.</summary>
    [ComVisible(true)]
    [Guid("79835C53-1759-453D-AA4A-415C9117CEF9")]
    [ProgId("AllToOnePdf.Connect")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        internal string WorkRoot = WorkFolder.DefaultRoot;
        internal Func<string> Downloads = ResultFile.Downloads;
        internal Action<string> Show = ResultFile.Show;
        internal Action<PdfWindow> ShowWindow = window => window.ShowDialog();
        internal Action<string> Tell = message => MessageBox.Show(message, "הכול ל-PDF אחד", MessageBoxButtons.OK, MessageBoxIcon.None,
            MessageBoxDefaultButton.Button1, MessageBoxOptions.RtlReading | MessageBoxOptions.RightAlign);

        public void OnConnection(object application, int connectMode, object addInInstance, ref Array custom)
        {
            try
            {
                WorkFolder.DeleteLeftovers(WorkRoot);
            }
            catch (Exception)
            {
                // The next start tries again.
            }
        }

        public void OnDisconnection(int removeMode, ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        public string GetCustomUI(string ribbonId)
        {
            var tab = ribbonId == "Microsoft.Outlook.Explorer" ? "TabMail"
                : ribbonId == "Microsoft.Outlook.Mail.Read" ? "TabReadMessage"
                : null;
            if (tab == null)
                return null;
            using (var stream = typeof(Connect).Assembly.GetManifestResourceStream("Ribbon.xml"))
            using (var reader = new StreamReader(stream))
                return reader.ReadToEnd().Replace("{tab}", tab);
        }

        /// <summary>The picture on the button. Outlook finds this method by the name in Ribbon.xml.</summary>
        public Bitmap OnGetImage(object control) =>
            new Bitmap(typeof(Connect).Assembly.GetManifestResourceStream("Button.png"));

        /// <summary>The button. Outlook finds this method by the name in Ribbon.xml.</summary>
        public void OnCreateClick(object control)
        {
            string message;
            try
            {
                message = Run(((dynamic)control).Context);
            }
            catch (Exception)
            {
                message = "משהו השתבש, נסה שוב";
            }
            if (message != null)
                Tell(message);
        }

        /// <summary>Returns what to tell the user, or null when the window already did everything.</summary>
        private string Run(object outlookWindow)
        {
            var mail = SelectedMail.Find(outlookWindow);
            if (mail == null)
                return "בחר מייל אחד";
            using (var work = new WorkFolder(WorkRoot))
            {
                var files = SelectedMail.Read(mail, work.Path);
                using (var area = new ClosedArea())
                {
                    if (!files.Files.Any(file => file.Problem == Problem.Damaged || file.Problem == Problem.None && area.Maker.CanGoIn(file.Path)))
                        return "במייל הזה אין תמונות (JPG, PNG, HEIC) או קובצי PDF";
                    Application.EnableVisualStyles();
                    // Without an owner, the window opens over the Outlook window that was clicked.
                    using (var window = new PdfWindow(files, area.Maker, Path.Combine(work.Path, "result"),
                        made => ResultFile.Keep(made, Downloads(), ResultFile.NameFor(files.Sender, files.Date)), Show, OpenLink))
                        ShowWindow(window);
                }
            }
            return null;
        }

        private static void OpenLink(string link)
        {
            try
            {
                Process.Start(new ProcessStartInfo(link) { UseShellExecute = true });
            }
            catch (Exception)
            {
                // No browser, or security software forbids it. The link is only the credit.
            }
        }
    }
}
