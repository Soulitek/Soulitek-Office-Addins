using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace ReplyOnWhatsApp
{
    /// <summary>What Outlook loads. No exception may leave a method that Outlook calls.</summary>
    [ComVisible(true)]
    [Guid("DD2CCC8A-9DD5-459D-A3D3-43CF578321ED")]
    [ProgId("ReplyOnWhatsApp.Connect")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        internal Action<string> Open = link => Process.Start(new ProcessStartInfo(link) { UseShellExecute = true });
        internal Action<string> Tell = message => MessageBox.Show(message, "ענה בוואטסאפ", MessageBoxButtons.OK, MessageBoxIcon.None,
            MessageBoxDefaultButton.Button1, MessageBoxOptions.RtlReading | MessageBoxOptions.RightAlign);

        public void OnConnection(object application, int connectMode, object addInInstance, ref Array custom) { }
        public void OnDisconnection(int removeMode, ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        public string GetCustomUI(string ribbonId)
        {
            var tab = ribbonId == "Microsoft.Outlook.Explorer" ? "TabMail"
                : ribbonId == "Microsoft.Outlook.Mail.Read" ? "TabReadMessage"
                : null;
            if (tab == null) return null;
            using (var stream = typeof(Connect).Assembly.GetManifestResourceStream("Ribbon.xml"))
            using (var reader = new StreamReader(stream))
                return reader.ReadToEnd().Replace("{tab}", tab);
        }

        /// <summary>The picture on the button. Outlook finds this method by the name in Ribbon.xml.</summary>
        public Bitmap OnGetImage(object control) =>
            new Bitmap(typeof(Connect).Assembly.GetManifestResourceStream("WhatsApp.png"));

        /// <summary>The button. Outlook finds this method by the name in Ribbon.xml.</summary>
        public void OnReplyClick(object control)
        {
            try
            {
                MailData mail = SelectedMail.Read(((dynamic)control).Context);
                var numbers = Path.Combine(Path.GetDirectoryName(typeof(Connect).Assembly.Location), "numbers.txt");
                new ReplyAction(new NumberStore(numbers), Ask, Open, Tell, ChatLink.AppInstalled()).Run(mail);
            }
            catch (Exception)
            {
                Tell("משהו השתבש, נסה שוב");
            }
        }

        private string Ask(IList<FoundNumber> found, string remembered)
        {
            Application.EnableVisualStyles();
            // Without an owner, the window opens over the Outlook window that was clicked.
            using (var window = new PickNumberForm(found, remembered, Open))
                return window.ShowDialog() == DialogResult.OK ? window.Chosen : null;
        }
    }
}
