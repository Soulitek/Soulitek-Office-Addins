using System;
using System.Diagnostics;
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

        /// <summary>The button. Trial version: asks for a number and opens a chat.</summary>
        public void OnReplyClick(object control)
        {
            try
            {
                var typed = Microsoft.VisualBasic.Interaction.InputBox("לאיזה מספר לפתוח צ'אט?", "ענה בוואטסאפ");
                if (typed == "") return;
                var number = PhoneNumbers.Parse(typed);
                if (number == null) Tell("המספר לא תקין");
                else Open(ChatLink.Build(number, "היי, זה ניסיון:", ChatLink.AppInstalled()));
            }
            catch (Exception)
            {
                Tell("משהו השתבש, נסה שוב");
            }
        }

        private static void Open(string link) =>
            Process.Start(new ProcessStartInfo(link) { UseShellExecute = true });

        private static void Tell(string message) =>
            MessageBox.Show(message, "ענה בוואטסאפ", MessageBoxButtons.OK, MessageBoxIcon.None,
                MessageBoxDefaultButton.Button1, MessageBoxOptions.RtlReading | MessageBoxOptions.RightAlign);
    }
}
