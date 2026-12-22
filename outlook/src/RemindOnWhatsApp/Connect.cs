using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using ReplyOnWhatsApp;

namespace RemindOnWhatsApp
{
    /// <summary>What Outlook loads. No exception may leave a method that Outlook calls.</summary>
    [ComVisible(true)]
    [Guid("F539C00F-F6BD-4212-89B9-A9CB204EC0C9")]
    [ProgId("RemindOnWhatsApp.Connect")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        private const string Title = "תזכורת לפגישה";

        internal Func<DateTime> Now = () => DateTime.Now;
        internal Action<string> Open = link => Process.Start(new ProcessStartInfo(link) { UseShellExecute = true });
        internal Action<string> Tell = message => MessageBox.Show(message, Title, MessageBoxButtons.OK, MessageBoxIcon.None,
            MessageBoxDefaultButton.Button1, MessageBoxOptions.RtlReading | MessageBoxOptions.RightAlign);

        public void OnConnection(object application, int connectMode, object addInInstance, ref Array custom) { }
        public void OnDisconnection(int removeMode, ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        public string GetCustomUI(string ribbonId)
        {
            var places = ribbonId == "Microsoft.Outlook.Explorer" ? "CalendarRibbon.xml"
                : ribbonId == "Microsoft.Outlook.Appointment" ? "MeetingRibbon.xml"
                : null;
            if (places == null) return null;
            // The same button in every place, but Outlook wants each id only once.
            var button = Resource("Button.xml");
            var number = 0;
            return Regex.Replace(Resource(places), "{button}", place => button.Replace("{number}", (++number).ToString()));
        }

        /// <summary>The picture on the button. Outlook finds this method by the name in Button.xml.</summary>
        public Bitmap OnGetImage(object control) =>
            new Bitmap(typeof(Connect).Assembly.GetManifestResourceStream("WhatsApp.png"));

        /// <summary>The button. Outlook finds this method by the name in Button.xml.</summary>
        public void OnReminderClick(object control)
        {
            try
            {
                MeetingData meeting = SelectedMeeting.Read(((dynamic)control).Context);
                var numbers = Path.Combine(Path.GetDirectoryName(typeof(Connect).Assembly.Location), "numbers.txt");
                new ReminderAction(new NumberStore(numbers), Ask, Open, Tell, ChatLink.AppInstalled(), Now()).Run(meeting);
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
            using (var window = new PickNumberForm(found, remembered, Open, Title, "בפגישה", rememberedFirst: true))
                return window.ShowDialog() == DialogResult.OK ? window.Chosen : null;
        }

        private static string Resource(string name)
        {
            using (var stream = typeof(Connect).Assembly.GetManifestResourceStream(name))
            using (var reader = new StreamReader(stream))
                return reader.ReadToEnd();
        }
    }
}
