using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using Microsoft.Win32;
using ReplyOnWhatsApp.Setup;
using Xunit;

namespace ReplyOnWhatsApp.Tests
{
    public sealed class SetupTests : IDisposable
    {
        private readonly string keyName = @"Software\ReplyOnWhatsAppTests\" + Guid.NewGuid().ToString("N");
        private readonly string folder = Path.Combine(Path.GetTempPath(), "Setup " + Guid.NewGuid().ToString("N"));
        private readonly RegistryKey root;
        private readonly Installation installation;
        private readonly OutlookState outlook = new OutlookState { Installed = true };
        private readonly List<string> opened = new List<string>();

        public SetupTests()
        {
            root = Registry.CurrentUser.CreateSubKey(keyName);
            installation = new Installation(folder, root.CreateSubKey("Classes"), root.CreateSubKey("Addins"));
        }

        public void Dispose()
        {
            root.Dispose();
            Registry.CurrentUser.DeleteSubKeyTree(keyName);
            if (Directory.Exists(folder)) Directory.Delete(folder, true);
        }

        private SetupForm Window() => new SetupForm(installation, () => outlook, opened.Add);

        private static string[] Labels(SetupForm window) => window.Buttons.Select(b => b.Text).ToArray();

        // PerformClick does nothing on a window that is not on the screen.
        private static void Press(SetupForm window, string label) =>
            typeof(Button).GetMethod("OnClick", BindingFlags.Instance | BindingFlags.NonPublic)
                .Invoke(window.Buttons.Single(b => b.Text == label), new object[] { EventArgs.Empty });

        [Theory]
        [InlineData(false, false, false, "NoOutlook")]
        [InlineData(false, false, true, "OfferUpdateOrRemove")]
        [InlineData(true, true, false, "CloseOutlook")]
        [InlineData(true, true, true, "CloseOutlook")]
        [InlineData(true, false, false, "OfferInstall")]
        [InlineData(true, false, true, "OfferUpdateOrRemove")]
        public void Next(bool outlookInstalled, bool running, bool installed, string expected) =>
            Assert.Equal(expected, SetupFlow.Next(outlookInstalled, running, installed));

        [Fact]
        public void Silent_install_and_remove()
        {
            Assert.Equal(0, Program.Run("/install", installation, outlook));
            Assert.True(installation.IsInstalled);
            Assert.Equal(0, Program.Run("/REMOVE", installation, outlook));
            Assert.False(installation.IsInstalled);
        }

        [Theory]
        [InlineData("/install")]
        [InlineData("/remove")]
        public void Silent_while_Outlook_is_open_changes_nothing(string argument)
        {
            if (argument == "/remove") installation.Install(Program.CarriedAddIn());
            var before = installation.IsInstalled;
            outlook.Running = true;
            Assert.Equal(2, Program.Run(argument, installation, outlook));
            Assert.Equal(before, installation.IsInstalled);
            Assert.Equal(before, Directory.Exists(folder));
        }

        [Fact]
        public void Silent_install_without_Outlook()
        {
            outlook.Installed = false;
            Assert.Equal(3, Program.Run("/install", installation, outlook));
            Assert.False(installation.IsInstalled);
        }

        [Fact]
        public void Silent_with_an_unknown_argument() => Assert.Equal(1, Program.Run("/help", installation, outlook));

        [Fact]
        public void Update_keeps_the_remembered_numbers_and_removing_deletes_them()
        {
            var numbers = Path.Combine(folder, "numbers.txt");
            Program.Run("/install", installation, outlook);
            File.WriteAllText(numbers, "remembered");
            Program.Run("/install", installation, outlook);
            Assert.Equal("remembered", File.ReadAllText(numbers));
            Program.Run("/remove", installation, outlook);
            Assert.False(File.Exists(numbers));
        }

        [Fact]
        public void Window_installs()
        {
            var window = Window();
            Assert.Equal("להתקין את הכפתור \"ענה בוואטסאפ\"?", window.Message.Text);
            Assert.Equal(new[] { "התקן", "ביטול" }, Labels(window));
            Assert.False(installation.IsInstalled);

            Press(window, "התקן");

            Assert.True(installation.IsInstalled);
            Assert.Equal("הותקן. פתח את אאוטלוק וחפש את הכפתור בלשונית \"בית\"", window.Message.Text);
            Assert.Equal(new[] { "סגור" }, Labels(window));
        }

        [Fact]
        public void Window_updates_or_removes()
        {
            installation.Install(Program.CarriedAddIn());
            var window = Window();
            Assert.Contains("הכפתור כבר מותקן. לעדכן או להסיר?", window.Message.Text);
            Assert.Contains("ההסרה תמחק גם את המספרים שנשמרו", window.Message.Text);
            Assert.Equal(new[] { "עדכן", "הסר", "ביטול" }, Labels(window));

            Press(window, "הסר");

            Assert.False(installation.IsInstalled);
            Assert.Equal("הכפתור הוסר", window.Message.Text);
        }

        [Fact]
        public void Window_asks_to_close_Outlook_and_tries_again()
        {
            outlook.Running = true;
            var window = Window();
            Assert.Equal("סגור את אאוטלוק ונסה שוב", window.Message.Text);
            Assert.Equal(new[] { "נסה שוב", "ביטול" }, Labels(window));
            Press(window, "נסה שוב");
            Assert.Equal("סגור את אאוטלוק ונסה שוב", window.Message.Text);
            outlook.Running = false;
            Press(window, "נסה שוב");
            Assert.Equal(new[] { "התקן", "ביטול" }, Labels(window));
        }

        [Fact]
        public void Outlook_that_was_opened_meanwhile_stops_the_installation()
        {
            var window = Window();
            outlook.Running = true;
            Press(window, "התקן");
            Assert.False(installation.IsInstalled);
            Assert.Equal("סגור את אאוטלוק ונסה שוב", window.Message.Text);
        }

        [Fact]
        public void Window_without_classic_Outlook()
        {
            outlook.Installed = false;
            var window = Window();
            Assert.Equal("לא נמצא אאוטלוק קלאסי במחשב הזה", window.Message.Text);
            Assert.Equal(new[] { "סגור" }, Labels(window));
        }

        [Fact]
        public void A_failure_is_shown()
        {
            File.WriteAllText(folder, "a file where the folder should be");
            try
            {
                var window = Window();
                Press(window, "התקן");
                Assert.StartsWith("לא הצליח: ", window.Message.Text);
                Assert.False(installation.IsInstalled);
            }
            finally { File.Delete(folder); }
        }

        [Fact]
        public void Window_is_Hebrew_with_the_credit_link()
        {
            var window = Window();
            Assert.Equal(RightToLeft.Yes, window.RightToLeft);
            Assert.True(window.RightToLeftLayout);
            Assert.Equal("נבנה באהבה על ידי Soulitek.co.il", window.CreditLabel.Text);
            typeof(LinkLabel).GetMethod("OnLinkClicked", BindingFlags.Instance | BindingFlags.NonPublic)
                .Invoke(window.CreditLabel, new object[] { new LinkLabelLinkClickedEventArgs(window.CreditLabel.Links[0]) });
            Assert.Equal(new[] { "https://soulitek.co.il" }, opened);
        }
    }
}
