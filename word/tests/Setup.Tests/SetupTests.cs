using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using CheckBeforeSending.Setup;
using Xunit;

namespace Setup.Tests
{
    public sealed class SetupTests : IDisposable
    {
        private readonly string parent = Path.Combine(Path.GetTempPath(), "בדיקה " + Guid.NewGuid().ToString("N"));
        private readonly string folder, file, other;
        private readonly Installation installation;
        private readonly WordState word = new WordState { Installed = true };
        private readonly List<string> opened = new List<string>();

        public SetupTests()
        {
            folder = Path.Combine(parent, "STARTUP");
            file = Path.Combine(folder, "CheckBeforeSending.dotm");
            other = Path.Combine(folder, "Other.dotm");
            installation = new Installation(folder);
        }

        public void Dispose()
        {
            if (Directory.Exists(parent)) Directory.Delete(parent, true);
        }

        private SetupForm Window() => new SetupForm(installation, () => word, opened.Add);

        private static string[] Labels(SetupForm window) => window.Buttons.Select(b => b.Text).ToArray();

        // PerformClick does nothing on a window that is not on the screen.
        private static void Press(SetupForm window, string label) =>
            typeof(Button).GetMethod("OnClick", BindingFlags.Instance | BindingFlags.NonPublic)
                .Invoke(window.Buttons.Single(b => b.Text == label), new object[] { EventArgs.Empty });

        [Fact]
        public void Install_makes_the_folder_and_writes_the_add_in()
        {
            Assert.False(installation.IsInstalled);
            installation.Install(new byte[] { 1, 2, 3 });
            Assert.Equal(new byte[] { 1, 2, 3 }, File.ReadAllBytes(file));
            Assert.True(installation.IsInstalled);
        }

        [Fact]
        public void A_file_that_was_copied_by_hand_is_updated()
        {
            Directory.CreateDirectory(folder);
            File.WriteAllText(file, "an older and longer version");
            Assert.True(installation.IsInstalled);
            installation.Install(new byte[] { 1, 2, 3 });
            Assert.Equal(new byte[] { 1, 2, 3 }, File.ReadAllBytes(file));
        }

        [Fact]
        public void Remove_does_not_touch_other_templates()
        {
            installation.Install(new byte[] { 1 });
            File.WriteAllText(other, "someone else's");
            installation.Remove();
            Assert.False(installation.IsInstalled);
            Assert.Equal(new[] { other }, Directory.GetFiles(folder));
        }

        [Fact]
        public void Remove_without_installation_does_nothing() => installation.Remove();

        [Fact]
        public void The_setup_file_carries_a_Word_macro_file()
        {
            using (var zip = new System.IO.Compression.ZipArchive(new MemoryStream(Program.CarriedAddIn())))
                Assert.NotNull(zip.GetEntry("word/vbaProject.bin"));
        }

        [Fact]
        public void Silent_install_and_remove()
        {
            Assert.Equal(0, Program.Run("/install", installation, word));
            Assert.Equal(Program.CarriedAddIn(), File.ReadAllBytes(file));
            Assert.Equal(0, Program.Run("/REMOVE", installation, word));
            Assert.False(installation.IsInstalled);
        }

        [Theory]
        [InlineData("/install")]
        [InlineData("/remove")]
        public void Silent_while_Word_is_open_changes_nothing(string argument)
        {
            if (argument == "/remove") installation.Install(new byte[] { 1 });
            var before = installation.IsInstalled;
            word.Running = true;
            Assert.Equal(2, Program.Run(argument, installation, word));
            Assert.Equal(before, installation.IsInstalled);
        }

        [Fact]
        public void Silent_install_without_Word()
        {
            word.Installed = false;
            Assert.Equal(3, Program.Run("/install", installation, word));
            Assert.False(installation.IsInstalled);
        }

        [Fact]
        public void Silent_with_an_unknown_argument() => Assert.Equal(1, Program.Run("/help", installation, word));

        [Fact]
        public void Silent_failure()
        {
            Directory.CreateDirectory(parent);
            File.WriteAllText(folder, "a file where the folder should be");
            Assert.Equal(1, Program.Run("/install", installation, word));
        }

        [Fact]
        public void Window_installs()
        {
            var window = Window();
            Assert.Equal("להתקין את הכפתור \"בדיקה לפני שליחה\"?", window.Message.Text);
            Assert.Equal(new[] { "התקן", "ביטול" }, Labels(window));
            Assert.False(installation.IsInstalled);

            Press(window, "התקן");

            Assert.Equal(Program.CarriedAddIn(), File.ReadAllBytes(file));
            Assert.Equal("הותקן. פתח את Word וחפש את הכפתור בלשונית \"בית\"", window.Message.Text);
            Assert.Equal(new[] { "סגור" }, Labels(window));
        }

        [Fact]
        public void Window_updates()
        {
            installation.Install(new byte[] { 1 });
            var window = Window();
            Assert.Equal("הכפתור כבר מותקן. לעדכן או להסיר?", window.Message.Text);
            Assert.Equal(new[] { "עדכן", "הסר", "ביטול" }, Labels(window));
            Press(window, "עדכן");
            Assert.Equal(Program.CarriedAddIn(), File.ReadAllBytes(file));
        }

        [Fact]
        public void Window_removes_also_when_Word_is_gone()
        {
            installation.Install(new byte[] { 1 });
            word.Installed = false;
            var window = Window();
            Press(window, "הסר");
            Assert.False(installation.IsInstalled);
            Assert.Equal("הכפתור הוסר", window.Message.Text);
        }

        [Fact]
        public void Window_asks_to_close_Word_and_tries_again()
        {
            word.Running = true;
            var window = Window();
            Assert.Equal("סגור את Word ונסה שוב", window.Message.Text);
            Assert.Equal(new[] { "נסה שוב", "ביטול" }, Labels(window));
            Press(window, "נסה שוב");
            Assert.Equal("סגור את Word ונסה שוב", window.Message.Text);
            word.Running = false;
            Press(window, "נסה שוב");
            Assert.Equal(new[] { "התקן", "ביטול" }, Labels(window));
        }

        [Fact]
        public void Word_that_was_opened_meanwhile_stops_the_installation()
        {
            var window = Window();
            word.Running = true;
            Press(window, "התקן");
            Assert.False(installation.IsInstalled);
            Assert.Equal("סגור את Word ונסה שוב", window.Message.Text);
        }

        [Fact]
        public void Window_without_Word()
        {
            word.Installed = false;
            var window = Window();
            Assert.Equal("לא נמצא Word במחשב הזה", window.Message.Text);
            Assert.Equal(new[] { "סגור" }, Labels(window));
        }

        [Fact]
        public void A_failure_is_shown()
        {
            Directory.CreateDirectory(parent);
            File.WriteAllText(folder, "a file where the folder should be");
            var window = Window();
            Press(window, "התקן");
            Assert.StartsWith("לא הצליח: ", window.Message.Text);
        }

        [Fact]
        public void Window_is_Hebrew_with_the_credit_link()
        {
            var window = Window();
            Assert.Equal("בדיקה לפני שליחה", window.Text);
            Assert.Equal(RightToLeft.Yes, window.RightToLeft);
            Assert.True(window.RightToLeftLayout);
            Assert.Equal("נבנה באהבה על ידי Soulitek.co.il", window.CreditLabel.Text);
            typeof(LinkLabel).GetMethod("OnLinkClicked", BindingFlags.Instance | BindingFlags.NonPublic)
                .Invoke(window.CreditLabel, new object[] { new LinkLabelLinkClickedEventArgs(window.CreditLabel.Links[0]) });
            Assert.Equal(new[] { "https://soulitek.co.il" }, opened);
        }
    }
}
