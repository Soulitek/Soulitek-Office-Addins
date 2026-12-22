using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using Microsoft.Win32;
using ReplyOnWhatsApp.Setup;
using Xunit;

namespace RemindOnWhatsApp.Tests
{
    /// <summary>The installer is the one of the first add-in, which tests it fully. Here: only what is different.</summary>
    public sealed class SetupTests : IDisposable
    {
        private const string Id = "{F539C00F-F6BD-4212-89B9-A9CB204EC0C9}";
        private readonly string keyName = @"Software\ReplyOnWhatsAppTests\" + Guid.NewGuid().ToString("N");
        private readonly string folder = Path.Combine(Path.GetTempPath(), "Setup " + Guid.NewGuid().ToString("N"));
        private readonly RegistryKey root, classes, addins;
        private readonly Installation installation;

        public SetupTests()
        {
            root = Registry.CurrentUser.CreateSubKey(keyName);
            classes = root.CreateSubKey("Classes");
            addins = root.CreateSubKey("Addins");
            installation = new Installation(folder, classes, addins);
        }

        public void Dispose()
        {
            addins.Dispose();
            classes.Dispose();
            root.Dispose();
            Registry.CurrentUser.DeleteSubKeyTree(keyName);
            if (Directory.Exists(folder)) Directory.Delete(folder, true);
        }

        private static object Value(RegistryKey key, string path, string name)
        {
            using (var sub = key.OpenSubKey(path)) return sub?.GetValue(name);
        }

        [Fact]
        public void The_setup_file_carries_this_add_in() =>
            Assert.Equal(File.ReadAllBytes(typeof(Connect).Assembly.Location), Program.CarriedAddIn());

        [Fact]
        public void Install_tells_Outlook_about_this_add_in()
        {
            installation.Install(Program.CarriedAddIn());

            Assert.True(File.Exists(Path.Combine(folder, "RemindOnWhatsApp.dll")));
            Assert.Equal(3, Value(addins, "RemindOnWhatsApp.Connect", "LoadBehavior"));
            Assert.Equal("תזכורת לפגישה", Value(addins, "RemindOnWhatsApp.Connect", "FriendlyName"));
            Assert.Equal(Id, Value(classes, @"RemindOnWhatsApp.Connect\CLSID", ""));
            foreach (var place in new[] { @"CLSID\", @"WOW6432Node\CLSID\" })
            {
                Assert.Equal("RemindOnWhatsApp.Connect", Value(classes, place + Id + @"\InprocServer32", "Class"));
                Assert.Equal(typeof(Connect).Assembly.FullName, Value(classes, place + Id + @"\InprocServer32", "Assembly"));
            }
        }

        [Fact]
        public void Install_and_remove_do_not_touch_the_first_add_in()
        {
            const string firstId = @"CLSID\{DD2CCC8A-9DD5-459D-A3D3-43CF578321ED}";
            addins.CreateSubKey("ReplyOnWhatsApp.Connect").Dispose();
            classes.CreateSubKey(@"ReplyOnWhatsApp.Connect\CLSID").Dispose();
            classes.CreateSubKey(firstId).Dispose();

            installation.Install(Program.CarriedAddIn());
            Assert.Equal(new[] { "RemindOnWhatsApp.Connect", "ReplyOnWhatsApp.Connect" }, addins.GetSubKeyNames().OrderBy(name => name));
            installation.Remove();

            Assert.False(Directory.Exists(folder));
            Assert.Equal(new[] { "ReplyOnWhatsApp.Connect" }, addins.GetSubKeyNames());
            Assert.Equal(new[] { "CLSID", "ReplyOnWhatsApp.Connect", "WOW6432Node" }, classes.GetSubKeyNames().OrderBy(name => name));
            Assert.NotNull(classes.OpenSubKey(firstId));
        }

        [Fact]
        public void Folder_of_this_add_in() => Assert.Equal("RemindOnWhatsApp", Product.Folder);

        [Fact]
        public void Window_texts()
        {
            var window = new SetupForm(installation, () => new OutlookState { Installed = true }, link => { });
            Assert.Equal("תזכורת לפגישה", window.Text);
            Assert.Equal("להתקין את הכפתור \"תזכורת לפגישה\"?", window.Message.Text);
            typeof(Button).GetMethod("OnClick", BindingFlags.Instance | BindingFlags.NonPublic)
                .Invoke(window.Buttons[0], new object[] { EventArgs.Empty });
            Assert.Equal("הותקן. פתח את אאוטלוק וחפש את הכפתור ביומן", window.Message.Text);
            Assert.True(installation.IsInstalled);
        }
    }
}
