using System;
using System.IO;
using Microsoft.Win32;
using ReplyOnWhatsApp.Setup;
using Xunit;

namespace ReplyOnWhatsApp.Tests
{
    public sealed class InstallationTests : IDisposable
    {
        private const string Id = "{DD2CCC8A-9DD5-459D-A3D3-43CF578321ED}";
        private readonly string keyName = @"Software\ReplyOnWhatsAppTests\" + Guid.NewGuid().ToString("N");
        private readonly string parent = Path.Combine(Path.GetTempPath(), "בדיקה " + Guid.NewGuid().ToString("N"));
        private readonly RegistryKey root, classes, addins;
        private readonly string folder;

        public InstallationTests()
        {
            root = Registry.CurrentUser.CreateSubKey(keyName);
            classes = root.CreateSubKey("Classes");
            addins = root.CreateSubKey("Addins");
            folder = Path.Combine(parent, "ReplyOnWhatsApp");
        }

        public void Dispose()
        {
            addins.Dispose();
            classes.Dispose();
            root.Dispose();
            Registry.CurrentUser.DeleteSubKeyTree(keyName);
            if (Directory.Exists(parent)) Directory.Delete(parent, true);
        }

        private Installation New() => new Installation(folder, classes, addins);
        private static byte[] AddIn() => File.ReadAllBytes(typeof(Connect).Assembly.Location);
        private static object Value(RegistryKey key, string path, string name)
        {
            using (var sub = key.OpenSubKey(path)) return sub?.GetValue(name);
        }

        [Fact]
        public void Install_writes_the_file_and_tells_Outlook()
        {
            New().Install(AddIn());

            var dll = Path.Combine(folder, "ReplyOnWhatsApp.dll");
            Assert.Equal(AddIn(), File.ReadAllBytes(dll));
            Assert.Equal(3, Value(addins, "ReplyOnWhatsApp.Connect", "LoadBehavior"));
            Assert.Equal("ענה בוואטסאפ", Value(addins, "ReplyOnWhatsApp.Connect", "FriendlyName"));
            Assert.NotNull(Value(addins, "ReplyOnWhatsApp.Connect", "Description"));
            Assert.Equal(Id, Value(classes, @"ReplyOnWhatsApp.Connect\CLSID", ""));
            Assert.True(New().IsInstalled);
        }

        [Theory]
        [InlineData(@"CLSID\")]
        [InlineData(@"WOW6432Node\CLSID\")]
        public void Install_registers_for_64_and_32_bit_Outlook(string place)
        {
            New().Install(AddIn());

            var key = place + Id + @"\InprocServer32";
            Assert.Equal("mscoree.dll", Value(classes, key, ""));
            Assert.Equal("Both", Value(classes, key, "ThreadingModel"));
            Assert.Equal("ReplyOnWhatsApp.Connect", Value(classes, key, "Class"));
            Assert.Equal(typeof(Connect).Assembly.FullName, Value(classes, key, "Assembly"));
            Assert.Equal("v4.0.30319", Value(classes, key, "RuntimeVersion"));
            var codeBase = new Uri((string)Value(classes, key, "CodeBase"));
            Assert.Equal(Path.Combine(folder, "ReplyOnWhatsApp.dll"), codeBase.LocalPath);
            Assert.Equal("ReplyOnWhatsApp.Connect", Value(classes, place + Id + @"\ProgId", ""));
        }

        [Fact]
        public void Install_twice_works()
        {
            New().Install(AddIn());
            New().Install(AddIn());
            Assert.True(New().IsInstalled);
        }

        [Fact]
        public void Remove_leaves_nothing_and_does_not_touch_others()
        {
            addins.CreateSubKey("Other.AddIn").Dispose();
            classes.CreateSubKey(@"CLSID\{00000000-0000-0000-0000-000000000001}").Dispose();
            New().Install(AddIn());

            New().Remove();

            Assert.False(New().IsInstalled);
            Assert.False(Directory.Exists(folder));
            Assert.True(Directory.Exists(parent));
            Assert.Equal(new[] { "Other.AddIn" }, addins.GetSubKeyNames());
            Assert.Null(classes.OpenSubKey("ReplyOnWhatsApp.Connect"));
            Assert.Null(classes.OpenSubKey(@"CLSID\" + Id));
            Assert.Null(classes.OpenSubKey(@"WOW6432Node\CLSID\" + Id));
            Assert.NotNull(classes.OpenSubKey(@"CLSID\{00000000-0000-0000-0000-000000000001}"));
        }

        [Fact]
        public void A_removal_that_failed_can_be_done_again()
        {
            New().Install(AddIn());
            using (new FileStream(Path.Combine(folder, "numbers.txt"), FileMode.Create, FileAccess.Write, FileShare.None))
                Assert.ThrowsAny<IOException>(() => New().Remove());
            Assert.True(New().IsInstalled);
            New().Remove();
            Assert.False(Directory.Exists(folder));
            Assert.False(New().IsInstalled);
        }

        [Fact]
        public void The_setup_file_carries_the_add_in() => Assert.Equal(AddIn(), Program.CarriedAddIn());

        [Fact]
        public void Remove_without_installation_does_nothing() => New().Remove();
    }
}
