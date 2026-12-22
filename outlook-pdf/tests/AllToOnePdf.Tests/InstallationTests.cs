using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Microsoft.Win32;
using AllToOnePdf.Setup;
using Xunit;

namespace AllToOnePdf.Tests
{
    public sealed class InstallationTests : IDisposable
    {
        private const string Id = "{79835C53-1759-453D-AA4A-415C9117CEF9}";
        private readonly string keyName = @"Software\AllToOnePdfTests\" + Guid.NewGuid().ToString("N");
        private readonly string parent = Path.Combine(Path.GetTempPath(), "בדיקה " + Guid.NewGuid().ToString("N"));
        private readonly RegistryKey root, classes, addins;
        private readonly string folder, copies;

        public InstallationTests()
        {
            root = Registry.CurrentUser.CreateSubKey(keyName);
            classes = root.CreateSubKey("Classes");
            addins = root.CreateSubKey("Addins");
            folder = Path.Combine(parent, "AllToOnePdf");
            copies = Path.Combine(parent, "copies");
        }

        public void Dispose()
        {
            addins.Dispose();
            classes.Dispose();
            root.Dispose();
            Registry.CurrentUser.DeleteSubKeyTree(keyName);
            if (Directory.Exists(parent)) Directory.Delete(parent, true);
        }

        private Installation New() => new Installation(folder, copies, classes, addins);
        private static Dictionary<string, byte[]> AddIn() => Program.CarriedFiles();
        private static object Value(RegistryKey key, string path, string name)
        {
            using (var sub = key.OpenSubKey(path)) return sub?.GetValue(name);
        }

        [Fact]
        public void Install_writes_every_file_and_tells_Outlook()
        {
            New().Install(AddIn());

            Assert.Equal(AddIn().Keys.OrderBy(name => name), Directory.GetFiles(folder).Select(Path.GetFileName).OrderBy(name => name));
            Assert.All(AddIn(), file => Assert.Equal(file.Value, File.ReadAllBytes(Path.Combine(folder, file.Key))));
            Assert.Equal(3, Value(addins, "AllToOnePdf.Connect", "LoadBehavior"));
            Assert.Equal("הכול ל-PDF אחד", Value(addins, "AllToOnePdf.Connect", "FriendlyName"));
            Assert.NotNull(Value(addins, "AllToOnePdf.Connect", "Description"));
            Assert.Equal(Id, Value(classes, @"AllToOnePdf.Connect\CLSID", ""));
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
            Assert.Equal("AllToOnePdf.Connect", Value(classes, key, "Class"));
            Assert.Equal(typeof(Connect).Assembly.FullName, Value(classes, key, "Assembly"));
            Assert.Equal("v4.0.30319", Value(classes, key, "RuntimeVersion"));
            var codeBase = new Uri((string)Value(classes, key, "CodeBase"));
            Assert.Equal(Path.Combine(folder, "AllToOnePdf.dll"), codeBase.LocalPath);
            Assert.Equal("AllToOnePdf.Connect", Value(classes, place + Id + @"\ProgId", ""));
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
            Assert.Null(classes.OpenSubKey("AllToOnePdf.Connect"));
            Assert.Null(classes.OpenSubKey(@"CLSID\" + Id));
            Assert.Null(classes.OpenSubKey(@"WOW6432Node\CLSID\" + Id));
            Assert.NotNull(classes.OpenSubKey(@"CLSID\{00000000-0000-0000-0000-000000000001}"));
        }

        [Fact]
        public void A_removal_that_failed_can_be_done_again()
        {
            New().Install(AddIn());
            using (new FileStream(Path.Combine(folder, "PdfMaker.dll"), FileMode.Open, FileAccess.Read, FileShare.None))
                Assert.ThrowsAny<IOException>(() => New().Remove());
            Assert.True(New().IsInstalled);
            New().Remove();
            Assert.False(Directory.Exists(folder));
            Assert.False(New().IsInstalled);
        }

        [Fact]
        public void The_setup_file_carries_the_add_in_and_all_it_needs()
        {
            Assert.Equal(new[]
            {
                "AllToOnePdf.dll", "LICENSES.txt", "Microsoft.Bcl.AsyncInterfaces.dll", "Microsoft.Extensions.DependencyInjection.Abstractions.dll",
                "Microsoft.Extensions.Logging.Abstractions.dll", "PdfMaker.dll", "PdfMaker.dll.config", "PdfSharp.dll", "PdfSharp.Shared.dll", "PdfSharp.System.dll",
                "System.Buffers.dll", "System.Memory.dll", "System.Numerics.Vectors.dll", "System.Runtime.CompilerServices.Unsafe.dll",
                "System.Security.Cryptography.Pkcs.dll", "System.Threading.Tasks.Extensions.dll",
            }.OrderBy(name => name), AddIn().Keys.OrderBy(name => name));
            Assert.Equal(File.ReadAllBytes(typeof(Connect).Assembly.Location), AddIn()["AllToOnePdf.dll"]);
        }

        [Fact]
        public void The_license_file_names_every_library_of_others()
        {
            var licenses = System.Text.Encoding.UTF8.GetString(AddIn()["LICENSES.txt"]);
            foreach (var library in AddIn().Keys.Where(name => name.EndsWith(".dll") && name != "AllToOnePdf.dll" && name != "PdfMaker.dll"))
                Assert.Contains(library, licenses);
            Assert.Contains("empira Software GmbH", licenses);
            Assert.Contains(".NET Foundation and Contributors", licenses);
        }

        [Fact]
        public void An_update_deletes_files_that_only_the_older_version_had()
        {
            New().Install(AddIn());
            var old = Path.Combine(folder, "PdfSharp.Old.dll");
            File.WriteAllText(old, "old");
            File.WriteAllText(Path.Combine(folder, "PdfMaker.dll"), "old");
            New().Install(AddIn());
            Assert.False(File.Exists(old));
            Assert.Equal(AddIn()["PdfMaker.dll"], File.ReadAllBytes(Path.Combine(folder, "PdfMaker.dll")));
        }

        // The outside program loads the add-in by its path, the way Outlook does.
        [Fact]
        public void The_installed_copy_makes_a_pdf()
        {
            New().Install(AddIn());
            var photo = Path.Combine(parent, "photo.jpg");
            Samples.SavePhoneJpg(photo, 6);
            var result = Path.Combine(parent, "result.pdf");
            OutsideProgramTests.Run(folder, result, photo);
            using (var pdf = PdfSharp.Pdf.IO.PdfReader.Open(result, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import))
                Assert.Equal(1, pdf.PageCount);
        }

        [Fact]
        public void Remove_deletes_copies_of_attachments_that_stayed_behind()
        {
            New().Install(AddIn());
            var copy = Path.Combine(Directory.CreateDirectory(Path.Combine(copies, "1")).FullName, "1");
            File.WriteAllText(copy, "a document");
            File.SetAttributes(copy, FileAttributes.ReadOnly);
            New().Remove();
            Assert.False(Directory.Exists(copies));
        }

        [Fact]
        public void Remove_without_installation_does_nothing() => New().Remove();
    }
}
