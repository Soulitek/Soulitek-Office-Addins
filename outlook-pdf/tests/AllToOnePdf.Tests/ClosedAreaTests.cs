using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using PdfMaker;
using Xunit;

namespace AllToOnePdf.Tests
{
    public class ClosedAreaTests
    {
        private static readonly string Folder = Path.GetDirectoryName(new Uri(typeof(ClosedArea).Assembly.CodeBase).LocalPath);

        [Fact]
        public void It_works_in_an_area_of_its_own()
        {
            using (var area = new ClosedArea())
            {
                Assert.True(System.Runtime.Remoting.RemotingServices.IsTransparentProxy(area.Maker));
                Assert.Equal(Problem.NotSupported, area.Maker.Look(typeof(ClosedArea).Assembly.Location).Problem);
            }
        }

        [Fact]
        public void After_closing_the_area_is_gone()
        {
            var area = new ClosedArea();
            var maker = area.Maker;
            area.Dispose();
            Assert.Throws<AppDomainUnloadedException>(() => maker.Look("1"));
        }

        [Fact]
        public void A_missing_file_is_damaged_and_not_an_error()
        {
            using (var area = new ClosedArea())
                Assert.Equal(Problem.Damaged, area.Maker.Look(Path.Combine(Folder, "no such file")).Problem);
        }

        // 6.5.0 and later is AGPL or paid.
        [Fact]
        public void Pdfsharp_is_the_version_with_the_mit_license()
        {
            Assert.Equal(new Version(6, 2, 4, 0), AssemblyName.GetAssemblyName(Path.Combine(Folder, "PdfSharp.dll")).Version);
        }

        [Fact]
        public void The_unneeded_files_of_the_library_are_left_out()
        {
            Assert.Equal(new[] { "PdfSharp.Shared.dll", "PdfSharp.System.dll", "PdfSharp.dll" },
                Directory.GetFiles(Folder, "PdfSharp*.dll").Select(Path.GetFileName).OrderBy(name => name, StringComparer.Ordinal));
        }

        [Fact]
        public void Every_file_that_the_maker_needs_is_there()
        {
            var checkedFiles = new HashSet<string>();
            var missing = new List<string>();
            Check("PdfMaker", checkedFiles, missing);
            Assert.Empty(missing);
            Assert.Contains("PdfSharp.Shared", checkedFiles);
        }

        private static void Check(string name, HashSet<string> done, List<string> missing)
        {
            if (!done.Add(name))
                return;
            var file = Path.Combine(Folder, name + ".dll");
            foreach (var needed in Assembly.ReflectionOnlyLoad(File.ReadAllBytes(file)).GetReferencedAssemblies())
            {
                if (File.Exists(Path.Combine(Folder, needed.Name + ".dll")))
                    Check(needed.Name, done, missing);
                else if (!PartOfWindows(needed.Name))
                    missing.Add(name + " needs " + needed.FullName);
            }
        }

        private static bool PartOfWindows(string name)
        {
            var net = RuntimeEnvironment.GetRuntimeDirectory();
            return File.Exists(Path.Combine(net, name + ".dll")) || File.Exists(Path.Combine(net, "WPF", name + ".dll"));
        }
    }
}
