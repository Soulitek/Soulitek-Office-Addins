using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using PdfSharp.Pdf.IO;
using Xunit;

namespace AllToOnePdf.Tests
{
    /// <summary>The add-in inside another program, 32-bit, loaded the way Outlook loads it.</summary>
    public class OutsideProgramTests : IDisposable
    {
        private static readonly string Here = Path.GetDirectoryName(new Uri(typeof(OutsideProgramTests).Assembly.CodeBase).LocalPath);
        private readonly string folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "AllToOnePdfTests-" + Guid.NewGuid())).FullName;

        public void Dispose() => Directory.Delete(folder, true);

        [Fact]
        public void It_makes_a_pdf_and_leaves_no_library_behind()
        {
            string photo = Path.Combine(folder, "1"), pdf = Path.Combine(folder, "2"), result = Path.Combine(folder, "result.pdf");
            Samples.SavePhoneJpg(photo, 6);
            new SamplePdf().Page("hello").Save(pdf);

            var output = Run(Here, result, photo, pdf, Samples.Heic("turned-as-iphone"));

            Assert.Contains("1: None", output);
            Assert.Contains("2: None", output);
            Assert.Contains("turned-as-iphone.heic: None", output);
            Assert.Contains("bits: 32", output);
            Assert.Contains("PdfMaker", output);
            Assert.DoesNotContain("PdfSharp", output);
            Assert.DoesNotContain("PresentationCore", output);
            using (var made = PdfReader.Open(result, PdfDocumentOpenMode.Import))
                Assert.Equal(3, made.PageCount);
        }

        // Twenty photos of 12 megapixels are 700 MB when they are all open.
        [Fact]
        public void Many_large_photos_do_not_fill_the_memory()
        {
            string photo = Path.Combine(folder, "photo"), result = Path.Combine(folder, "result.pdf");
            using (var picture = Samples.Corners(4000, 3000))
            {
                var random = new Random(1);
                using (var paint = Graphics.FromImage(picture))
                    for (var i = 0; i < 20000; i++)
                        paint.FillRectangle(random.Next(2) == 0 ? Brushes.Black : Brushes.Gray, random.Next(4000), random.Next(3000), 12, 5);
                Samples.SaveJpg(picture, photo);
            }

            var output = Run(Here, result, Enumerable.Repeat(photo, 20).ToArray());

            Assert.Equal(20, Regex.Matches(output, "photo: None").Count);
            Assert.InRange(int.Parse(Regex.Match(output, "peak MB: ([0-9]+)").Groups[1].Value), 1, 300);
        }

        internal static string Run(string addIn, string result, params string[] files)
        {
            var quoted = new[] { addIn, result }.Concat(files).Select(file => '"' + file + '"');
            var start = new ProcessStartInfo(Path.Combine(Here, "OutsideProgram.exe"), string.Join(" ", quoted))
            {
                UseShellExecute = false,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                CreateNoWindow = true,
                WorkingDirectory = Path.GetTempPath(),
            };
            using (var program = Process.Start(start))
            {
                var errors = program.StandardError.ReadToEndAsync();
                var output = program.StandardOutput.ReadToEnd();
                program.WaitForExit();
                Assert.True(program.ExitCode == 0, output + errors.Result);
                return output;
            }
        }
    }
}
