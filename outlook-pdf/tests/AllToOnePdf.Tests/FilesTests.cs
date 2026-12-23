using System;
using System.IO;
using Xunit;

namespace AllToOnePdf.Tests
{
    public class FilesTests : IDisposable
    {
        private static readonly DateTime Day = new DateTime(2026, 12, 22, 9, 30, 0);
        private readonly string folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "AllToOnePdfTests-" + Guid.NewGuid())).FullName;

        public void Dispose()
        {
            if (Directory.Exists(folder))
                Directory.Delete(folder, true);
        }

        [Theory]
        [InlineData("דנה כהן", "מסמכים מדנה כהן 2026-12-22.pdf")]
        [InlineData("Dana Cohen", "מסמכים מ-Dana Cohen 2026-12-22.pdf")]
        [InlineData("dana@x.co.il", "מסמכים מ-dana@x.co.il 2026-12-22.pdf")]
        [InlineData("", "מסמכים 2026-12-22.pdf")]
        [InlineData(" ?*. ", "מסמכים 2026-12-22.pdf")]
        [InlineData("דנה: \"כהן\"/בע\"מ", "מסמכים מדנה כהן בעמ 2026-12-22.pdf")]
        [InlineData("\u202Bדנה\u202C\r\n\tכהן\u200F", "מסמכים מדנה כהן 2026-12-22.pdf")]
        public void The_name_has_the_sender_and_the_date(string sender, string name)
        {
            Assert.Equal(name, ResultFile.NameFor(sender, Day));
        }

        [Fact]
        public void A_long_sender_is_cut()
        {
            Assert.Equal("מסמכים מ-" + new string('a', 60) + " 2026-12-22.pdf", ResultFile.NameFor(new string('a', 300), Day));
        }

        [Fact]
        public void An_existing_file_is_never_replaced()
        {
            foreach (var number in new[] { "1", "2", "3" })
                File.WriteAllText(Path.Combine(folder, "made" + number), number);

            Assert.Equal(Path.Combine(folder, "a.pdf"), ResultFile.Keep(Path.Combine(folder, "made1"), folder, "a.pdf"));
            Assert.Equal(Path.Combine(folder, "a (2).pdf"), ResultFile.Keep(Path.Combine(folder, "made2"), folder, "a.pdf"));
            Assert.Equal(Path.Combine(folder, "a (3).pdf"), ResultFile.Keep(Path.Combine(folder, "made3"), folder, "a.pdf"));
            Assert.Equal("1", File.ReadAllText(Path.Combine(folder, "a.pdf")));
            Assert.False(File.Exists(Path.Combine(folder, "made1")));
        }

        [Fact]
        public void A_folder_that_is_not_there_is_an_error()
        {
            File.WriteAllText(Path.Combine(folder, "made"), "1");
            Assert.ThrowsAny<IOException>(() => ResultFile.Keep(Path.Combine(folder, "made"), Path.Combine(folder, "none"), "a.pdf"));
        }

        [Fact]
        public void Downloads_is_a_real_folder()
        {
            Assert.True(Directory.Exists(ResultFile.Downloads()));
        }

        [Fact]
        public void The_work_folder_is_deleted_at_the_end()
        {
            string path;
            using (var work = new WorkFolder(folder))
            {
                path = work.Path;
                Assert.StartsWith(folder, path);
                File.WriteAllText(Path.Combine(path, "1"), "content");
                File.SetAttributes(Path.Combine(path, "1"), FileAttributes.ReadOnly);
            }
            Assert.False(Directory.Exists(path));
        }

        [Fact]
        public void A_file_that_is_still_open_is_not_an_error_and_is_deleted_later()
        {
            var work = new WorkFolder(folder);
            using (File.Create(Path.Combine(work.Path, "1")))
                work.Dispose();
            Assert.True(Directory.Exists(work.Path));

            WorkFolder.DeleteLeftovers(folder);
            Assert.False(Directory.Exists(work.Path));
        }

        [Fact]
        public void Nothing_left_over_is_not_an_error()
        {
            WorkFolder.DeleteLeftovers(Path.Combine(folder, "none"));
        }
    }
}
