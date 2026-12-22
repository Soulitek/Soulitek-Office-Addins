using System;
using System.IO;
using Xunit;

namespace ReplyOnWhatsApp.Tests
{
    public sealed class NumberStoreTests : IDisposable
    {
        private readonly string folder = Path.Combine(Path.GetTempPath(), "מספרים " + Guid.NewGuid().ToString("N"));
        private string FilePath => Path.Combine(folder, "numbers.txt");
        private NumberStore New() => new NumberStore(FilePath);

        public void Dispose()
        {
            if (Directory.Exists(folder)) Directory.Delete(folder, true);
        }

        [Fact]
        public void Remembers_after_restart()
        {
            New().Set("dana@x.co.il", "972501234567");
            New().Set("yossi@x.co.il", "972527654321");
            Assert.Equal("972501234567", New().Get("dana@x.co.il"));
            Assert.Equal("972527654321", New().Get("yossi@x.co.il"));
            Assert.Null(New().Get("other@x.co.il"));
        }

        [Fact]
        public void Letter_case_of_the_address_does_not_matter()
        {
            New().Set("Dana@X.co.il", "972501234567");
            Assert.Equal("972501234567", New().Get("dana@x.CO.IL"));
        }

        [Fact]
        public void Last_number_wins_and_is_written_once()
        {
            New().Set("dana@x.co.il", "972501234567");
            New().Set("DANA@x.co.il", "972527654321");
            Assert.Equal("972527654321", New().Get("dana@x.co.il"));
            Assert.Single(File.ReadAllLines(FilePath));
        }

        [Fact]
        public void Missing_file_knows_nothing() => Assert.Null(New().Get("dana@x.co.il"));

        [Fact]
        public void Damaged_lines_are_skipped()
        {
            Directory.CreateDirectory(folder);
            File.WriteAllLines(FilePath, new[] { "", "no tab", "bad@x.co.il\tabc", "dana@x.co.il\t972501234567", "\t972501234567" });
            Assert.Equal("972501234567", New().Get("dana@x.co.il"));
            Assert.Null(New().Get("bad@x.co.il"));
            Assert.Null(New().Get(""));
        }

        [Theory]
        [InlineData("")]
        [InlineData(null)]
        public void A_sender_without_an_address_is_not_remembered(string address)
        {
            New().Set(address, "972501234567");
            Assert.Null(New().Get(address));
            Assert.False(File.Exists(FilePath));
        }
    }
}
