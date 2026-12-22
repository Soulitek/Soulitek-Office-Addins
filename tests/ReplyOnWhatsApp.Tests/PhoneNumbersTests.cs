using System;
using System.Linq;
using Xunit;

namespace ReplyOnWhatsApp.Tests
{
    public class PhoneNumbersTests
    {
        [Theory]
        [InlineData("050-1234567", "972501234567")]
        [InlineData("03-1234567", "97231234567")]
        [InlineData("+44 7700 900123", "447700900123")]
        [InlineData("00972501234567", "972501234567")]
        [InlineData("+972 (0)50-1234567", "972501234567")]
        [InlineData("972501234567", "972501234567")]
        [InlineData("972 0501234567", "972501234567")]
        [InlineData("077-1234567", "972771234567")]
        [InlineData("050-123456", null)]
        [InlineData("050-12345678", null)]
        [InlineData("03-12345678", null)]
        [InlineData("+972 50 123456", null)]
        [InlineData("12345", null)]
        [InlineData("דנה", null)]
        [InlineData("050-1234567 דנה", null)]
        [InlineData("", null)]
        [InlineData(null, null)]
        public void Parse(string typed, string expected) => Assert.Equal(expected, PhoneNumbers.Parse(typed));

        private static string[] Numbers(string text) => PhoneNumbers.Find(text).Select(f => f.Number).ToArray();

        [Theory]
        [InlineData("050-1234567")]
        [InlineData("050 123 4567")]
        [InlineData("(050) 1234567")]
        [InlineData("050.123.4567")]
        [InlineData("0501234567")]
        [InlineData("050–1234567")]
        [InlineData("050־1234567")]
        [InlineData("050\u00A0123\u00A04567")]
        [InlineData("+972-50-1234567")]
        [InlineData("+972 (0)50-1234567")]
        [InlineData("+972 50 123 4567")]
        [InlineData("00972-50-1234567")]
        [InlineData("972501234567")]
        [InlineData("https://wa.me/972501234567")]
        [InlineData("https://wa.me/972501234567?text=hi")]
        [InlineData("נייד:050-1234567, משרד 03-7654321")]
        [InlineData("נייד 050-1234567 <tel:0501234567>")]
        public void Finds_an_Israeli_mobile(string text) => Assert.Equal(new[] { "972501234567" }, Numbers(text));

        [Theory]
        [InlineData('\u200E')]
        [InlineData('\u200F')]
        [InlineData('\u202A')]
        [InlineData('\u202C')]
        [InlineData('\u2066')]
        public void Finds_a_number_with_direction_marks_inside(char mark) =>
            Assert.Equal(new[] { "972501234567" }, Numbers($"נייד: {mark}05{mark}0-123{mark}4567{mark}"));

        [Theory]
        [InlineData("03-1234567")]
        [InlineData("+972-3-1234567")]
        [InlineData("077-1234567")]
        [InlineData("חשבונית 90501234567")]
        [InlineData("05012345678")]
        [InlineData("חשבון 12-050-1234567")]
        [InlineData("1-800-050-123-4567")]
        [InlineData("1234567-050 7654321-052")]
        [InlineData("ת.ז. 054321987 1.1.2026")]
        [InlineData("https://x.co.il/r?c=a0501234567")]
        [InlineData("https://x.co.il/r?c=0501234567b")]
        [InlineData("050-12345\n67")]
        [InlineData("")]
        [InlineData(null)]
        public void Finds_nothing_in(string text) => Assert.Empty(Numbers(text));

        [Fact]
        public void Dates_are_not_numbers()
        {
            for (var day = new DateTime(2026, 1, 1); day.Year == 2026; day = day.AddDays(1))
                foreach (var text in new[]
                {
                    $"{day:dd.MM.yyyy} 14:00", $"{day:dd.MM.yyyy} - 14:00", $"{day:dd-MM-yyyy} 15:00", $"{day:dd.MM.yy} 10:30-11:30",
                    $"{day:dd.MM.yyyy} - {day.AddDays(3):dd.MM.yyyy}", $"{day:dd.MM.yyyy}-{day.AddDays(3):dd.MM.yyyy}", $"{day:yyyy-MM-dd} 14:00"
                })
                    Assert.True(Numbers(text).Length == 0, text);
        }

        [Fact]
        public void Finds_each_number_once_with_its_line()
        {
            var found = PhoneNumbers.Find("דנה\r\nנייד 050-1234567\r\nיוסי 052-7654321\r\nשוב 050-1234567");
            Assert.Equal(new[] { "972501234567", "972527654321" }, found.Select(f => f.Number));
            Assert.Equal(new[] { "נייד 050-1234567", "יוסי 052-7654321" }, found.Select(f => f.Line));
        }

        [Fact]
        public void Long_line_is_cut_around_the_number()
        {
            var line = PhoneNumbers.Find(new string('א', 200) + " יוסי 052-7654321 " + new string('ב', 200)).Single().Line;
            Assert.Contains("יוסי 052-7654321", line);
            Assert.True(line.Length <= 60, line);
        }

        [Fact]
        public void Long_line_starts_with_a_whole_word() => Assert.Equal(
            "עם יוסי מהמחסן, הוא זמין כל יום עד ארבע בטלפון 052-7654321",
            PhoneNumbers.Find("אפשר לדבר גם עם יוסי מהמחסן, הוא זמין כל יום עד ארבע בטלפון 052-7654321 או במשרד").Single().Line);

        [Theory]
        [InlineData("נייד 052-7654321 של יוסי מהמחסן, הוא זמין כל יום משמונה בבוקר עד ארבע", "נייד 052-7654321 של יוסי מהמחסן, הוא זמין כל יום משמונה")]
        [InlineData("052-7654321,אאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאאא", "052-7654321")]
        public void Long_line_ends_with_a_whole_word(string text, string expected) =>
            Assert.Equal(expected, PhoneNumbers.Find(text).Single().Line);

        [Theory]
        [InlineData("+44 7700 900123", "447700900123")]
        [InlineData("M: +1 (212) 555-1234 | F", "12125551234")]
        [InlineData("https://wa.me/447700900123", "447700900123")]
        public void Finds_a_foreign_number(string text, string expected) => Assert.Equal(new[] { expected }, Numbers(text));

        [Theory]
        [InlineData("972501234567", "050-1234567")]
        [InlineData("97231234567", "03-1234567")]
        [InlineData("972771234567", "077-1234567")]
        [InlineData("447700900123", "+447700900123")]
        public void Display(string number, string expected) => Assert.Equal(expected, PhoneNumbers.Display(number));
    }
}
