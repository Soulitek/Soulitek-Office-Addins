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
        [InlineData("12345", null)]
        [InlineData("דנה", null)]
        [InlineData("050-1234567 דנה", null)]
        [InlineData("", null)]
        [InlineData(null, null)]
        public void Parse(string typed, string expected) => Assert.Equal(expected, PhoneNumbers.Parse(typed));
    }
}
