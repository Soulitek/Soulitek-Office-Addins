using System;
using Xunit;

namespace ReplyOnWhatsApp.Tests
{
    public class ChatLinkTests
    {
        [Fact]
        public void Link_for_the_app() => Assert.Equal(
            "whatsapp://send?phone=972501234567&text=%D7%94%D7%99%D7%99%20%26%20%22a%22",
            ChatLink.Build("972501234567", "היי & \"a\"", appInstalled: true));

        [Fact]
        public void Link_for_the_browser() => Assert.Equal(
            "https://wa.me/972501234567?text=a%20b",
            ChatLink.Build("972501234567", "a b", appInstalled: false));

        [Theory]
        [InlineData("972&x=1")]
        [InlineData("1234567")]
        [InlineData("1234567890123456")]
        [InlineData("٩٧٢٥٠١٢٣٤٥٦٧")]
        [InlineData("")]
        [InlineData(null)]
        public void Link_refuses_anything_but_8_to_15_digits(string number) =>
            Assert.Throws<ArgumentException>(() => ChatLink.Build(number, "a", appInstalled: true));
    }
}
