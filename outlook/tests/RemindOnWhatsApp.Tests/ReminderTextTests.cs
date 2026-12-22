using System;
using ReplyOnWhatsApp;
using Xunit;

namespace RemindOnWhatsApp.Tests
{
    public class ReminderTextTests
    {
        private static readonly DateTime Now = new DateTime(2026, 12, 22, 9, 0, 0); // Tuesday

        [Theory]
        [InlineData("2026-12-23 10:00", false, "דנה כהן", "היי דנה, תזכורת לפגישה שלנו מחר, יום רביעי 23.12, ב-10:00.")]
        [InlineData("2026-12-22 17:30", false, null, "היי, תזכורת לפגישה שלנו היום, יום שלישי 22.12, ב-17:30.")]
        [InlineData("2026-12-24 09:05", false, "dana@x.co.il", "היי, תזכורת לפגישה שלנו ביום חמישי 24.12, ב-9:05.")]
        [InlineData("2026-12-24 09:05", false, "Dana Cohen (dana@x.co.il)", "היי Dana, תזכורת לפגישה שלנו ביום חמישי 24.12, ב-9:05.")]
        [InlineData("2026-12-26 00:00", true, null, "היי, תזכורת לפגישה שלנו בשבת 26.12.")]
        [InlineData("2026-12-23 00:00", true, null, "היי, תזכורת לפגישה שלנו מחר, יום רביעי 23.12.")]
        [InlineData("2027-01-03 08:00", false, null, "היי, תזכורת לפגישה שלנו ביום ראשון 3.1, ב-8:00.")]
        public void Without_an_address(string start, bool allDay, string name, string expected) =>
            Assert.Equal(expected, ReminderText.Build(name, DateTime.Parse(start), allDay, "Zoom", Now));

        [Fact]
        public void With_an_address() => Assert.Equal(
            "היי, תזכורת לפגישה שלנו מחר, יום רביעי 23.12, ב-10:00.\n" +
            "כתובת: Herzl 10, Raanana\n" +
            "ניווט בוויז: https://waze.com/ul?q=Herzl%2010%2C%20Raanana",
            ReminderText.Build(null, new DateTime(2026, 12, 23, 10, 0, 0), false, "Herzl 10,  Raanana", Now));

        // Windows does not open a link of more than 2,083 characters.
        [Fact]
        public void The_longest_link_can_be_opened()
        {
            var text = ReminderText.Build(new string('ד', 20), new DateTime(2026, 12, 23, 10, 0, 0), false, new string('א', 77) + " 10", Now);
            Assert.Contains("waze.com", text);
            Assert.InRange(ChatLink.Build("972501234567", text, appInstalled: true).Length, 1, 2082);
        }
    }
}
