using System;
using Xunit;

namespace RemindOnWhatsApp.Tests
{
    public class StreetAddressTests
    {
        [Theory]
        [InlineData("הרצל 10, רעננה", "הרצל 10, רעננה")]
        [InlineData("רחוב הרצל 10א רעננה", "רחוב הרצל 10א רעננה")]
        [InlineData("ז'בוטינסקי 5, תל אביב", "ז'בוטינסקי 5, תל אביב")]
        [InlineData("הרצל 10, קומה 3", "הרצל 10, קומה 3")]
        [InlineData("הרצל 10 קומה 3", "הרצל 10 קומה 3")]
        [InlineData("הרצל 10/3, רעננה 4365006", "הרצל 10/3, רעננה 4365006")]
        [InlineData("בניין הזהב, הרצל 10", "בניין הזהב, הרצל 10")]
        [InlineData("10 Herzl St, Raanana", "10 Herzl St, Raanana")]
        [InlineData("Herzl 10", "Herzl 10")]
        [InlineData("  הרצל   10 ", "הרצל 10")]
        [InlineData("\u200Fהרצל \u200E10\u200E", "הרצל 10")]
        public void A_street_address(string location, string expected) => Assert.Equal(expected, StreetAddress.From(location));

        [Theory]
        [InlineData(null)]
        [InlineData("")]
        [InlineData("רעננה")]
        [InlineData("חדר 2")]
        [InlineData("חדר ישיבות 2")]
        [InlineData("קומה 3")]
        [InlineData("Building 1 Room 1 or Suite 123")]
        [InlineData("Microsoft Teams Meeting")]
        [InlineData("Zoom 123 456 789")]
        [InlineData("זום 10")]
        [InlineData("https://zoom.us/j/123")]
        [InlineData("הרצל 10 או https://zoom.us/j/1")]
        [InlineData("הרצל 10, 050-1234567")]
        [InlineData("טלפון 03-1234567")]
        [InlineData("חדר מס' 2")]
        [InlineData("חדר מספר 2")]
        [InlineData("משרד מספר 305")]
        [InlineData("בחדר 2")]
        [InlineData("נפגשים בקומה 3")]
        [InlineData("קומה מינוס 1")]
        [InlineData("חדר ישיבות גדול 2")]
        [InlineData("Room No 5")]
        [InlineData("בשעה 10")]
        [InlineData("יום רביעי 23/12")]
        [InlineData("הרצל 10, רעננה 09-7654321")]
        [InlineData("הרצל 10, 077 765 4321")]
        [InlineData("הרצל 10, +972 9 765 4321")]
        [InlineData("הרצל 10, 1-700-123-456")]
        [InlineData("שעה 10:00")]
        [InlineData("יום רביעי 23.12")]
        public void Not_a_street_address(string location) => Assert.Null(StreetAddress.From(location));

        [Fact]
        public void An_address_that_is_too_long()
        {
            Assert.NotNull(StreetAddress.From(new string('א', 77) + " 10"));
            Assert.Null(StreetAddress.From(new string('א', 78) + " 10"));
        }

        [Fact]
        public void Waze_link()
        {
            Assert.Equal("https://waze.com/ul?q=Herzl%2010%2C%20Raanana", StreetAddress.WazeLink("Herzl 10, Raanana"));
            // WhatsApp may end a link at a bracket or a quote mark, so they are encoded too.
            const string address = "ז'בוטינסקי 5 (קומה 2)";
            var search = StreetAddress.WazeLink(address).Substring("https://waze.com/ul?q=".Length);
            Assert.Matches("^[A-Za-z0-9%]+$", search);
            Assert.Equal(address, Uri.UnescapeDataString(search));
        }
    }
}
