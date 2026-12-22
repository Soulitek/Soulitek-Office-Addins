using Xunit;

namespace ReplyOnWhatsApp.Tests
{
    public class MailTextTests
    {
        private const string Mine = "שלום\r\nדנה 050-1234567\r\n";

        [Theory]
        [InlineData("From: Eitan <e@x.co.il>\r\nSent: Monday\r\nTo: Dana\r\n054-1111111")]
        [InlineData("מאת: איתן\r\nנשלח: יום שני\r\nאל: דנה\r\n054-1111111")]
        [InlineData("\u200Fמאת: איתן\r\n\u200Fתאריך: יום שני\r\n054-1111111")]
        [InlineData("*From:* Eitan\r\n*Date:* Monday\r\n054-1111111")]
        [InlineData("-----Original Message-----\r\n054-1111111")]
        [InlineData("-----הודעה מקורית-----\r\n054-1111111")]
        [InlineData("---------- Forwarded message ---------\r\n054-1111111")]
        [InlineData("On Tue, Dec 22, 2026 at 2:32 PM Eitan <e@x.co.il> wrote:\r\n> 054-1111111")]
        [InlineData("On Tue, Dec 22, 2026 at 2:32 PM Eitan\r\n<e@x.co.il> wrote:\r\n> 054-1111111")]
        [InlineData("\u202Bבתאריך יום ג׳, 22 בדצמ׳ 2026 ב-14:32 מאת \u202AEitan\u202C\u200F <\u202Ae@x.co.il\u202C\u200F>:\u202C\r\n054-1111111")]
        [InlineData("\u202Bבתאריך יום ג׳, 22 בדצמ׳ 2026 ב-14:32 מאת Eitan\r\n<e@x.co.il>:\u202C\r\n054-1111111")]
        [InlineData("ב-22 בדצמ׳ 2026, בשעה 14:32, Eitan <e@x.co.il> כתב/ה:\r\n054-1111111")]
        public void Quoted_part_is_cut_off(string quoted)
        {
            Assert.Equal(Mine.Trim(), MailText.NewestPart(Mine + quoted).Trim());
            Assert.Equal("", MailText.NewestPart(quoted).Trim());
        }

        [Theory]
        [InlineData("מאת: דנה\r\nשלום לך\r\n050-1234567")]
        [InlineData("On Monday we meet.\r\n050-1234567")]
        [InlineData("בתאריך 5.1 נפגש עם:\r\nיוסי 050-1234567")]
        [InlineData("")]
        public void Text_without_a_quote_stays_whole(string body) => Assert.Equal(body, MailText.NewestPart(body));

        [Fact]
        public void No_text_at_all() => Assert.Equal("", MailText.NewestPart(null));

        [Theory]
        [InlineData("דנה כהן", "הצעת מחיר", "היי דנה, לגבי המייל \"הצעת מחיר\":")]
        [InlineData("Cohen, Dana", "Quote", "היי Dana, לגבי המייל \"Quote\":")]
        [InlineData("דנה כהן", "RE: השב: FW: הצעת מחיר", "היי דנה, לגבי המייל \"הצעת מחיר\":")]
        [InlineData("דנה כהן", "Re[2]: Fwd: הועבר: הצעה", "היי דנה, לגבי המייל \"הצעה\":")]
        [InlineData("דנה כהן", "", "היי דנה, לגבי המייל שלך:")]
        [InlineData("דנה כהן", "RE: ", "היי דנה, לגבי המייל שלך:")]
        [InlineData("דנה כהן", null, "היי דנה, לגבי המייל שלך:")]
        [InlineData("משרד כהן בע\"מ", "הצעה", "היי, לגבי המייל \"הצעה\":")]
        [InlineData("כהן ושות׳ בע״מ", "הצעה", "היי, לגבי המייל \"הצעה\":")]
        [InlineData("info@x.co.il", "הצעה", "היי, לגבי המייל \"הצעה\":")]
        [InlineData("Support Team", "הצעה", "היי, לגבי המייל \"הצעה\":")]
        [InlineData("Bezeq 199", "הצעה", "היי, לגבי המייל \"הצעה\":")]
        [InlineData("האגודה הישראלית למען הילד", "הצעה", "היי, לגבי המייל \"הצעה\":")]
        [InlineData("", "הצעה", "היי, לגבי המייל \"הצעה\":")]
        [InlineData(null, null, "היי, לגבי המייל שלך:")]
        [InlineData("דנה", "הצעה", "היי דנה, לגבי המייל \"הצעה\":")]
        [InlineData("עו\"ד דנה כהן", "הצעה", "היי דנה, לגבי המייל \"הצעה\":")]
        [InlineData("ד״ר דנה כהן", "הצעה", "היי דנה, לגבי המייל \"הצעה\":")]
        [InlineData("דנה כהן, עו\"ד", "הצעה", "היי דנה, לגבי המייל \"הצעה\":")]
        [InlineData("Dr. Dana Cohen", "הצעה", "היי Dana, לגבי המייל \"הצעה\":")]
        [InlineData("\u200F'דנה כהן'\u200F", "\u200Fהצעה\u200F", "היי דנה, לגבי המייל \"הצעה\":")]
        public void FirstLine(string sender, string subject, string expected) =>
            Assert.Equal(expected, MailText.FirstLine(sender, subject));

        [Fact]
        public void Long_subject_is_cut() => Assert.Equal(
            "היי דנה, לגבי המייל \"" + new string('א', 97) + "...\":",
            MailText.FirstLine("דנה", new string('א', 101)));

        [Fact]
        public void Cutting_does_not_break_an_emoji()
        {
            var line = MailText.FirstLine("דנה", new string('א', 96) + "😀😀😀😀");
            Assert.EndsWith(new string('א', 96) + "...\":", line);
            ChatLink.Build("972501234567", line, appInstalled: true);
        }
    }
}
