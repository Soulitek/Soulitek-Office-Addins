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
        [InlineData("> On 22 Dec 2026, at 14:32, Eitan <e@x.co.il> wrote:\r\n> \r\n> 054-1111111")]
        [InlineData("> ב-22 בדצמ׳ 2026, בשעה 14:32, Eitan <e@x.co.il> כתב/ה:\r\n> 054-1111111")]
        [InlineData("> From: Eitan\r\n> Sent: Monday\r\n> 054-1111111")]
        [InlineData(">> 054-1111111")]
        [InlineData("ב-יום שלישי, 22 בדצמבר 2026 בשעה 14:32:05 GMT+2, Eitan <e@x.co.il> כתב/ה:\r\n054-1111111")]
        [InlineData("ביום ג׳, 22 בדצמ׳ 2026 ב-14:32 מאת Eitan <e@x.co.il>:\r\n054-1111111")]
        [InlineData("On Tuesday, December 22, 2026 at 02:32:05 PM GMT+2,\r\nEitan From Somewhere\r\n<e@x.co.il> wrote:\r\n054-1111111")]
        [InlineData("---- On Tue, 22 Dec 2026 14:32:05 +0200 Eitan <e@x.co.il> wrote ----\r\n054-1111111")]
        [InlineData("От: Eitan\r\nОтправлено: Monday\r\n054-1111111")]
        public void Quoted_part_is_cut_off(string quoted)
        {
            Assert.Equal(Mine.Trim(), MailText.NewestPart(Mine + quoted).Trim());
            Assert.Equal("", MailText.NewestPart(quoted).Trim());
        }

        [Theory]
        [InlineData("מאת: דנה\r\nשלום לך\r\n050-1234567")]
        [InlineData("On Monday we meet.\r\n050-1234567")]
        [InlineData("בתאריך 5.1 נפגש עם:\r\nיוסי 050-1234567")]
        [InlineData("יוסי כתב:\r\nהנייד שלי 050-1234567")]
        [InlineData("")]
        public void Text_without_a_quote_stays_whole(string body) => Assert.Equal(body, MailText.NewestPart(body));

        [Theory]
        [InlineData("ביום חמישי נדבר, דנה 050-1234567\r\nב-22 בדצמ׳ 2026, בשעה 14:32, Eitan\r\n<e@x.co.il> כתב/ה:\r\n054-1111111", "ביום חמישי נדבר, דנה 050-1234567")]
        [InlineData("On Monday, Dana 050-1234567\r\nOn Tue, Dec 22, 2026 at 2:32 PM Eitan <e@x.co.il> wrote:\r\n054-1111111", "On Monday, Dana 050-1234567")]
        public void The_line_before_the_quote_is_kept(string body, string expected) =>
            Assert.Equal(expected, MailText.NewestPart(body).Trim());

        // The click runs inside Outlook, so a strange email must not freeze it.
        [Fact]
        public void Strange_emails_do_not_take_long()
        {
            string Many(string part) => string.Concat(System.Linq.Enumerable.Repeat(part, 2000000 / part.Length));
            var clock = System.Diagnostics.Stopwatch.StartNew();
            foreach (var body in new[] { Many("050-1234567 "), "בתאריך " + Many("מאת "), Many("From:\n"), Many("On 5.1\n"), Many("5 "), Many("+1 2-") })
                PhoneNumbers.Find(MailText.NewestPart(body));
            Assert.True(clock.ElapsedMilliseconds < 5000, clock.Elapsed.ToString());
        }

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
        [InlineData("הנהלת חשבונות", "הצעה", "היי, לגבי המייל \"הצעה\":")]
        [InlineData("מזכירות בית הספר", "הצעה", "היי, לגבי המייל \"הצעה\":")]
        [InlineData("מחלקת גבייה", "הצעה", "היי, לגבי המייל \"הצעה\":")]
        [InlineData("בנק הפועלים", "הצעה", "היי, לגבי המייל \"הצעה\":")]
        [InlineData("עיריית רעננה", "הצעה", "היי, לגבי המייל \"הצעה\":")]
        [InlineData("Accounting Dept", "הצעה", "היי, לגבי המייל \"הצעה\":")]
        [InlineData("No Reply", "הצעה", "היי, לגבי המייל \"הצעה\":")]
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
