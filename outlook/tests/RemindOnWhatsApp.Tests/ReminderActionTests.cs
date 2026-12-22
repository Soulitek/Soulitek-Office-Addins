using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ReplyOnWhatsApp;
using Xunit;

namespace RemindOnWhatsApp.Tests
{
    public sealed class ReminderActionTests : IDisposable
    {
        private const string DanaNumber = "972501234567", YossiNumber = "972527654321";
        private static readonly DateTime Now = new DateTime(2026, 12, 22, 9, 0, 0); // Tuesday
        private static readonly Attendee Dana = new Attendee { Name = "דנה כהן", Address = "dana@x.co.il" };
        private static readonly Attendee Yossi = new Attendee { Name = "יוסי לוי", Address = "yossi@x.co.il" };

        private readonly string folder = Path.Combine(Path.GetTempPath(), "ReminderAction " + Guid.NewGuid().ToString("N"));
        private readonly List<string> opened = new List<string>(), told = new List<string>();
        private IList<FoundNumber> askedWith;
        private string askedRemembered;
        private readonly NumberStore store;

        public ReminderActionTests() => store = new NumberStore(Path.Combine(folder, "numbers.txt"));

        public void Dispose()
        {
            if (Directory.Exists(folder)) Directory.Delete(folder, true);
        }

        private void Run(MeetingData meeting, string answer = null, NumberStore other = null) => new ReminderAction(other ?? store, (found, remembered) =>
        {
            askedWith = found;
            askedRemembered = remembered;
            return answer;
        }, opened.Add, told.Add, appInstalled: true, now: Now).Run(meeting);

        private static MeetingData Meeting(string subject = "פגישה", string location = "", string notes = "", params Attendee[] others) => new MeetingData
        {
            Start = new DateTime(2026, 12, 23, 10, 0, 0), End = new DateTime(2026, 12, 23, 11, 0, 0),
            Subject = subject, Location = location, Notes = notes, Others = others.ToList()
        };

        private static string Link(string number, string greeting) => $"whatsapp://send?phone={number}&text=" +
            Uri.EscapeDataString(greeting + "תזכורת לפגישה שלנו מחר, יום רביעי 23.12, ב-10:00.");

        [Theory]
        [InlineData("דנה 050-1234567", "", "", DanaNumber)]
        [InlineData("דנה", "נייד 050-1234567", "", DanaNumber)]
        [InlineData("דנה", "", "להביא חוזה\r\nנייד 050-1234567", DanaNumber)]
        [InlineData("דנה 050-1234567", "", "050-1234567\r\nhttps://zoom.us/j/123", DanaNumber)]
        [InlineData("Tom +44 7700 900123", "", "", "447700900123")]
        public void One_number_in_a_meeting_without_attendees_opens_at_once(string subject, string location, string notes, string number)
        {
            Run(Meeting(subject, location, notes));
            Assert.Equal(new[] { Link(number, "היי, ") }, opened);
            Assert.Null(askedWith);
            Assert.Empty(told);
        }

        [Theory]
        [InlineData("Join Zoom Meeting\r\nhttps://zoom.us/j/123\r\nDial by your location\r\n+972 55 330 1762 Israel")]
        [InlineData("Join: www.example.com\r\n050-1234567")]
        [InlineData("תודה\r\nFrom: Eitan\r\nSent: Monday\r\n050-1234567")]
        public void A_number_in_pasted_notes_asks(string notes)
        {
            Run(Meeting("דנה", notes: notes));
            Assert.Single(askedWith);
            Assert.Empty(opened);
        }

        // In text that was sent to a customer, the only number is often the user's own.
        [Theory]
        [InlineData("פגישה 050-1234567", "", "")]
        [InlineData("פגישה", "050-1234567", "")]
        [InlineData("פגישה", "", "נתראה\r\nאיתן 050-1234567")]
        public void One_number_in_a_meeting_with_an_attendee_asks(string subject, string location, string notes)
        {
            Run(Meeting(subject, location, notes, Dana));
            Assert.Equal(new[] { DanaNumber }, askedWith.Select(f => f.Number));
            Assert.Empty(opened);
        }

        [Fact]
        public void Several_numbers_ask_in_order()
        {
            Run(Meeting("שלוש 054-3333333", "אחת 050-1234567", "שתיים 052-7654321\r\nשוב 050-1234567"), answer: YossiNumber);
            Assert.Equal(new[] { "972543333333", DanaNumber, YossiNumber }, askedWith.Select(f => f.Number));
            Assert.Equal("אחת 050-1234567", askedWith[1].Line);
            Assert.Equal(new[] { Link(YossiNumber, "היי, ") }, opened);
        }

        [Fact]
        public void No_number_asks()
        {
            Run(Meeting(), answer: DanaNumber);
            Assert.Empty(askedWith);
            Assert.Equal(new[] { Link(DanaNumber, "היי, ") }, opened);
        }

        [Fact]
        public void Foreign_numbers_in_the_notes_are_dial_in_numbers()
        {
            Run(Meeting("דנה", notes: "+1 346 248 7799 US\r\n+44 7700 900123"));
            Assert.Empty(askedWith);
        }

        [Fact]
        public void One_attendee_gets_a_name_and_is_remembered()
        {
            Run(Meeting(others: Dana), answer: DanaNumber);
            Assert.Null(askedRemembered);
            Assert.Equal(new[] { Link(DanaNumber, "היי דנה, ") }, opened);
            Run(Meeting(others: Dana), answer: null);
            Assert.Equal(DanaNumber, askedRemembered);
        }

        [Fact]
        public void With_several_attendees_it_is_not_known_whose_number_it_is()
        {
            store.Set(Dana.Address, DanaNumber);
            Run(Meeting(others: new[] { Dana, Yossi }), answer: YossiNumber);
            Assert.Null(askedRemembered);
            Assert.Equal(new[] { Link(YossiNumber, "היי, ") }, opened);
            Assert.Equal(DanaNumber, store.Get(Dana.Address));
            Assert.Null(store.Get(Yossi.Address));
        }

        [Fact]
        public void An_attendee_without_an_address_is_not_remembered()
        {
            Run(Meeting(others: new Attendee { Name = "דנה" }), answer: DanaNumber);
            Assert.Equal(new[] { Link(DanaNumber, "היי דנה, ") }, opened);
            Assert.False(Directory.Exists(folder));
        }

        [Fact]
        public void Without_attendees_nothing_is_remembered()
        {
            Run(Meeting(), answer: DanaNumber);
            Assert.Null(askedRemembered);
            Assert.False(Directory.Exists(folder));
        }

        [Fact]
        public void Cancel_does_nothing()
        {
            Run(Meeting(others: Dana), answer: null);
            Assert.Empty(askedWith);
            Assert.Empty(opened);
            Assert.Null(store.Get(Dana.Address));
            Assert.Empty(told);
        }

        [Fact]
        public void The_chat_opens_also_when_remembering_fails()
        {
            Directory.CreateDirectory(folder);
            var file = Path.Combine(folder, "locked.txt");
            using (new FileStream(file, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
                Run(Meeting(others: Dana), answer: DanaNumber, other: new NumberStore(file));
            Assert.Single(opened);
            Assert.Empty(told);
        }

        [Fact]
        public void The_subject_and_the_notes_stay_private()
        {
            Run(Meeting("דנה, חוב 050-1234567", "", "לא לשכוח את התביעה"));
            var link = Uri.UnescapeDataString(Assert.Single(opened));
            Assert.DoesNotContain("חוב", link);
            Assert.DoesNotContain("תביעה", link);
        }

        private void NoChat(MeetingData meeting, string message)
        {
            Run(meeting, answer: DanaNumber);
            Assert.Equal(new[] { message }, told);
            Assert.Null(askedWith);
            Assert.Empty(opened);
        }

        private static MeetingData At(DateTime start, DateTime end, bool allDay = false)
        {
            var meeting = Meeting("050-1234567");
            meeting.Start = start;
            meeting.End = end;
            meeting.AllDay = allDay;
            return meeting;
        }

        [Fact]
        public void Not_one_meeting() => NoChat(null, "בחר פגישה אחת ביומן");

        [Fact]
        public void A_whole_series_also_when_it_began_long_ago()
        {
            var series = At(Now.AddYears(-1), Now.AddYears(-1).AddHours(1));
            series.WholeSeries = true;
            NoChat(series, "בחר פגישה אחת מהסדרה, ולא את כל הסדרה");
        }

        [Fact]
        public void A_cancelled_meeting()
        {
            var meeting = Meeting("050-1234567");
            meeting.Cancelled = true;
            NoChat(meeting, "הפגישה הזאת בוטלה");
        }

        [Fact]
        public void A_meeting_that_ended() => NoChat(At(Now.AddHours(-1), Now.AddMinutes(-1)), "הפגישה הזאת כבר עברה");

        [Fact]
        public void An_all_day_meeting_of_yesterday() =>
            NoChat(At(Now.Date.AddDays(-1), Now.Date, allDay: true), "הפגישה הזאת כבר עברה");

        [Fact]
        public void A_long_event_that_began_before_today() =>
            NoChat(At(Now.Date.AddDays(-1), Now.Date.AddDays(3), allDay: true), "הפגישה הזאת כבר עברה");

        [Fact]
        public void A_meeting_that_just_started()
        {
            Run(At(Now.AddMinutes(-10), Now.AddMinutes(50)));
            Assert.Single(opened);
        }

        [Fact]
        public void An_all_day_meeting_today()
        {
            Run(At(Now.Date, Now.Date.AddDays(1), allDay: true));
            Assert.Contains("היום, יום שלישי 22.12.", Uri.UnescapeDataString(Assert.Single(opened)));
        }
    }
}
