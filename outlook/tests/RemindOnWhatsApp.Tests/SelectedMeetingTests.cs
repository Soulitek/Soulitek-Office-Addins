using System;
using System.Linq;
using System.Runtime.InteropServices;
using ReplyOnWhatsApp.Tests;
using Xunit;

namespace RemindOnWhatsApp.Tests
{
    public class SelectedMeetingTests
    {
        private static MeetingData Read(object window) => SelectedMeeting.Read(window);
        private static MeetingData ReadSelected(FakeMeeting meeting) => Read(new FakeMainWindow(meeting));
        private static string[] Others(FakeMeeting meeting) =>
            ReadSelected(meeting).Others.Select(other => other.Name + " " + other.Address).ToArray();

        [Fact]
        public void Reads_the_selected_meeting()
        {
            var meeting = ReadSelected(new FakeMeeting { AllDayEvent = true });
            Assert.Equal(new DateTime(2026, 12, 23, 10, 0, 0), meeting.Start);
            Assert.Equal(new DateTime(2026, 12, 23, 11, 0, 0), meeting.End);
            Assert.True(meeting.AllDay);
            Assert.False(meeting.Cancelled);
            Assert.False(meeting.WholeSeries);
            Assert.Equal("דנה 050-1234567", meeting.Subject);
            Assert.Equal("הרצל 10, רעננה", meeting.Location);
            Assert.Equal("להביא חוזה", meeting.Notes);
            Assert.Empty(meeting.Others);
        }

        [Fact]
        public void Reads_an_open_meeting() =>
            Assert.Equal("דנה 050-1234567", Read(new FakeMailWindow { CurrentItem = new FakeMeeting() }).Subject);

        [Fact]
        public void Nothing_selected() => Assert.Null(Read(new FakeMainWindow()));

        [Fact]
        public void Two_meetings_selected() => Assert.Null(Read(new FakeMainWindow(new FakeMeeting(), new FakeMeeting())));

        [Fact]
        public void A_view_without_a_list() => Assert.Null(Read(new FakeMainWindow { NoSelection = true }));

        [Fact]
        public void An_email_is_not_a_meeting()
        {
            Assert.Null(Read(new FakeMainWindow(new FakeMail())));
            Assert.Null(Read(new FakeMailWindow { CurrentItem = new FakeMail() }));
        }

        [Theory]
        [InlineData(0, false)]
        [InlineData(1, true)]
        [InlineData(2, false)]
        [InlineData(3, false)]
        public void Only_a_whole_series_is_a_series(int state, bool expected)
        {
            var meeting = ReadSelected(new FakeMeeting { RecurrenceState = state, Start = new DateTime(2026, 12, 30, 10, 0, 0) });
            Assert.Equal(expected, meeting.WholeSeries);
            Assert.Equal(new DateTime(2026, 12, 30, 10, 0, 0), meeting.Start);
        }

        [Theory]
        [InlineData(0, false)]
        [InlineData(1, false)]
        [InlineData(3, false)]
        [InlineData(5, true)]
        [InlineData(7, true)]
        public void Cancelled(int status, bool expected) => Assert.Equal(expected,
            ReadSelected(new FakeMeeting { MeetingStatus = status, OrganizerEntry = new FakeAddress { Address = "dana@x.co.il" } }).Cancelled);

        [Fact]
        public void Empty_fields_and_unreadable_notes()
        {
            var meeting = ReadSelected(new FakeMeeting { Subject = null, Location = null, Encrypted = true });
            Assert.Equal("", meeting.Notes);
            Assert.Equal("", ReadSelected(new FakeMeeting { Text = null }).Notes);
        }

        [Fact]
        public void The_user_and_rooms_are_not_attendees() => Assert.Equal(new[] { "דנה כהן dana@x.co.il" }, Others(new FakeMeeting
        {
            MeetingStatus = 1,
            Recipients = new FakeList(FakeRecipient.Of("איתן", "eitan@X.co.il"), FakeRecipient.Of("דנה כהן", "dana@x.co.il"),
                FakeRecipient.Of("איתן", "second@x.co.il", 2), FakeRecipient.Of("חדר ישיבות", "room@x.co.il", 3))
        }));

        // An address that Outlook does not list in the accounts, like an alias.
        [Fact]
        public void The_organizer_of_the_users_own_meeting_is_the_user() => Assert.Equal(new[] { "דנה כהן dana@x.co.il" }, Others(new FakeMeeting
        {
            MeetingStatus = 1,
            Recipients = new FakeList(FakeRecipient.Of("איתן", "alias@x.co.il", 0), FakeRecipient.Of("דנה כהן", "dana@x.co.il"))
        }));

        // Otherwise, after a meeting from a series is moved, Outlook can give the old hour on the next click.
        [Fact]
        public void The_meeting_is_released_after_reading()
        {
            // Any real COM object will do. This one is not a meeting, so reading it also fails in the middle.
            dynamic item = Activator.CreateInstance(Type.GetTypeFromProgID("Scripting.Dictionary"));
            Assert.ThrowsAny<Exception>(() => { Read(new FakeMailWindow { CurrentItem = item }); });
            Assert.Throws<InvalidComObjectException>(() => { var count = item.Count; });
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void The_organizer_of_a_received_meeting_is_there_once(bool alsoRecipient) => Assert.Equal(new[] { "דנה כהן dana@x.co.il" }, Others(new FakeMeeting
        {
            MeetingStatus = 3, Organizer = "דנה כהן", OrganizerEntry = new FakeAddress { Name = "דנה כהן", Address = "dana@x.co.il" },
            Recipients = alsoRecipient
                ? new FakeList(FakeRecipient.Of("דנה כהן", "dana@x.co.il", 0), FakeRecipient.Of("איתן", "eitan@x.co.il"))
                : new FakeList(FakeRecipient.Of("איתן", "eitan@x.co.il"))
        }));

        // Without this, the message for the organizer would start with the name of someone else.
        [Fact]
        public void An_organizer_without_an_address_still_counts() => Assert.Equal(new[] { "יוסי yossi@x.co.il", "דנה כהן " }, Others(new FakeMeeting
        {
            MeetingStatus = 3, Organizer = "דנה כהן",
            Recipients = new FakeList(FakeRecipient.Of("איתן", "eitan@x.co.il"), FakeRecipient.Of("יוסי", "yossi@x.co.il"))
        }));

        [Fact]
        public void An_Exchange_attendee_gives_the_normal_address()
        {
            var dana = FakeRecipient.Of("דנה כהן", "/O=ORG/CN=DANA");
            dana.Entry.Type = "EX";
            dana.Entry.User = new FakeExchangeUser { PrimarySmtpAddress = "dana@org.co.il" };
            var left = FakeRecipient.Of("יוסי", "/O=ORG/CN=YOSSI");
            left.Entry.Type = "EX";
            Assert.Equal(new[] { "דנה כהן dana@org.co.il", "יוסי /O=ORG/CN=YOSSI" },
                Others(new FakeMeeting { MeetingStatus = 1, Recipients = new FakeList(dana, left) }));
        }

        [Fact]
        public void An_attendee_that_Outlook_did_not_recognise() => Assert.Equal(new[] { "דנה " },
            Others(new FakeMeeting { MeetingStatus = 1, Recipients = new FakeList(new FakeRecipient { Name = "דנה" }) }));

        [Fact]
        public void Huge_notes_do_not_freeze_Outlook() =>
            Assert.Equal(100000, ReadSelected(new FakeMeeting { Text = new string('5', 3000000) }).Notes.Length);
    }
}
