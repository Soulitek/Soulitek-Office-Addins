using System;
using ReplyOnWhatsApp.Tests;

namespace RemindOnWhatsApp.Tests
{
    // Stand-ins for Outlook's own calendar objects, with the same names. The rest are in FakeOutlook.cs of the first add-in.

    public class FakeAddress
    {
        public string Name;
        public string Type = "SMTP";
        public string Address;
        public FakeExchangeUser User;
        public FakeExchangeUser GetExchangeUser() => User;
    }

    public class FakeRecipient
    {
        public int Type = 1;
        public string Name;
        public FakeAddress Entry;
        public FakeAddress AddressEntry => Entry ?? throw new InvalidOperationException("not recognised");
        public static FakeRecipient Of(string name, string address, int type = 1) =>
            new FakeRecipient { Name = name, Type = type, Entry = new FakeAddress { Name = name, Address = address } };
    }

    public class FakeMeeting
    {
        public int Class = 26;
        public DateTime Start = new DateTime(2026, 12, 23, 10, 0, 0), End = new DateTime(2026, 12, 23, 11, 0, 0);
        public bool AllDayEvent;
        public int MeetingStatus, RecurrenceState;
        public string Subject = "דנה 050-1234567", Location = "הרצל 10, רעננה", Text = "להביא חוזה";
        public bool Encrypted;
        public string Body => Encrypted ? throw new InvalidOperationException("cannot read") : Text;
        public FakeList Recipients = new FakeList();
        public string Organizer = "איתן";
        public FakeAddress OrganizerEntry;
        public FakeAddress GetOrganizer() => OrganizerEntry ?? throw new InvalidOperationException("not in the address book");
        public FakeSession Session = new FakeSession();
    }
}
