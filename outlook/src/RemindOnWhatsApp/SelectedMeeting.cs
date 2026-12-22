using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using ReplyOnWhatsApp;

namespace RemindOnWhatsApp
{
    internal class Attendee
    {
        public string Name;
        /// <summary>Null when Outlook does not know it.</summary>
        public string Address;
    }

    internal class MeetingData
    {
        public DateTime Start, End;
        public bool AllDay, Cancelled;
        /// <summary>The whole series and not one meeting from it. Its dates are those of the first meeting.</summary>
        public bool WholeSeries;
        public string Subject, Location, Notes;
        /// <summary>The people in the meeting, without the user and without rooms.</summary>
        public List<Attendee> Others;
    }

    /// <summary>Reads the meeting the user is looking at. Outlook's objects are used through dynamic, so no Office files are needed.</summary>
    internal static class SelectedMeeting
    {
        // Outlook's own values: olInspector, olAppointment, olMeeting, olMeetingReceived, olMeetingCanceled, olMeetingReceivedAndCanceled,
        // olApptMaster, olOrganizer, olResource.
        private const int ItemWindow = 35, Meeting = 26, ByUser = 1, Received = 3, Cancelled = 5, ReceivedAndCancelled = 7,
            Series = 1, Organizer = 0, Room = 3;
        // The click runs inside Outlook, so huge notes must not freeze it.
        private const int NotesLength = 100000;

        /// <summary>The meeting in this Outlook window, or null when there is not exactly one.</summary>
        public static MeetingData Read(dynamic window)
        {
            object item = ItemIn(window);
            try { return item == null ? null : ReadItem(item); }
            // Microsoft: while someone holds a meeting from a series, a new read can give an old copy of it, with the old hour.
            finally { Release(item); }
        }

        private static MeetingData ReadItem(dynamic item)
        {
            if ((int)item.Class != Meeting) return null;
            var status = (int)item.MeetingStatus;
            return new MeetingData
            {
                Start = item.Start, End = item.End, AllDay = item.AllDayEvent,
                Cancelled = status == Cancelled || status == ReceivedAndCancelled,
                WholeSeries = (int)item.RecurrenceState == Series,
                Subject = item.Subject, Location = item.Location, Notes = NotesOf(item), Others = OthersIn(item, status)
            };
        }

        private static object ItemIn(dynamic window)
        {
            if ((int)window.Class == ItemWindow) return window.CurrentItem;
            try
            {
                dynamic selection = window.Selection;
                try { return (int)selection.Count == 1 ? selection.Item(1) : null; }
                finally { Release(selection); }
            }
            catch (Exception)
            {
                // Some views have no list to select from.
                return null;
            }
        }

        private static List<Attendee> OthersIn(dynamic item, int status)
        {
            var people = new List<Attendee>();
            dynamic recipients = item.Recipients;
            for (var i = 1; i <= (int)recipients.Count; i++)
            {
                dynamic recipient = recipients.Item(i);
                var type = (int)recipient.Type;
                if (type != Room && !(type == Organizer && status == ByUser))
                    people.Add(new Attendee { Name = recipient.Name, Address = AddressOfRecipient(recipient) });
                Release(recipient);
            }
            Release(recipients);
            // Outlook does not always list the organizer with the others.
            if (status == Received) people.Add(OrganizerOf(item));

            var own = OwnAddresses(item);
            return people.Where(person => person.Address == null || !own.Contains(person.Address))
                .GroupBy(person => person.Address ?? person.Name, StringComparer.OrdinalIgnoreCase)
                .Select(same => same.First()).ToList();
        }

        private static Attendee OrganizerOf(dynamic item)
        {
            try
            {
                dynamic organizer = item.GetOrganizer();
                return new Attendee { Name = organizer.Name, Address = AddressOf(organizer) };
            }
            catch (Exception)
            {
                return new Attendee { Name = item.Organizer };
            }
        }

        private static string AddressOfRecipient(dynamic recipient)
        {
            try { return AddressOf(recipient.AddressEntry); }
            catch (Exception) { return null; } // A name that Outlook did not recognise.
        }

        private static string AddressOf(dynamic entry)
        {
            string address = entry.Address;
            if ((string)entry.Type != "EX") return address;
            try
            {
                // Inside a company Outlook gives an internal address. The normal one is in the address book.
                return (string)entry.GetExchangeUser().PrimarySmtpAddress ?? address;
            }
            catch (Exception)
            {
                return address;
            }
        }

        private static HashSet<string> OwnAddresses(dynamic item)
        {
            var own = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            dynamic accounts = item.Session.Accounts;
            for (var i = 1; i <= (int)accounts.Count; i++) own.Add((string)accounts.Item(i).SmtpAddress);
            return own;
        }

        private static void Release(object outlookObject)
        {
            if (outlookObject != null && Marshal.IsComObject(outlookObject)) Marshal.ReleaseComObject(outlookObject);
        }

        private static string NotesOf(dynamic item)
        {
            try { return PlainText.Cut((string)item.Body ?? "", NotesLength); }
            catch (Exception) { return ""; } // Encrypted, and cannot be opened here.
        }
    }
}
