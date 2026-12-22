using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ReplyOnWhatsApp;

namespace RemindOnWhatsApp
{
    /// <summary>What happens on a click: check the meeting, find the number, ask when it is not clear, open the chat.</summary>
    internal class ReminderAction
    {
        private readonly NumberStore store;
        private readonly Func<IList<FoundNumber>, string, string> ask;
        private readonly Action<string> open, tell;
        private readonly bool appInstalled;
        private readonly DateTime now;

        /// <param name="ask">Gets the found numbers and the remembered one. Returns the number to open, or null.</param>
        public ReminderAction(NumberStore store, Func<IList<FoundNumber>, string, string> ask, Action<string> open, Action<string> tell, bool appInstalled, DateTime now)
        {
            this.store = store;
            this.ask = ask;
            this.open = open;
            this.tell = tell;
            this.appInstalled = appInstalled;
            this.now = now;
        }

        public void Run(MeetingData meeting)
        {
            var problem = ProblemWith(meeting);
            if (problem != null)
            {
                tell(problem);
                return;
            }

            var inTitle = PhoneNumbers.Find(meeting.Subject + "\n" + meeting.Location);
            // Foreign numbers in the notes are almost always the dial-in numbers of an online meeting.
            var inNotes = PhoneNumbers.Find(meeting.Notes)
                .Where(found => found.Number.StartsWith("972", StringComparison.Ordinal));
            var all = inTitle.Concat(inNotes).GroupBy(found => found.Number).Select(same => same.First()).ToList();

            // Text that was sent to other people can hold the user's own number, and so can pasted notes.
            var clear = meeting.Others.Count == 0 && all.Count == 1 && (inTitle.Count == 1 || !LooksPasted(meeting.Notes));
            // With several attendees it is not known whose number it is.
            var customer = meeting.Others.Count == 1 ? meeting.Others[0] : null;

            var number = clear ? all[0].Number : ask(all, Remembered(customer));
            if (number == null) return;
            open(ChatLink.Build(number, ReminderText.Build(customer?.Name, meeting.Start, meeting.AllDay, meeting.Location, now), appInstalled));
            Remember(customer, number);
        }

        private string ProblemWith(MeetingData meeting) =>
            meeting == null ? "בחר פגישה אחת ביומן"
            // First: the date of a series is the date of its first meeting, so nothing else about it can be checked.
            : meeting.WholeSeries ? "בחר פגישה אחת מהסדרה, ולא את כל הסדרה"
            : meeting.Cancelled ? "הפגישה הזאת בוטלה"
            : meeting.End <= now || meeting.Start.Date < now.Date ? "הפגישה הזאת כבר עברה"
            : null;

        /// <summary>A link or a quoted email: the user did not type these notes.</summary>
        private static bool LooksPasted(string notes) =>
            notes.Contains("://") || notes.Contains("www.") || MailText.NewestPart(notes) != notes;

        // Remembering is only a convenience. When the file cannot be used, the chat still opens.

        private string Remembered(Attendee customer)
        {
            try { return customer == null ? null : store.Get(customer.Address); }
            catch (Exception error) when (error is IOException || error is UnauthorizedAccessException) { return null; }
        }

        private void Remember(Attendee customer, string number)
        {
            try { store.Set(customer?.Address, number); }
            catch (Exception error) when (error is IOException || error is UnauthorizedAccessException) { }
        }
    }
}
