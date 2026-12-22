using System;
using System.Collections.Generic;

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
}
