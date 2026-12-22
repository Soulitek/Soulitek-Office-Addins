using System;
using System.Globalization;
using System.Text.RegularExpressions;
using ReplyOnWhatsApp;

namespace RemindOnWhatsApp
{
    /// <summary>The message. The subject and the notes of the meeting can be private, so they are never in it.</summary>
    internal static class ReminderText
    {
        private static readonly string[] Days = { "יום ראשון", "יום שני", "יום שלישי", "יום רביעי", "יום חמישי", "יום שישי", "שבת" };

        /// <param name="attendeeName">Null when it is not clear who gets the message.</param>
        public static string Build(string attendeeName, DateTime start, bool allDay, string location, DateTime now)
        {
            // Outlook can show a contact as "Dana Cohen (dana@x.co.il)".
            var name = MailText.FirstName(Regex.Replace(attendeeName ?? "", @"\([^()]*@[^()]*\)", ""));
            var hour = allDay ? "" : ", ב-" + start.ToString("H:mm", CultureInfo.InvariantCulture);
            var text = (name == null ? "היי, " : $"היי {name}, ") + $"תזכורת לפגישה שלנו {Day(start, now)}{hour}.";

            var address = StreetAddress.From(location);
            return address == null ? text : $"{text}\nכתובת: {address}\nניווט בוויז: {StreetAddress.WazeLink(address)}";
        }

        // The date is always there: "מחר" is wrong when the customer reads the message the next day.
        private static string Day(DateTime start, DateTime now)
        {
            var day = $"{Days[(int)start.DayOfWeek]} {start.Day}.{start.Month}";
            return start.Date == now.Date ? "היום, " + day
                : start.Date == now.Date.AddDays(1) ? "מחר, " + day
                : "ב" + day;
        }
    }
}
