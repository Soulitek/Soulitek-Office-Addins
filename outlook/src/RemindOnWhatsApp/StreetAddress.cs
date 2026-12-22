using System;
using System.Linq;
using System.Text.RegularExpressions;
using ReplyOnWhatsApp;

namespace RemindOnWhatsApp
{
    /// <summary>The location of a meeting is free text: a street, a room, a link or nothing. Only a street gets a Waze link.</summary>
    internal static class StreetAddress
    {
        // The address is in the chat link twice, and once encoded two times. A longer one makes a link that Windows does not open.
        private const int AddressLength = 80;

        private static readonly Regex Online = new Regex(
            @"://|www\.|@|zoom|teams|meet|webex|skype|whatsapp|online|phone|זום|טימס|וואטסאפ|אונליין|שיחת", RegexOptions.IgnoreCase);

        // PhoneNumbers finds only numbers that can have WhatsApp. Here every phone number counts, also "09-7654321".
        private static readonly Regex Phone = new Regex(@"(?<![0-9])0(?:[-. ]?[0-9]){8,}|\+[0-9]|(?<![0-9])1[-. ]?[78]00");

        // "הרצל 10" or "10 Herzl". Not an hour (10:00) or a date (23.12).
        private static readonly Regex HouseNumber = new Regex(
            @"(?<word>[\p{L}'""״׳]{2,}) (?<number>[1-9][0-9]{0,2})(?![0-9]|[:.][0-9])" +
            @"|(?<![0-9:.])(?<number>[1-9][0-9]{0,2}) (?<word>[A-Za-z]{3,})");

        private static readonly string[] NotAStreet =
        {
            "חדר", "ישיבות", "ישיבה", "דיונים", "קומה", "משרד", "אולם", "כיתה", "דירה", "כניסה", "בניין", "בנין", "מבנה", "מגדל",
            "שער", "עמדה", "סניף", "שלוחה", "שעה", "יום", "תאריך", "טלפון", "נייד",
            "Room", "Floor", "Suite", "Office", "Building", "Bldg", "Apt", "Gate", "Hall", "Desk", "Ext", "Conference"
        };

        /// <summary>The address, or null when the location does not look like one.</summary>
        public static string From(string location)
        {
            var address = Regex.Replace(PlainText.WithoutDirectionMarks(location), @"\s+", " ").Trim();
            if (address.Length > AddressLength || Online.IsMatch(address) || Phone.IsMatch(address) || PhoneNumbers.Find(address).Count > 0) return null;
            return HouseNumber.Matches(address).Cast<Match>().Any(match => IsStreet(address, match)) ? address : null;
        }

        // "חדר ישיבות גדול 2" and "חדר מס' 2" are rooms too, so everything from the last comma up to the number is checked.
        private static bool IsStreet(string address, Match match)
        {
            var word = match.Groups["word"];
            var before = address.Substring(0, word.Index + word.Length).Split(',').Last();
            return !before.Split(' ').Any(part => IsNotAStreet(part) || Regex.IsMatch(part, "^[בלמה]") && IsNotAStreet(part.Substring(1)));
        }

        private static bool IsNotAStreet(string word) => NotAStreet.Contains(word.Trim('.', ':', '-', '(', ')'), StringComparer.OrdinalIgnoreCase);

        /// <summary>The address search from Waze's documentation.</summary>
        public static string WazeLink(string address) => "https://waze.com/ul?q=" +
            // EscapeDataString can leave these, and WhatsApp may end the link there.
            Regex.Replace(Uri.EscapeDataString(address), @"[!*'()]", mark => "%" + ((int)mark.Value[0]).ToString("X2"));
    }
}
