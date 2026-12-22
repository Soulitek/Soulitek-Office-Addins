using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace ReplyOnWhatsApp
{
    internal class FoundNumber
    {
        public string Number;
        /// <summary>The text around the number, so the user can tell whose it is.</summary>
        public string Line;
    }

    /// <summary>A number is a string of digits with the country code and no +, like 972501234567.</summary>
    internal static class PhoneNumbers
    {
        private const int LineLength = 60;

        // What people put between digits: spaces, dots, brackets and all kinds of dashes. Never a new line.
        private const string Gap = @"[ \t\u00A0.()\-\u2010-\u2015\u05BE]{0,3}";

        // A wrong number opens a chat with a stranger, so a mobile is found only when it looks like one:
        // 05X is written together, unlike in a date (05.01.2026 14:00). So are the last two digits, unlike in an ID number
        // with another number after it. A digit and a dash before it is a bank account (12-050-1234567), and an English
        // letter next to it is a code in a link.
        private static readonly Regex Pattern = new Regex(
            @"wa\.me/\+?(?<link>[1-9][0-9]{7,14})(?![0-9])" +
            $@"|(?<![0-9+A-Z]|[0-9]-)(?:(?:\+|00)?972{Gap}(?:\(0\){Gap})?0?|0)(?<mobile>5[0-9](?:{Gap}[0-9]){{5}}{Gap}[0-9][0-9])(?![0-9A-Z])" +
            $@"|(?<![0-9])\+(?!972)(?<foreign>[1-9](?:{Gap}[0-9]){{7,14}})(?![0-9])",
            RegexOptions.IgnoreCase);

        /// <summary>Israeli mobiles, wa.me links and foreign numbers with +, in order, each number once.</summary>
        public static List<FoundNumber> Find(string text)
        {
            var clean = PlainText.WithoutDirectionMarks(text);
            return Pattern.Matches(clean).Cast<Match>()
                .Select(match => new FoundNumber { Number = NumberOf(match), Line = LineAround(clean, match) })
                .GroupBy(found => found.Number).Select(same => same.First()).ToList();
        }

        /// <summary>The number the user typed, or null when it is not valid.</summary>
        public static string Parse(string typed)
        {
            typed = PlainText.WithoutDirectionMarks(typed);
            if (!Regex.IsMatch(typed, @"^[0-9+()\-.\s]+$")) return null;
            // (0) is a hint for local callers and is not part of an international number.
            var number = Regex.Replace(typed.Replace("(0)", ""), @"[()\-.\s]", "");

            var israeli = Regex.Match(number, @"^(?:(?:\+|00)?9720?|0)([57][0-9]{8}|[2-489][0-9]{7})$");
            if (israeli.Success) return "972" + israeli.Groups[1].Value;
            var international = Regex.Match(number, @"^(?:\+|00)(?!972)([1-9][0-9]{7,14})$");
            return international.Success ? international.Groups[1].Value : null;
        }

        /// <summary>The number the way an Israeli reads it.</summary>
        public static string Display(string number)
        {
            var israeli = Regex.Match(number, "^972([57][0-9]|[2-9])([0-9]{7})$");
            return israeli.Success ? $"0{israeli.Groups[1].Value}-{israeli.Groups[2].Value}" : "+" + number;
        }

        private static string NumberOf(Match match)
        {
            var written = match.Groups["link"].Value + match.Groups["mobile"].Value + match.Groups["foreign"].Value;
            var digits = Regex.Replace(written, "[^0-9]", "");
            return match.Groups["mobile"].Success ? "972" + digits : digits;
        }

        private static string LineAround(string text, Match match)
        {
            var start = text.LastIndexOfAny(new[] { '\r', '\n' }, match.Index) + 1;
            var end = text.IndexOfAny(new[] { '\r', '\n' }, match.Index);
            if (end < 0) end = text.Length;
            if (end - start > LineLength)
            {
                // A long line: keep the number, and the words before it that say whose it is.
                // Only whole words, or just the number when there is no space to cut at.
                var numberEnd = match.Index + match.Length;
                if (numberEnd - LineLength > start)
                {
                    var from = numberEnd - LineLength;
                    var space = text.IndexOf(' ', from - 1, match.Index - from + 1);
                    start = space < 0 ? match.Index : space + 1;
                    end = numberEnd;
                }
                else
                {
                    var to = start + LineLength;
                    var space = text.LastIndexOf(' ', to, to - numberEnd + 1);
                    end = space < 0 ? numberEnd : space;
                }
            }
            return text.Substring(start, end - start).Trim();
        }
    }
}
