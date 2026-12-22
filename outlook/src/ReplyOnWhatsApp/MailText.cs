using System;
using System.Linq;
using System.Text.RegularExpressions;

namespace ReplyOnWhatsApp
{
    internal static class MailText
    {
        private const int SubjectLength = 100;
        // The click runs inside Outlook, so a huge or strange email must not freeze it.
        private const int BodyLength = 100000, QuoteSentenceLength = 1000;

        private static readonly string[] Titles =
        {
            @"עו""ד", @"ד""ר", @"רו""ח", "פרופ'", "פרופסור", "מר", "גב'", "גברת", "אינג'",
            "Dr", "Dr.", "Mr", "Mr.", "Mrs", "Mrs.", "Ms", "Ms.", "Prof", "Prof.", "Adv", "Adv."
        };

        // A sender with one of these words is a business or a mailbox, not a person.
        private static readonly string[] NotAPerson =
        {
            @"בע""מ", "משרד", "חברת", "קבוצת", "צוות", "שירות", "תמיכה", "הנהלת", "מזכירות", "מחלקת", "לשכת",
            "בנק", "ביטוח", "עיריית", "קופת",
            "Ltd", "Ltd.", "Inc", "Inc.", "Team", "Support", "Service", "Info", "Office", "Sales", "Dept", "Dept.",
            "Department", "Accounting", "Billing", "Bank", "noreply", "no-reply", "Reply"
        };

        /// <summary>What the sender wrote, without the earlier emails quoted below it.</summary>
        public static string NewestPart(string body)
        {
            body = PlainText.Cut(body ?? "", BodyLength);
            var lines = Regex.Matches(body, @"[^\r\n]+").Cast<Match>().ToArray();
            var clean = lines.Select(line => PlainText.WithoutDirectionMarks(line.Value).Trim(' ', '\t', '\u00A0', '*')).ToArray();
            for (var i = 0; i < clean.Length; i++)
                if (StartsQuote(clean, i)) return body.Substring(0, lines[i].Index);
            return body;
        }

        public static string FirstLine(string senderName, string subject)
        {
            var name = FirstName(senderName);
            subject = Regex.Replace(PlainText.WithoutDirectionMarks(subject), @"\s+", " ").Trim();
            subject = Regex.Replace(subject, @"^(?:(?:RE|FW|FWD|השב|הועבר)\s*(?:\[[0-9]+\])?\s*:\s*)+", "", RegexOptions.IgnoreCase);
            if (subject.Length > SubjectLength) subject = PlainText.Cut(subject, SubjectLength - 3) + "...";
            return (name == null ? "היי, " : $"היי {name}, ")
                + (subject == "" ? "לגבי המייל שלך:" : $@"לגבי המייל ""{subject}"":");
        }

        private static bool StartsQuote(string[] lines, int i)
        {
            if (lines[i].StartsWith(">", StringComparison.Ordinal)) return true;
            if (Regex.IsMatch(lines[i], @"^-{3,}\s*(Original Message|הודעה מקורית|Forwarded message)\s*-{3,}$", RegexOptions.IgnoreCase))
                return true;
            if (Regex.IsMatch(lines[i], @"^(From|מאת|От)\s*:", RegexOptions.IgnoreCase))
                return Enumerable.Range(i + 1, 3).Any(next => next < lines.Length &&
                    Regex.IsMatch(lines[next], @"^(Sent|Date|To|נשלח|תאריך|אל|Отправлено|Дата|Кому)\s*:", RegexOptions.IgnoreCase));
            // Gmail and iPhone write one sentence, which is often broken over two or three lines.
            // When the sentence is complete without line i, line i still belongs to the sender.
            return IsQuoteSentence(lines, i, 1)
                || (IsQuoteSentence(lines, i, 2) && !IsQuoteSentence(lines, i + 1, 1))
                || (IsQuoteSentence(lines, i, 3) && !IsQuoteSentence(lines, i + 1, 2) && !IsQuoteSentence(lines, i + 2, 1));
        }

        private static bool IsQuoteSentence(string[] lines, int first, int count)
        {
            if (first + count > lines.Length) return false;
            var sentence = string.Join(" ", lines, first, count);
            return sentence.Length <= QuoteSentenceLength
                && (Regex.IsMatch(sentence, @"^(?:-{2,}\s*)?On .+ wrote(?::|\s*-{2,})$")
                    || Regex.IsMatch(sentence, @"^ב(?:תאריך |-?יום |-?[0-9]).+(?:מאת .+|כתב|כתבה|כתב/ה)\s*:$"));
        }

        /// <summary>The first name, or null when this does not look like the name of a person.</summary>
        internal static string FirstName(string senderName)
        {
            var clean = PlainText.WithoutDirectionMarks(senderName).Replace('״', '"').Replace('׳', '\'');
            var parts = clean.Split(',').Select(Words).Where(words => words.Length > 0).ToArray();
            if (parts.Length == 0) return null;
            // "Cohen, Dana". Longer text before the comma is a full name with something after it.
            var name = parts.Length > 1 && parts[0].Length == 1 ? parts[1] : parts[0];
            var person = name.Length <= 3 && !name.Any(word => Regex.IsMatch(word, "[0-9@]") || Has(NotAPerson, word));
            return person ? name[0] : null;
        }

        private static string[] Words(string text) =>
            text.Split(new[] { ' ', '\t', '\u00A0' }, StringSplitOptions.RemoveEmptyEntries)
                .Where(word => !Has(Titles, word))
                .Select(word => word.Trim('\'', '"', '(', ')')).Where(word => word != "")
                .ToArray();

        private static bool Has(string[] list, string word) => list.Contains(word, StringComparer.OrdinalIgnoreCase);
    }
}
