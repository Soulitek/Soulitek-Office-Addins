using System.Text.RegularExpressions;

namespace ReplyOnWhatsApp
{
    internal static class PlainText
    {
        /// <summary>Hebrew emails are full of invisible marks that set the text direction, also inside numbers.</summary>
        public static string WithoutDirectionMarks(string text) =>
            Regex.Replace(text ?? "", @"[\u200E\u200F\u202A-\u202E\u2066-\u2069]", "");

        /// <summary>At most length characters, without leaving half of an emoji at the end.</summary>
        public static string Cut(string text, int length)
        {
            if (text.Length <= length) return text;
            return text.Substring(0, char.IsHighSurrogate(text[length - 1]) ? length - 1 : length);
        }
    }
}
