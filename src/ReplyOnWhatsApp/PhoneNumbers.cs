using System.Text.RegularExpressions;

namespace ReplyOnWhatsApp
{
    /// <summary>A number is a string of digits with the country code and no +, like 972501234567.</summary>
    internal static class PhoneNumbers
    {
        /// <summary>The number the user typed, or null when it is not valid.</summary>
        public static string Parse(string typed)
        {
            if (!Regex.IsMatch(typed ?? "", @"^[0-9+()\-.\s]+$")) return null;
            // (0) is a hint for local callers and is not part of an international number.
            var number = Regex.Replace(typed.Replace("(0)", ""), @"[()\-.\s]", "");

            if (Regex.IsMatch(number, "^0[1-9][0-9]{7,8}$")) return "972" + number.Substring(1);
            var international = Regex.Match(number, @"^(?:\+|00|(?=972))([1-9][0-9]{7,14})$");
            return international.Success ? international.Groups[1].Value : null;
        }
    }
}
