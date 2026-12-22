using System;
using System.Text.RegularExpressions;
using Microsoft.Win32;

namespace ReplyOnWhatsApp
{
    internal static class ChatLink
    {
        public static string Build(string number, string text, bool appInstalled)
        {
            // The number comes from an email, so nothing but digits may enter the link.
            if (!Regex.IsMatch(number ?? "", @"\A[0-9]{8,15}\z")) throw new ArgumentException("Not a phone number", nameof(number));
            var encoded = Uri.EscapeDataString(text);
            return appInstalled
                ? $"whatsapp://send?phone={number}&text={encoded}"
                : $"https://wa.me/{number}?text={encoded}";
        }

        public static bool AppInstalled()
        {
            using (var key = Registry.ClassesRoot.OpenSubKey("whatsapp")) return key != null;
        }
    }
}
