using System;

namespace ReplyOnWhatsApp
{
    internal class MailData
    {
        public string SenderName;
        public string SenderAddress;
        public string Subject;
        public string Body;
    }

    /// <summary>Reads the email the user is looking at. Outlook's objects are used through dynamic, so no Office files are needed.</summary>
    internal static class SelectedMail
    {
        private const int MailWindow = 35, Mail = 43;

        /// <summary>The email in this Outlook window, or null when there is not exactly one received email.</summary>
        public static MailData Read(dynamic window)
        {
            dynamic item = ItemIn(window);
            if (item == null || (int)item.Class != Mail || !(bool)item.Sent) return null;
            string address = AddressOf(item);
            if (IsOwn(item, address)) return null;
            return new MailData
            {
                SenderName = item.SenderName, SenderAddress = address, Subject = item.Subject, Body = BodyOf(item)
            };
        }

        private static object ItemIn(dynamic window)
        {
            if ((int)window.Class == MailWindow) return window.CurrentItem;
            try
            {
                dynamic selection = window.Selection;
                return (int)selection.Count == 1 ? selection.Item(1) : null;
            }
            catch (Exception)
            {
                // Some views, like "Outlook Today", have no list to select from.
                return null;
            }
        }

        private static string AddressOf(dynamic item)
        {
            string address = item.SenderEmailAddress;
            if ((string)item.SenderEmailType != "EX") return address;
            try
            {
                // Inside a company Outlook gives an internal address. The normal one is in the address book.
                return (string)item.Sender.GetExchangeUser().PrimarySmtpAddress ?? address;
            }
            catch (Exception)
            {
                return address;
            }
        }

        private static bool IsOwn(dynamic item, string address)
        {
            dynamic accounts = item.Session.Accounts;
            for (var i = 1; i <= (int)accounts.Count; i++)
                if (string.Equals((string)accounts.Item(i).SmtpAddress, address, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        private static string BodyOf(dynamic item)
        {
            try { return item.Body; }
            catch (Exception) { return ""; } // Encrypted, and cannot be opened here.
        }
    }
}
