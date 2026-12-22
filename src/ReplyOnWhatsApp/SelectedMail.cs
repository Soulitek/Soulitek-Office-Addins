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
        // Outlook's own values: olInspector, olMail, olConversationHeaders.
        private const int MailWindow = 35, Mail = 43, ConversationHeaders = 1;

        /// <summary>The email in this Outlook window, or null when there is not exactly one received email.</summary>
        public static MailData Read(dynamic window)
        {
            dynamic item = ItemIn(window);
            if (item == null || !IsReceived(item)) return null;
            return new MailData
            {
                SenderName = item.SenderName, SenderAddress = AddressOf(item), Subject = item.Subject, Body = BodyOf(item)
            };
        }

        private static object ItemIn(dynamic window)
        {
            if ((int)window.Class == MailWindow) return window.CurrentItem;
            try
            {
                dynamic selection = window.Selection;
                var count = (int)selection.Count;
                if (count > 0) return count == 1 ? selection.Item(1) : null;
                // A closed conversation in the list counts as nothing selected.
                dynamic conversations = selection.GetSelection(ConversationHeaders);
                return (int)conversations.Count == 1 ? NewestReceived(conversations.Item(1).GetItems()) : null;
            }
            catch (Exception)
            {
                // Some views, like "Outlook Today", have no list to select from.
                return null;
            }
        }

        private static object NewestReceived(dynamic items)
        {
            dynamic newest = null;
            for (var i = 1; i <= (int)items.Count; i++)
            {
                dynamic item = items.Item(i);
                if (IsReceived(item) && (newest == null || (DateTime)item.ReceivedTime > (DateTime)newest.ReceivedTime)) newest = item;
            }
            return newest;
        }

        private static bool IsReceived(dynamic item) =>
            (int)item.Class == Mail && (bool)item.Sent && !IsOwn(item, AddressOf(item));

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
