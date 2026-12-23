using System;
using System.IO;
using PdfMaker;

namespace AllToOnePdf
{
    /// <summary>
    /// The email the user is looking at. It is only read, never changed.
    /// Outlook's objects are used through dynamic, so no Office files are needed.
    /// </summary>
    internal static class SelectedMail
    {
        // Outlook's own values: olInspector, olMail, olConversationHeaders, olByValue.
        private const int MailWindow = 35, Mail = 43, ConversationHeaders = 1, AttachedFile = 1;
        private const string ContentId = "http://schemas.microsoft.com/mapi/proptag/0x3712001F";

        /// <summary>The email in this Outlook window, or null when there is not exactly one.</summary>
        public static object Find(dynamic window)
        {
            dynamic item = ItemIn(window);
            return item != null && IsSentMail(item) ? item : null;
        }

        /// <summary>Saves the attachments in the folder as 1, 2, 3, so their names cannot clash or be unusual.</summary>
        public static MailFiles Read(dynamic mail, string folder)
        {
            var files = new MailFiles { Sender = (string)mail.SenderName ?? "", Date = mail.ReceivedTime };
            string html = HtmlOf(mail);
            dynamic attachments = mail.Attachments;
            for (var i = 1; i <= (int)attachments.Count; i++)
            {
                dynamic attachment = attachments.Item(i);
                var file = new MailFile { Path = Path.Combine(folder, i.ToString()) };
                files.Files.Add(file);
                try
                {
                    var isFile = (int)attachment.Type == AttachedFile;
                    file.Name = isFile ? attachment.FileName : attachment.DisplayName;
                    if (!isFile)
                    {
                        file.Problem = Problem.NotSupported;
                        continue;
                    }
                    file.InText = IsInText(attachment, html);
                    attachment.SaveAsFile(file.Path);
                }
                catch (Exception)
                {
                    file.Problem = Problem.Damaged;
                }
            }
            return files;
        }

        private static object ItemIn(dynamic window)
        {
            if ((int)window.Class == MailWindow)
                return window.CurrentItem;
            try
            {
                dynamic selection = window.Selection;
                var count = (int)selection.Count;
                if (count > 0)
                    return count == 1 ? selection.Item(1) : null;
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
                if (IsSentMail(item) && !IsOwn(item) && (newest == null || (DateTime)item.ReceivedTime > (DateTime)newest.ReceivedTime))
                    newest = item;
            }
            return newest;
        }

        // "Sent" is false only for a draft.
        private static bool IsSentMail(dynamic item) => (int)item.Class == Mail && (bool)item.Sent;

        private static bool IsOwn(dynamic item)
        {
            string address = AddressOf(item);
            dynamic accounts = item.Session.Accounts;
            for (var i = 1; i <= (int)accounts.Count; i++)
                if (string.Equals((string)accounts.Item(i).SmtpAddress, address, StringComparison.OrdinalIgnoreCase))
                    return true;
            return false;
        }

        private static string AddressOf(dynamic item)
        {
            string address = item.SenderEmailAddress;
            if ((string)item.SenderEmailType != "EX")
                return address;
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

        private static string HtmlOf(dynamic mail)
        {
            try
            {
                return ((string)mail.HTMLBody ?? "").Replace("%40", "@");
            }
            catch (Exception)
            {
                return ""; // Encrypted, and cannot be opened here.
            }
        }

        private static bool IsInText(dynamic attachment, string html)
        {
            try
            {
                string id = attachment.PropertyAccessor.GetProperty(ContentId);
                return !string.IsNullOrEmpty(id) && html.IndexOf("cid:" + id, StringComparison.OrdinalIgnoreCase) >= 0;
            }
            catch (Exception)
            {
                return false; // Most attachments have no content ID, and then Outlook throws.
            }
        }
    }
}
