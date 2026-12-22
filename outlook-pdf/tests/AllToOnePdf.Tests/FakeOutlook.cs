using System;
using System.IO;

namespace AllToOnePdf.Tests
{
    // Stand-ins for Outlook's own objects, with the same names. Public, because the add-in reads them through dynamic.

    public class FakeList
    {
        private readonly object[] items;
        public FakeList(params object[] items) => this.items = items;
        public int Count => items.Length;
        public object Item(int index) => items[index - 1];
    }

    public class FakeSelection : FakeList
    {
        public FakeList Conversations = new FakeList();
        public FakeSelection(params object[] items) : base(items) { }
        public FakeList GetSelection(int contents) => contents == 1 ? Conversations : new FakeList();
    }

    public class FakeConversation
    {
        private readonly FakeList items;
        public FakeConversation(params object[] items) => this.items = new FakeList(items);
        public FakeList GetItems() => items;
    }

    public class FakeAccount { public string SmtpAddress; }

    public class FakeSession { public FakeList Accounts = new FakeList(new FakeAccount { SmtpAddress = "Office@x.co.il" }); }

    public class FakeExchangeUser { public string PrimarySmtpAddress; }

    public class FakeSender
    {
        public FakeExchangeUser User;
        public FakeExchangeUser GetExchangeUser() => User;
    }

    public class FakeProperties
    {
        public string ContentId;
        public object GetProperty(string name) =>
            name == "http://schemas.microsoft.com/mapi/proptag/0x3712001F" && ContentId != null ? ContentId : throw new InvalidOperationException("not found");
    }

    public class FakeAttachment
    {
        public int Type = 1;
        public string Name;
        /// <summary>The file that is attached. Without one, saving fails.</summary>
        public string Source;
        public FakeProperties PropertyAccessor = new FakeProperties();
        // Outlook gives no file name for an object that lies inside the text.
        public string FileName => Type == 6 ? throw new InvalidOperationException("no file name") : Name;
        public string DisplayName => Name;
        public int Saved;

        public FakeAttachment(string name, string source, string contentId = null)
        {
            Name = name;
            Source = source;
            PropertyAccessor.ContentId = contentId;
        }

        public void SaveAsFile(string path)
        {
            Saved++;
            if (Source == null)
                throw new InvalidOperationException("cannot save");
            File.Copy(Source, path);
        }
    }

    /// <summary>Security software takes the file away right after it was saved.</summary>
    public class FakeBlockedAttachment : FakeAttachment
    {
        public FakeBlockedAttachment(string name) : base(name, null) { }
        public new void SaveAsFile(string path) { }
    }

    public class FakeMail
    {
        public int Class = 43;
        public bool Sent = true;
        public DateTime ReceivedTime = new DateTime(2026, 12, 22, 9, 30, 0);
        public string SenderName = "דנה כהן";
        public string SenderEmailType = "SMTP";
        public string SenderEmailAddress = "dana@x.co.il";
        public FakeSender Sender;
        public string Html = "";
        public bool Encrypted;
        public string HTMLBody => Encrypted ? throw new InvalidOperationException("cannot read") : Html;
        public FakeSession Session = new FakeSession();
        public FakeList Attachments = new FakeList();
    }

    public class FakeMainWindow
    {
        public int Class = 34;
        public bool NoSelection;
        private readonly FakeSelection selected;
        public FakeMainWindow(params object[] selected) => this.selected = new FakeSelection(selected);
        public static FakeMainWindow WithConversations(params object[] conversations)
        {
            var window = new FakeMainWindow();
            window.selected.Conversations = new FakeList(conversations);
            return window;
        }
        public FakeSelection Selection => NoSelection ? throw new InvalidOperationException("no list in this view") : selected;
    }

    public class FakeMailWindow
    {
        public int Class = 35;
        public object CurrentItem;
    }

    public class FakeControl { public object Context; }
}
