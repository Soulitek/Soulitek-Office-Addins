using System;
using System.Collections.Generic;
using System.Linq;

namespace ReplyOnWhatsApp.Tests
{
    // Stand-ins for Outlook's own objects, with the same names. Public, because the add-in reads them through dynamic.

    public class FakeList
    {
        private readonly object[] items;
        public FakeList(params object[] items) => this.items = items;
        public int Count => items.Length;
        public object Item(int index) => items[index - 1];
    }

    public class FakeAccount { public string SmtpAddress; }

    public class FakeSession { public FakeList Accounts = new FakeList(new FakeAccount { SmtpAddress = "Eitan@x.co.il" }, new FakeAccount { SmtpAddress = "second@x.co.il" }); }

    public class FakeExchangeUser { public string PrimarySmtpAddress; }

    public class FakeSender
    {
        public FakeExchangeUser User;
        public FakeExchangeUser GetExchangeUser() => User;
    }

    public class FakeMail
    {
        public int Class = 43;
        public bool Sent = true;
        public string SenderName = "דנה כהן";
        public string SenderEmailType = "SMTP";
        public string SenderEmailAddress = "dana@x.co.il";
        public FakeSender Sender;
        public string Subject = "הצעת מחיר";
        public string Text = "שלום\r\nדנה 050-1234567";
        public bool Encrypted;
        public string Body => Encrypted ? throw new InvalidOperationException("cannot read") : Text;
        public FakeSession Session = new FakeSession();
    }

    public class FakeMainWindow
    {
        public int Class = 34;
        public bool NoSelection;
        private readonly FakeList selected;
        public FakeMainWindow(params object[] selected) => this.selected = new FakeList(selected);
        public FakeList Selection => NoSelection ? throw new InvalidOperationException("no list in this view") : selected;
    }

    public class FakeMailWindow
    {
        public int Class = 35;
        public object CurrentItem;
    }

    public class FakeControl { public object Context; }
}
