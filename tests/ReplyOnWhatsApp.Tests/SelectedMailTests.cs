using System;
using Xunit;

namespace ReplyOnWhatsApp.Tests
{
    public class SelectedMailTests
    {
        [Fact]
        public void Reads_the_selected_email()
        {
            MailData mail = SelectedMail.Read(new FakeMainWindow(new FakeMail()));
            Assert.Equal("דנה כהן", mail.SenderName);
            Assert.Equal("dana@x.co.il", mail.SenderAddress);
            Assert.Equal("הצעת מחיר", mail.Subject);
            Assert.Equal("שלום\r\nדנה 050-1234567", mail.Body);
        }

        [Fact]
        public void Reads_an_open_email()
        {
            MailData mail = SelectedMail.Read(new FakeMailWindow { CurrentItem = new FakeMail() });
            Assert.Equal("dana@x.co.il", mail.SenderAddress);
        }

        [Fact]
        public void Nothing_selected() => Assert.Null(SelectedMail.Read(new FakeMainWindow()));

        [Fact]
        public void Two_emails_selected() => Assert.Null(SelectedMail.Read(new FakeMainWindow(new FakeMail(), new FakeMail())));

        // Outlook says that nothing is selected when the user clicks a closed conversation.
        [Fact]
        public void A_closed_conversation_gives_its_newest_received_email()
        {
            MailData mail = SelectedMail.Read(FakeMainWindow.WithConversations(new FakeConversation(
                new FakeMail { SenderName = "ישן", ReceivedTime = new DateTime(2026, 12, 20) },
                new FakeMail { SenderName = "חדש", ReceivedTime = new DateTime(2026, 12, 22, 9, 0, 0) },
                new FakeMail { SenderName = "אני", SenderEmailAddress = "eitan@x.co.il", ReceivedTime = new DateTime(2026, 12, 22, 10, 0, 0) },
                new FakeMail { SenderName = "פגישה", Class = 53, ReceivedTime = new DateTime(2026, 12, 22, 11, 0, 0) })));
            Assert.Equal("חדש", mail.SenderName);
        }

        [Fact]
        public void Two_closed_conversations() => Assert.Null(SelectedMail.Read(
            FakeMainWindow.WithConversations(new FakeConversation(new FakeMail()), new FakeConversation(new FakeMail()))));

        [Fact]
        public void A_view_without_a_list() => Assert.Null(SelectedMail.Read(new FakeMainWindow { NoSelection = true }));

        [Fact]
        public void A_meeting_request() => Assert.Null(SelectedMail.Read(new FakeMainWindow(new FakeMail { Class = 53 })));

        [Fact]
        public void An_unsent_draft() => Assert.Null(SelectedMail.Read(new FakeMainWindow(new FakeMail { Sent = false })));

        [Theory]
        [InlineData("eitan@X.co.il")]
        [InlineData("second@x.co.il")]
        public void The_users_own_email(string address) =>
            Assert.Null(SelectedMail.Read(new FakeMainWindow(new FakeMail { SenderEmailAddress = address })));

        [Fact]
        public void The_users_own_Exchange_email() => Assert.Null(SelectedMail.Read(new FakeMainWindow(new FakeMail
        {
            SenderEmailType = "EX", SenderEmailAddress = "/O=ORG/CN=EITAN",
            Sender = new FakeSender { User = new FakeExchangeUser { PrimarySmtpAddress = "eitan@x.co.il" } }
        })));

        [Fact]
        public void Exchange_sender_gives_the_normal_address()
        {
            MailData mail = SelectedMail.Read(new FakeMainWindow(new FakeMail
            {
                SenderEmailType = "EX", SenderEmailAddress = "/O=ORG/CN=DANA",
                Sender = new FakeSender { User = new FakeExchangeUser { PrimarySmtpAddress = "dana@org.co.il" } }
            }));
            Assert.Equal("dana@org.co.il", mail.SenderAddress);
        }

        [Fact]
        public void Exchange_sender_who_left_the_company_keeps_the_internal_address()
        {
            MailData mail = SelectedMail.Read(new FakeMainWindow(new FakeMail
            {
                SenderEmailType = "EX", SenderEmailAddress = "/O=ORG/CN=DANA", Sender = new FakeSender()
            }));
            Assert.Equal("/O=ORG/CN=DANA", mail.SenderAddress);
        }

        [Fact]
        public void Encrypted_email_keeps_the_sender()
        {
            MailData mail = SelectedMail.Read(new FakeMainWindow(new FakeMail { Encrypted = true }));
            Assert.Equal("", mail.Body);
            Assert.Equal("דנה כהן", mail.SenderName);
        }
    }
}
