using System;
using System.IO;
using System.Linq;
using PdfMaker;
using Xunit;

namespace AllToOnePdf.Tests
{
    public class SelectedMailTests : IDisposable
    {
        private readonly string folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "AllToOnePdfTests-" + Guid.NewGuid())).FullName;
        private readonly string source = Path.GetTempFileName();

        public void Dispose()
        {
            Directory.Delete(folder, true);
            File.Delete(source);
        }

        [Fact]
        public void One_selected_email_is_found()
        {
            var mail = new FakeMail();
            Assert.Same(mail, SelectedMail.Find(new FakeMainWindow(mail)));
            Assert.Same(mail, SelectedMail.Find(new FakeMailWindow { CurrentItem = mail }));
        }

        [Fact]
        public void An_email_that_the_user_sent_is_found_too()
        {
            var mail = new FakeMail { SenderEmailAddress = "office@x.co.il" };
            Assert.Same(mail, SelectedMail.Find(new FakeMainWindow(mail)));
        }

        [Fact]
        public void Not_exactly_one_email_is_nothing()
        {
            Assert.Null(SelectedMail.Find(new FakeMainWindow()));
            Assert.Null(SelectedMail.Find(new FakeMainWindow(new FakeMail(), new FakeMail())));
            Assert.Null(SelectedMail.Find(new FakeMainWindow { NoSelection = true }));
            Assert.Null(SelectedMail.Find(new FakeMailWindow()));
        }

        [Fact]
        public void A_draft_and_a_meeting_are_not_emails()
        {
            Assert.Null(SelectedMail.Find(new FakeMainWindow(new FakeMail { Sent = false })));
            Assert.Null(SelectedMail.Find(new FakeMainWindow(new FakeMail { Class = 53 })));
        }

        [Fact]
        public void A_closed_conversation_is_its_newest_received_email()
        {
            FakeMail older = Mail(1), newest = Mail(5), own = Mail(9), meeting = Mail(10);
            own.SenderEmailAddress = "office@x.co.il";
            meeting.Class = 53;
            Assert.Same(newest, SelectedMail.Find(FakeMainWindow.WithConversations(new FakeConversation(older, newest, own, meeting))));
            Assert.Null(SelectedMail.Find(FakeMainWindow.WithConversations(new FakeConversation(older), new FakeConversation(newest))));
        }

        [Fact]
        public void In_a_company_the_users_own_address_is_in_the_address_book()
        {
            FakeMail received = Mail(1), own = Mail(9);
            own.SenderEmailType = "EX";
            own.SenderEmailAddress = "/o=company/cn=office";
            own.Sender = new FakeSender { User = new FakeExchangeUser { PrimarySmtpAddress = "office@x.co.il" } };
            Assert.Same(received, SelectedMail.Find(FakeMainWindow.WithConversations(new FakeConversation(received, own))));
        }

        [Fact]
        public void The_attachments_are_saved_as_numbers()
        {
            File.WriteAllText(source, "content");
            var read = Read(new FakeAttachment("חוזה.pdf", source), new FakeAttachment("חוזה.pdf", source), new FakeAttachment("a:b?.jpg", source));

            Assert.Equal("דנה כהן", read.Sender);
            Assert.Equal(new DateTime(2026, 12, 22), read.Date.Date);
            Assert.Equal(new[] { "חוזה.pdf", "חוזה.pdf", "a:b?.jpg" }, read.Files.Select(file => file.Name));
            Assert.Equal(new[] { "1", "2", "3" }, read.Files.Select(file => Path.GetFileName(file.Path)));
            Assert.All(read.Files, file => Assert.Equal("content", File.ReadAllText(file.Path)));
            Assert.All(read.Files, file => Assert.Equal(Problem.None, file.Problem));
        }

        [Theory]
        [InlineData(4)]
        [InlineData(5)]
        [InlineData(6)]
        public void What_is_not_a_file_is_listed_and_not_saved(int type)
        {
            var attachment = new FakeAttachment("מייל מצורף", source) { Type = type };
            var file = Assert.Single(Read(attachment).Files);
            Assert.Equal("מייל מצורף", file.Name);
            Assert.Equal(Problem.NotSupported, file.Problem);
            Assert.Equal(0, attachment.Saved);
        }

        [Fact]
        public void A_file_that_cannot_be_saved_is_listed()
        {
            var read = Read(new FakeAttachment("one.jpg", null), new FakeAttachment("two.jpg", source));
            Assert.Equal(new[] { Problem.Damaged, Problem.None }, read.Files.Select(file => file.Problem));
        }

        [Fact]
        public void A_picture_inside_the_text_is_known()
        {
            var mail = new FakeMail
            {
                Html = "<img src=\"cid:image001.png@01DB\"><img src='CID:second%4001DB'>",
                Attachments = new FakeList(new FakeAttachment("image001.png", source, "image001.png@01DB"), new FakeAttachment("b.png", source, "second@01DB"),
                    new FakeAttachment("c.png", source, "third@01DB"), new FakeAttachment("d.png", source), new FakeAttachment("e.png", source, "")),
            };
            Assert.Equal(new[] { true, true, false, false, false }, SelectedMail.Read(mail, folder).Files.Select(file => file.InText));
        }

        [Fact]
        public void An_email_whose_text_cannot_be_read_still_works()
        {
            var mail = new FakeMail { Encrypted = true, SenderName = null, Attachments = new FakeList(new FakeAttachment("a.png", source, "x")) };
            var read = SelectedMail.Read(mail, folder);
            Assert.False(Assert.Single(read.Files).InText);
            Assert.Equal("", read.Sender);
        }

        private static FakeMail Mail(int hour) => new FakeMail { ReceivedTime = new DateTime(2026, 12, 22, hour, 0, 0) };

        private MailFiles Read(params object[] attachments) => SelectedMail.Read(new FakeMail { Attachments = new FakeList(attachments) }, folder);
    }
}
