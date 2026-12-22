using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Xunit;

namespace ReplyOnWhatsApp.Tests
{
    public sealed class ReplyActionTests : IDisposable
    {
        private readonly string folder = Path.Combine(Path.GetTempPath(), "ReplyAction " + Guid.NewGuid().ToString("N"));
        private readonly List<string> opened = new List<string>(), told = new List<string>();
        private IList<FoundNumber> askedWith;
        private string askedRemembered;
        private readonly NumberStore store;

        public ReplyActionTests() => store = new NumberStore(Path.Combine(folder, "numbers.txt"));

        public void Dispose()
        {
            if (Directory.Exists(folder)) Directory.Delete(folder, true);
        }

        private void Run(MailData mail, string answer = null, NumberStore other = null) => new ReplyAction(other ?? store, (found, remembered) =>
        {
            askedWith = found;
            askedRemembered = remembered;
            return answer;
        }, opened.Add, told.Add, appInstalled: true).Run(mail);

        private static MailData Mail(string body) => new MailData
            { SenderName = "דנה כהן", SenderAddress = "dana@x.co.il", Subject = "RE: הצעת מחיר", Body = body };

        private static string Link(string number) =>
            $"whatsapp://send?phone={number}&text=" + Uri.EscapeDataString("היי דנה, לגבי המייל \"הצעת מחיר\":");

        [Fact]
        public void No_received_email_gives_a_message()
        {
            Run(null);
            Assert.Equal(new[] { "בחר מייל אחד שקיבלת" }, told);
            Assert.Empty(opened);
        }

        [Fact]
        public void One_number_opens_at_once()
        {
            Run(Mail("שלום\r\nדנה 050-1234567"));
            Assert.Equal(new[] { Link("972501234567") }, opened);
            Assert.Null(askedWith);
            Assert.Null(store.Get("dana@x.co.il"));
            Assert.Empty(told);
        }

        [Fact]
        public void Several_numbers_ask_and_remember_the_answer()
        {
            store.Set("dana@x.co.il", "972527654321");
            Run(Mail("דנה 050-1234567\r\nיוסי 052-7654321"), answer: "972501234567");
            Assert.Equal(new[] { "972501234567", "972527654321" }, askedWith.Select(f => f.Number));
            Assert.Equal("972527654321", askedRemembered);
            Assert.Equal(new[] { Link("972501234567") }, opened);
            Assert.Equal("972501234567", store.Get("dana@x.co.il"));
        }

        [Fact]
        public void Cancel_does_nothing()
        {
            Run(Mail("שלום"), answer: null);
            Assert.Empty(askedWith);
            Assert.Empty(opened);
            Assert.Null(store.Get("dana@x.co.il"));
        }

        [Fact]
        public void A_number_only_in_the_quoted_part_is_not_used()
        {
            Run(Mail("תודה\r\nFrom: Eitan\r\nSent: Monday\r\n054-1111111"));
            Assert.Empty(askedWith);
            Assert.Empty(opened);
        }

        [Fact]
        public void The_chat_opens_also_when_remembering_fails()
        {
            Directory.CreateDirectory(folder);
            var file = Path.Combine(folder, "locked.txt");
            using (new FileStream(file, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
                Run(Mail("שלום"), answer: "972501234567", other: new NumberStore(file));
            Assert.Equal(new[] { Link("972501234567") }, opened);
            Assert.Empty(told);
        }
    }
}
