using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Xml.Linq;
using PdfSharp.Pdf.IO;
using Xunit;

namespace AllToOnePdf.Tests
{
    public class ConnectTests : IDisposable
    {
        private readonly string folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "AllToOnePdfTests-" + Guid.NewGuid())).FullName;
        private readonly List<string> shown = new List<string>(), told = new List<string>();
        private int windows;

        private string Work => Path.Combine(folder, "work");

        public void Dispose() => Directory.Delete(folder, true);

        private static XElement Button(string xml) =>
            XDocument.Parse(xml).Descendants().Single(e => e.Name.LocalName == "button");

        [Theory]
        [InlineData("Microsoft.Outlook.Explorer", "TabMail")]
        [InlineData("Microsoft.Outlook.Mail.Read", "TabReadMessage")]
        public void Button_is_on_the_right_tab(string window, string tab)
        {
            var xml = new Connect().GetCustomUI(window);
            Assert.Equal(tab, XDocument.Parse(xml).Descendants().Single(e => e.Name.LocalName == "tab").Attribute("idMso").Value);
            Assert.Equal("הכול ל-PDF אחד", Button(xml).Attribute("label").Value);
            Assert.Contains("נבנה באהבה על ידי Soulitek.co.il", Button(xml).Attribute("supertip").Value);
        }

        [Fact]
        public void Other_windows_get_no_button() =>
            Assert.Null(new Connect().GetCustomUI("Microsoft.Outlook.Mail.Compose"));

        [Fact]
        public void Outlook_can_call_the_button_by_name()
        {
            var button = Button(new Connect().GetCustomUI("Microsoft.Outlook.Explorer"));
            Assert.NotNull(typeof(Connect).GetMethod(button.Attribute("onAction").Value));
            Assert.Equal(typeof(Bitmap), typeof(Connect).GetMethod(button.Attribute("getImage").Value).ReturnType);
            using (var picture = new Connect().OnGetImage(null))
                Assert.Equal(new Size(64, 64), picture.Size);
            Assert.True(Marshal.IsTypeVisibleFromCom(typeof(Connect)));
            Assert.Equal("79835C53-1759-453D-AA4A-415C9117CEF9", typeof(Connect).GUID.ToString().ToUpperInvariant());
            Assert.Equal("AllToOnePdf.Connect", Marshal.GenerateProgIdForType(typeof(Connect)));
        }

        [Fact]
        public void A_click_makes_the_pdf_and_leaves_no_copies()
        {
            Click(new FakeMainWindow(MailWith(Photo(), Pdf())));

            Assert.Empty(told);
            Assert.Equal("מסמכים מדנה כהן 2026-12-22.pdf", Path.GetFileName(Assert.Single(shown)));
            using (var pdf = PdfReader.Open(shown[0], PdfDocumentOpenMode.Import))
                Assert.Equal(2, pdf.PageCount);
            NoCopiesAreLeft();
        }

        [Fact]
        public void Closing_the_window_makes_nothing_and_leaves_no_copies()
        {
            Click(new FakeMainWindow(MailWith(Photo())), window =>
            {
                window.Start();
                window.Close();
            });
            Assert.Equal(1, windows);
            Assert.Empty(shown);
            Assert.Empty(Directory.GetFiles(folder, "*.pdf"));
            NoCopiesAreLeft();
        }

        // Closing the area stops the work in the middle, and then the copy can be deleted.
        [Fact]
        public void A_file_that_is_never_finished_is_let_go_when_the_window_closes()
        {
            var endless = Path.Combine(folder, "endless");
            SamplePdf.SaveNeverEnding(endless);
            var ended = new System.Threading.ManualResetEvent(false);
            Click(new FakeMainWindow(MailWith(new FakeAttachment("a.pdf", endless))), window =>
            {
                window.InBackground = work => new System.Threading.Thread(() => { work(); ended.Set(); }) { IsBackground = true }.Start();
                window.Start();
                Assert.False(ended.WaitOne(1000));
            });
            Assert.True(ended.WaitOne(5000));
            Assert.Empty(told);
            NoCopiesAreLeft();
        }

        [Fact]
        public void A_click_without_one_email_gives_a_message()
        {
            Click(new FakeMainWindow());
            Assert.Equal(new[] { "בחר מייל אחד" }, told);
            Assert.Equal(0, windows);
        }

        [Fact]
        public void An_email_without_photos_or_pdf_gives_a_message()
        {
            var text = Path.Combine(folder, "text");
            File.WriteAllText(text, "text");
            Click(new FakeMainWindow(new FakeMail()));
            Click(new FakeMainWindow(MailWith(new FakeAttachment("a.docx", text))));
            Assert.Equal(new[] { "במייל הזה אין תמונות (JPG, PNG, HEIC) או קובצי PDF", "במייל הזה אין תמונות (JPG, PNG, HEIC) או קובצי PDF" }, told);
            Assert.Equal(0, windows);
            NoCopiesAreLeft();
        }

        // Saying "there are no photos" would be wrong: there may be one, and it was not opened.
        [Fact]
        public void An_attachment_that_cannot_be_read_opens_the_window()
        {
            Click(new FakeMainWindow(MailWith(new FakeAttachment("a.jpg", null))), window => { });
            Click(new FakeMainWindow(MailWith(new FakeBlockedAttachment("a.jpg"))), window => { });
            Assert.Empty(told);
            Assert.Equal(2, windows);
        }

        [Fact]
        public void An_unexpected_error_does_not_reach_Outlook_and_leaves_no_copies()
        {
            Click(null);
            AddIn(null).OnCreateClick(null);
            Click(new FakeMainWindow(MailWith(Photo())), window => throw new InvalidOperationException());
            Assert.Equal(new[] { "משהו השתבש, נסה שוב", "משהו השתבש, נסה שוב", "משהו השתבש, נסה שוב" }, told);
            NoCopiesAreLeft();
        }

        [Fact]
        public void When_outlook_starts_old_copies_are_deleted()
        {
            var old = Directory.CreateDirectory(Path.Combine(Work, "old")).FullName;
            File.WriteAllText(Path.Combine(old, "1"), "a document");
            Array nothing = null;
            AddIn(null).OnConnection(null, 0, null, ref nothing);
            Assert.False(Directory.Exists(old));
        }

        private void NoCopiesAreLeft() =>
            Assert.True(!Directory.Exists(Work) || Directory.GetFileSystemEntries(Work).Length == 0);

        private void Click(object window, Action<PdfWindow> use = null) => AddIn(use).OnCreateClick(new FakeControl { Context = window });

        private Connect AddIn(Action<PdfWindow> use) => new Connect
        {
            Tell = told.Add,
            Show = shown.Add,
            Downloads = () => folder,
            WorkRoot = Work,
            ShowWindow = window =>
            {
                windows++;
                window.InBackground = work => work();
                window.OnWindow = work => work();
                (use ?? PressCreate)(window);
            },
        };

        private static void PressCreate(PdfWindow window)
        {
            window.Start();
            typeof(System.Windows.Forms.Button).GetMethod("OnClick", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(window.CreateButton, new object[] { EventArgs.Empty });
        }

        private static FakeMail MailWith(params object[] attachments) => new FakeMail { Attachments = new FakeList(attachments) };

        private FakeAttachment Photo()
        {
            var path = Path.Combine(folder, "photo");
            Samples.SavePhoneJpg(path, 6);
            return new FakeAttachment("IMG_1.jpg", path);
        }

        private FakeAttachment Pdf()
        {
            var path = Path.Combine(folder, "pdf");
            new SamplePdf().Page("hello").Save(path);
            return new FakeAttachment("חוזה.pdf", path);
        }
    }
}
