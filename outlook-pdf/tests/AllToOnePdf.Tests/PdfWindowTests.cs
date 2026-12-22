using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using PdfMaker;
using PdfSharp.Pdf.IO;
using Xunit;

namespace AllToOnePdf.Tests
{
    public class PdfWindowTests : IDisposable
    {
        private readonly string folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "AllToOnePdfTests-" + Guid.NewGuid())).FullName;
        private readonly MailFiles mail = new MailFiles { Sender = "דנה כהן", Date = new DateTime(2026, 12, 22) };
        private readonly List<string> shown = new List<string>(), opened = new List<string>();
        private readonly List<PdfWindow> windows = new List<PdfWindow>();

        public void Dispose()
        {
            windows.ForEach(window => window.Dispose());
            Directory.Delete(folder, true);
        }

        [Fact]
        public void Every_photo_and_pdf_has_a_row_in_the_order_of_the_email()
        {
            Photo("a.jpg");
            Pdf("חוזה.pdf", 4);
            Pdf("one.pdf", 1);
            var window = Open();

            Assert.Equal(new[] { "a.jpg", "חוזה.pdf", "one.pdf" }, Names(window));
            Assert.Equal(new[] { "", "4 עמודים", "עמוד אחד" }, window.Rows.Select(row => row.Note.Text));
            Assert.Equal(new[] { true, false, false }, window.Rows.Select(row => row.CanTurn));
            Assert.All(window.Rows, row => Assert.True(row.Tick.Checked));
            Assert.Equal("6 עמודים", window.Status.Text);
            Assert.Contains("מייל מדנה כהן", window.About.Text);
            Assert.Contains("22.12.2026", window.About.Text);
            Assert.True(window.CreateButton.Enabled);
            Assert.False(window.LeftOutTitle.Visible);
        }

        [Fact]
        public void A_small_picture_inside_the_text_is_probably_a_logo()
        {
            Photo("small-in-text.png", 1000, 399).InText = true;
            Photo("large-in-text.png", 1000, 400).InText = true;
            Photo("small.png", 100, 100);
            var window = Open();

            Assert.Equal(new[] { false, true, true }, window.Rows.Select(row => row.Tick.Checked));
            Assert.Equal(new[] { "כנראה לוגו", "", "" }, window.Rows.Select(row => row.Note.Text));
            Assert.Equal("2 עמודים", window.Status.Text);
        }

        [Fact]
        public void What_cannot_go_in_is_listed_with_the_reason()
        {
            Photo("a.jpg");
            Text("טבלה.xlsx");
            mail.Files.Add(new MailFile { Name = "locked.jpg", Path = Path.Combine(folder, "none"), Problem = Problem.Damaged });
            Heic("IMG_1.heic", "unknown-codec");
            var window = Open();

            Assert.Equal(new[] { "a.jpg" }, Names(window));
            Assert.Equal(new[]
            {
                "טבלה.xlsx: רק תמונות (JPG, PNG, HEIC) וקובצי PDF נכנסים",
                "locked.jpg: הקובץ פגום או לא נפתח",
                "IMG_1.heic: המחשב הזה לא מצליח לפתוח תמונת אייפון (HEIC). אפשר לבקש מהלקוח JPG",
            }, LeftOut(window));
            Assert.Equal("לא ייכנסו ל-PDF:", window.LeftOutTitle.Text);
        }

        [Fact]
        public void Every_problem_has_a_reason()
        {
            foreach (var problem in Enum.GetValues(typeof(Problem)).Cast<Problem>().Where(problem => problem != Problem.None))
                Assert.False(string.IsNullOrEmpty(PdfWindow.Reason(problem)), problem.ToString());
            Assert.Equal("מוגן בסיסמה", PdfWindow.Reason(Problem.Password));
            Assert.Equal("טופס או סימון שאי אפשר לאחד", PdfWindow.Reason(Problem.Form));
        }

        [Fact]
        public void The_row_says_what_a_pdf_will_lose()
        {
            var path = NewFile("signed.pdf").Path;
            SamplePdf.Form("one", "/FT /Sig /V << /Type /Sig >>", SamplePdf.Look("Signed")).Save(path);
            path = NewFile("noted.pdf").Path;
            SamplePdf.Mark("one", "/Subtype /Text", SamplePdf.Look("icon")).Save(path);
            var window = Open();

            Assert.Equal(new[] { "עמוד אחד. החתימה הדיגיטלית לא תעבור", "עמוד אחד. הערות וקבצים שבתוך ה-PDF לא יעברו" }, window.Rows.Select(row => row.Note.Text));
        }

        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        // Seven files: the list has a scroll bar, and the row is at its narrowest.
        // Outlook draws in the text size of Windows, and so must this test. At 125% the text once grew and the window did not.
        [Fact]
        public void The_whole_warning_can_be_read()
        {
            SetProcessDPIAware();
            var pdf = new SamplePdf { Catalog = "/AcroForm << /Fields [6 0 R] >> /Names << /EmbeddedFiles << /Names [(a.xml) 3 0 R] >> >>" };
            pdf.Page("one", "/Annots [6 0 R]");
            pdf.Add("<< /Type /Annot /Subtype /Widget /T (s) /FT /Sig /V << /Type /Sig >> /Rect [50 600 250 620] /AP << /N 7 0 R >> >>");
            pdf.Add(SamplePdf.Look("Signed"));
            for (var i = 0; i < 119; i++)
                pdf.Page("more");
            pdf.Save(NewFile("contract.pdf").Path);
            for (var i = 0; i < 6; i++)
                Pdf(i + ".pdf", 1);
            var window = Open();
            window.CreateControl();
            window.PerformLayout();

            var note = window.Rows[0].Note;
            Assert.Equal("120 עמודים. חתימה דיגיטלית, הערות וקבצים לא יעברו", note.Text);
            Assert.InRange(TextRenderer.MeasureText(note.Text, note.Font).Width, 1, note.Width);
        }

        [Fact]
        public void The_user_sets_the_order_the_ticks_and_the_direction()
        {
            Photo("a.jpg");
            Pdf("b.pdf", 2);
            Photo("c.jpg");
            Photo("d.jpg");
            var window = Open();

            Click(window.Rows[2].Up);
            Assert.Equal(new[] { "a.jpg", "c.jpg", "b.pdf", "d.jpg" }, Names(window));
            Click(window.Rows[0].Up);
            Click(window.Rows[3].Down);
            Assert.Equal(new[] { "a.jpg", "c.jpg", "b.pdf", "d.jpg" }, Names(window));
            Click(window.Rows[0].Down);
            Assert.Equal(new[] { "c.jpg", "a.jpg", "b.pdf", "d.jpg" }, Names(window));

            Click(window.Rows[0].Turn);
            window.Rows[3].Tick.Checked = false;
            Assert.Equal("4 עמודים", window.Status.Text);

            Click(window.CreateButton);
            using (var pdf = PdfReader.Open(Assert.Single(shown), PdfDocumentOpenMode.Import))
                Assert.Equal(new[] { 595.0, 842.0, 595.0, 595.0 }, pdf.Pages.Cast<PdfSharp.Pdf.PdfPage>().Select(page => page.Width.Point));
        }

        [Fact]
        public void Without_a_tick_there_is_nothing_to_create()
        {
            Photo("a.jpg");
            var window = Open();
            window.Rows[0].Tick.Checked = false;
            Assert.False(window.CreateButton.Enabled);
            Assert.Equal("לא סומן אף קובץ", window.Status.Text);
            window.Rows[0].Tick.Checked = true;
            Assert.True(window.CreateButton.Enabled);
        }

        [Fact]
        public void When_everything_went_in_the_folder_opens_and_the_window_closes()
        {
            Photo("a.jpg");
            Photo("logo.png", 100, 100).InText = true;
            var window = Open();
            Click(window.CreateButton);

            Assert.Equal(Path.Combine(folder, "result", "מסמכים מדנה כהן 2026-12-22.pdf"), Assert.Single(shown));
            Assert.True(File.Exists(shown[0]));
            Assert.True(window.IsDisposed);
        }

        [Fact]
        public void When_files_were_left_out_the_window_says_so_and_stays()
        {
            Photo("a.jpg");
            Text("b.xlsx");
            Text("c.docx");
            var window = Open();
            Click(window.CreateButton);

            Assert.False(window.IsDisposed);
            Assert.Equal("ה-PDF נוצר, אבל 2 קבצים לא נכנסו:", window.LeftOutTitle.Text);
            Assert.Equal(2, LeftOut(window).Length);
            Assert.Empty(shown);
            Assert.Equal("פתח את התיקייה", window.CreateButton.Text);
            Assert.Equal("סגור", window.StopButton.Text);

            Click(window.CreateButton);
            Assert.True(File.Exists(Assert.Single(shown)));
            Assert.True(window.IsDisposed);
        }

        [Fact]
        public void One_file_that_was_left_out_is_written_as_one()
        {
            Photo("a.jpg");
            Text("b.xlsx");
            var window = Open();
            Click(window.CreateButton);
            Assert.Equal("ה-PDF נוצר, אבל קובץ אחד לא נכנס:", window.LeftOutTitle.Text);
        }

        [Fact]
        public void A_file_that_fails_while_making_stops_everything_and_moves_to_the_list()
        {
            Photo("a.jpg");
            var broken = Photo("b.jpg");
            var window = Open();
            File.WriteAllText(broken.Path, "text");
            Click(window.CreateButton);

            Assert.Empty(Results());
            Assert.Empty(shown);
            Assert.Equal(new[] { "a.jpg" }, Names(window));
            Assert.StartsWith("b.jpg: ", Assert.Single(LeftOut(window)));
            Assert.Contains("ה-PDF לא נוצר", window.Message.Text);
            Assert.True(window.CreateButton.Enabled);

            Click(window.CreateButton);
            Assert.Single(Results());
            Assert.Equal("ה-PDF נוצר, אבל קובץ אחד לא נכנס:", window.LeftOutTitle.Text);
        }

        [Fact]
        public void When_the_pdf_cannot_be_saved_the_window_says_why_and_stays()
        {
            Photo("a.jpg");
            var window = Open(made => throw new IOException("the disk is full"));
            Click(window.CreateButton);
            Assert.Equal("אי אפשר לשמור את הקובץ. the disk is full", window.Message.Text);
            Assert.True(window.CreateButton.Enabled);
            Assert.Empty(shown);
        }

        [Fact]
        public void When_the_folder_cannot_be_opened_the_user_still_knows_where_the_file_is()
        {
            Photo("a.jpg");
            var window = Open(null, path => throw new InvalidOperationException());
            Click(window.CreateButton);
            Assert.False(window.IsDisposed);
            Assert.Contains("מסמכים מדנה כהן 2026-12-22.pdf", window.Message.Text);
            Assert.Contains("נשמר", window.Message.Text);
            Assert.False(window.CreateButton.Visible);
        }

        [Fact]
        public void An_unexpected_error_does_not_leave_the_background()
        {
            Photo("a.jpg");
            var window = Open(made => throw new InvalidOperationException());
            Click(window.CreateButton);
            Assert.Equal("משהו השתבש, נסה שוב", window.Message.Text);
        }

        [Fact]
        public void Closing_while_the_files_are_read_waits_and_saves_nothing()
        {
            Photo("a.jpg");
            Photo("b.jpg");
            Action work = null;
            var window = New();
            window.InBackground = later => work = later;
            window.Start();
            Assert.False(window.CreateButton.Enabled);

            var handle = window.Handle;
            window.Close();
            Assert.False(window.IsDisposed);

            work();
            Assert.True(window.IsDisposed);
            Assert.Empty(window.Rows);
        }

        // A file that is never finished must not keep Outlook locked.
        [Fact]
        public void Closing_twice_does_not_wait()
        {
            Photo("a.jpg");
            var window = New();
            window.InBackground = later => { };
            window.Start();
            var handle = window.Handle;
            window.Close();
            Assert.Contains("לחיצה נוספת", window.Status.Text);
            Assert.True(window.StopButton.Enabled);
            window.Close();
            Assert.True(window.IsDisposed);
        }

        [Fact]
        public void Closing_while_the_pdf_is_moved_to_its_place_takes_it_back()
        {
            Photo("a.jpg");
            Text("b.xlsx");
            PdfWindow window = null;
            window = Open(made =>
            {
                window.Close();
                var path = Path.Combine(folder, "result", "made.pdf");
                File.Move(made, path);
                return path;
            });
            var handle = window.Handle;
            Click(window.CreateButton);
            Assert.True(window.IsDisposed);
            Assert.Empty(Results());
            Assert.Empty(shown);
        }

        [Fact]
        public void Closing_while_the_pdf_is_made_saves_nothing()
        {
            Photo("a.jpg");
            Action work = null;
            var window = Open();
            window.InBackground = later => work = later;
            var handle = window.Handle;
            Click(window.CreateButton);
            window.Close();
            work();
            Assert.True(window.IsDisposed);
            Assert.Empty(Results());
            Assert.Empty(shown);
        }

        [Fact]
        public void The_window_is_in_hebrew_with_the_credit()
        {
            Photo("a.jpg");
            var window = Open();
            Assert.Equal("הכול ל-PDF אחד", window.Text);
            Assert.Equal(RightToLeft.Yes, window.RightToLeft);
            Assert.Equal("צור PDF", window.CreateButton.Text);
            Assert.Equal("ביטול", window.StopButton.Text);
            Assert.Equal("נבנה באהבה על ידי Soulitek.co.il", window.CreditLabel.Text);
            typeof(LinkLabel).GetMethod("OnLinkClicked", BindingFlags.Instance | BindingFlags.NonPublic)
                .Invoke(window.CreditLabel, new object[] { new LinkLabelLinkClickedEventArgs(window.CreditLabel.Links[0]) });
            Assert.Equal("https://soulitek.co.il", Assert.Single(opened));
        }

        private static string[] Names(PdfWindow window) => window.Rows.Select(row => Plain(row.Caption.Text)).ToArray();

        private static string[] LeftOut(PdfWindow window) => Plain(window.LeftOutList.Text).Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries).Select(line => line.TrimStart('•', ' ')).ToArray();

        /// <summary>Without the marks that keep foreign names in their place inside Hebrew text.</summary>
        private static string Plain(string text) => text.Replace("\u200E", "").Replace("\u200F", "").Replace("\r", "");

        private static void Click(Button button) =>
            typeof(Button).GetMethod("OnClick", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(button, new object[] { EventArgs.Empty });

        private string[] Results() => Directory.Exists(Path.Combine(folder, "result")) ? Directory.GetFiles(Path.Combine(folder, "result")) : new string[0];

        private PdfWindow New(Func<string, string> keep = null, Action<string> show = null)
        {
            var result = Directory.CreateDirectory(Path.Combine(folder, "result")).FullName;
            var window = new PdfWindow(mail, new Maker(), Path.Combine(folder, "making"),
                keep ?? (made => ResultFile.Keep(made, result, ResultFile.NameFor(mail.Sender, mail.Date))), show ?? shown.Add, opened.Add)
            {
                InBackground = work => work(),
                OnWindow = work => work(),
            };
            windows.Add(window);
            return window;
        }

        private PdfWindow Open(Func<string, string> keep = null, Action<string> show = null)
        {
            var window = New(keep, show);
            window.Start();
            return window;
        }

        private MailFile NewFile(string name)
        {
            var file = new MailFile { Name = name, Path = Path.Combine(folder, (mail.Files.Count + 1).ToString()) };
            mail.Files.Add(file);
            return file;
        }

        private MailFile Photo(string name, int width = 900, int height = 700)
        {
            var file = NewFile(name);
            using (var picture = Samples.Corners(width, height))
                picture.Save(file.Path, ImageFormat.Png);
            return file;
        }

        private void Heic(string name, string sample) => File.Copy(Samples.Heic(sample), NewFile(name).Path);

        private void Text(string name) => File.WriteAllText(NewFile(name).Path, "text");

        private void Pdf(string name, int pages)
        {
            var pdf = new SamplePdf();
            for (var i = 0; i < pages; i++)
                pdf.Page("page");
            pdf.Save(NewFile(name).Path);
        }
    }
}
