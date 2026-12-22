using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using PdfMaker;

namespace AllToOnePdf
{
    /// <summary>
    /// The list of files, and the button that makes the PDF. The files are read in the background,
    /// one at a time. The window closes only when the background work has stopped, so the caller
    /// can delete the temporary files right after it.
    /// </summary>
    internal sealed class PdfWindow : Form
    {
        private const string SomethingWentWrong = "משהו השתבש, נסה שוב";
        private const string Stopping = "עוצר... לחיצה נוספת סוגרת מיד";
        private const int RowsInView = 6;

        internal readonly List<FileRow> Rows = new List<FileRow>();
        internal readonly Label About = new Label { AutoSize = true, UseMnemonic = false };
        internal readonly Label LeftOutTitle = new Label { AutoSize = true, Visible = false };
        internal readonly Label LeftOutList = new Label { UseMnemonic = false, Dock = DockStyle.Top };
        internal readonly Label Message = new Label { AutoSize = true, UseMnemonic = false, ForeColor = Color.Firebrick, Visible = false };
        internal readonly Label Status = new Label { AutoSize = true, Anchor = AnchorStyles.Left | AnchorStyles.Right };
        internal readonly Button CreateButton = new Button { Text = "צור PDF", AutoSize = true, Padding = new Padding(8, 2, 8, 2), Enabled = false };
        internal readonly Button StopButton = new Button { Text = "ביטול", AutoSize = true, Padding = new Padding(8, 2, 8, 2), DialogResult = DialogResult.Cancel };
        internal readonly LinkLabel CreditLabel;
        private readonly Panel list = new Panel { AutoScroll = true, BorderStyle = BorderStyle.FixedSingle, BackColor = SystemColors.Window };
        private readonly Panel leftOutPanel = new Panel { AutoScroll = true, Visible = false };

        private readonly MailFiles mail;
        private readonly Maker maker;
        private readonly string making;
        private readonly Func<string, string> keep;
        private readonly Action<string> show;
        private readonly List<KeyValuePair<MailFile, Problem>> leftOut = new List<KeyValuePair<MailFile, Problem>>();
        private string result;
        private bool working;
        private volatile bool stopped;

        internal Action<Action> InBackground = work => new Thread(() => work()) { IsBackground = true }.Start();
        internal Action<Action> OnWindow;

        /// <param name="making">Where the PDF is written first.</param>
        /// <param name="keep">Moves the finished PDF to its place, and returns the place.</param>
        /// <param name="show">Shows the finished PDF in its folder.</param>
        /// <param name="open">Opens the link of the credit.</param>
        public PdfWindow(MailFiles mail, Maker maker, string making, Func<string, string> keep, Action<string> show, Action<string> open)
        {
            this.mail = mail;
            this.maker = maker;
            this.making = making;
            this.keep = keep;
            this.show = show;
            OnWindow = work => BeginInvoke(work);

            Text = "הכול ל-PDF אחד";
            Font = new Font("Segoe UI", 10);
            RightToLeft = RightToLeft.Yes;
            RightToLeftLayout = true;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = MinimizeBox = ShowIcon = ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            Padding = new Padding(Pixels(12));

            var sender = ResultFile.From(mail.Sender);
            About.Text = "מייל " + (sender == "" ? "" : sender + "\u200F, ") + mail.Date.ToString("dd'.'MM'.'yyyy");
            About.Margin = Message.Margin = LeftOutTitle.Margin = new Padding(3, 0, 3, Pixels(8));
            var width = Pixels(620);
            list.Width = width;
            FitList(mail.Files.Count(file => file.Problem == Problem.None));
            list.Margin = new Padding(3, 0, 3, Pixels(10));
            leftOutPanel.Width = width;
            leftOutPanel.Margin = new Padding(3, 0, 3, Pixels(8));
            leftOutPanel.Controls.Add(LeftOutList);
            Message.MaximumSize = new Size(width, 0);

            var buttons = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false, Anchor = AnchorStyles.Right, Margin = new Padding(0) };
            buttons.Controls.Add(CreateButton);
            buttons.Controls.Add(StopButton);
            CreditLabel = Credit.CreateLabel(open);
            CreditLabel.Font = new Font("Segoe UI", 8.5f);
            CreditLabel.Margin = new Padding(3, Pixels(10), 3, 0);

            var parts = new TableLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 2, RowCount = 0, Dock = DockStyle.Fill };
            parts.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            parts.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            foreach (var part in new Control[] { About, list, LeftOutTitle, leftOutPanel, Message })
                AddRow(parts, part);
            parts.Controls.Add(Status, 0, parts.RowCount);
            parts.Controls.Add(buttons, 1, parts.RowCount++);
            AddRow(parts, CreditLabel);
            Controls.Add(parts);

            AcceptButton = CreateButton;
            CancelButton = StopButton;
            CreateButton.Click += (_, args) =>
            {
                if (result == null)
                    Create();
                else
                    ShowResult();
            };
            StopButton.Click += (_, args) => Close();
        }

        /// <summary>A number of pixels at the usual size, in the size that this screen uses.</summary>
        private static int Pixels(int number)
        {
            // Not DeviceDpi: inside Outlook it is always 96, while the text does grow with the setting of Windows.
            const int dotsPerInch = 88;
            using (var screen = Graphics.FromHwnd(IntPtr.Zero))
            {
                var handle = screen.GetHdc();
                var dpi = GetDeviceCaps(handle, dotsPerInch);
                screen.ReleaseHdc(handle);
                return number * dpi / 96;
            }
        }

        [DllImport("gdi32.dll")]
        private static extern int GetDeviceCaps(IntPtr screen, int what);

        /// <summary>
        /// A name as it is, also when it is foreign and stands inside Hebrew text. Without the
        /// marks, "2041.jpg" is shown as "jpg.2041".
        /// </summary>
        internal static string InHebrew(string name) => "\u200E" + name + "\u200F";

        internal static string PagesText(int pages) => pages == 1 ? "עמוד אחד" : pages + " עמודים";

        internal static string Reason(Problem problem)
        {
            switch (problem)
            {
                case Problem.NotSupported: return "רק תמונות (JPG, PNG, HEIC) וקובצי PDF נכנסים";
                case Problem.Damaged: return "הקובץ פגום או לא נפתח";
                case Problem.CannotOpenHeic: return "המחשב הזה לא מצליח לפתוח תמונת אייפון (HEIC). אפשר לבקש מהלקוח JPG";
                case Problem.Password: return "מוגן בסיסמה";
                case Problem.Form: return "טופס או סימון שאי אפשר לאחד";
                case Problem.Portfolio: return "קובץ PDF שיש בתוכו קבצים אחרים";
                case Problem.Layers: return "קובץ PDF עם שכבות מוסתרות";
                case Problem.TooLarge: return "הקובץ גדול מדי";
                default: return "";
            }
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            Start();
        }

        /// <summary>Reads all files, so the user sees a problem before pressing the button.</summary>
        internal void Start()
        {
            Work(() =>
            {
                for (var i = 0; i < mail.Files.Count && !stopped; i++)
                {
                    var file = mail.Files[i];
                    Report("בודק קובץ " + (i + 1) + " מתוך " + mail.Files.Count + "...");
                    var report = file.Problem == Problem.None ? maker.Look(file.Path) : new FileReport { Problem = file.Problem };
                    if (stopped)
                        return;
                    OnWindow(() =>
                    {
                        if (report.Problem == Problem.None)
                            AddFile(file, report);
                        else
                            LeaveOut(file, report.Problem);
                    });
                }
            });
        }

        private void Create()
        {
            Message.Visible = false;
            var chosen = Rows.Where(row => row.Tick.Checked).Select(row => new { Row = row, row.File.Path, row.QuarterTurns }).ToList();
            Work(() =>
            {
                maker.Begin();
                for (var i = 0; i < chosen.Count && !stopped; i++)
                {
                    Report("מוסיף קובץ " + (i + 1) + " מתוך " + chosen.Count + "...");
                    var file = chosen[i];
                    var problem = maker.Add(file.Path, file.QuarterTurns);
                    if (problem == Problem.None)
                        continue;
                    OnWindow(() => Failed(file.Row, problem));
                    return;
                }
                if (stopped)
                    return;
                try
                {
                    Report("שומר...");
                    maker.Save(making);
                    if (stopped)
                        return;
                    var path = keep(making);
                    if (stopped)
                    {
                        File.Delete(path);
                        return;
                    }
                    OnWindow(() => Done(path));
                }
                catch (Exception e) when (e is IOException || e is UnauthorizedAccessException)
                {
                    OnWindow(() => Tell("אי אפשר לשמור את הקובץ. " + e.Message));
                }
            });
        }

        /// <summary>Runs in the background. No error may leave it, because that would close Outlook.</summary>
        private void Work(Action work)
        {
            working = true;
            list.Enabled = CreateButton.Enabled = false;
            InBackground(() =>
            {
                try
                {
                    try
                    {
                        work();
                    }
                    catch (Exception)
                    {
                        OnWindow(() => Tell(SomethingWentWrong));
                    }
                    OnWindow(Rest);
                }
                catch (Exception)
                {
                    // The window itself is gone. There is nobody to tell.
                }
            });
        }

        private void Rest()
        {
            working = false;
            if (stopped)
            {
                Close();
                return;
            }
            list.Enabled = true;
            FitList(Rows.Count);
            CountPages();
            if (CreateButton.Enabled)
                CreateButton.Select();
            Refresh(); // Parts moved. Without this, pieces of the old picture can stay on the screen.
        }

        private void FitList(int rows) => list.Height = Pixels(64) * Math.Max(1, Math.Min(RowsInView, rows)) + 2;

        private void Report(string text) => OnWindow(() => Status.Text = stopped ? Stopping : text);

        private void Tell(string text)
        {
            Message.Text = text;
            Message.Visible = true;
        }

        private void AddFile(MailFile file, FileReport report)
        {
            var row = new FileRow(file, report, Pixels);
            row.Tick.CheckedChanged += (sender, args) => CountPages();
            row.Up.Click += (sender, args) => MoveRow(row, -1);
            row.Down.Click += (sender, args) => MoveRow(row, 1);
            Rows.Add(row);
            list.Controls.Add(row);
            Arrange();
        }

        private void MoveRow(FileRow row, int by)
        {
            var place = Rows.IndexOf(row) + by;
            if (place < 0 || place >= Rows.Count)
                return;
            Rows.Remove(row);
            Rows.Insert(place, row);
            Arrange();
            list.ScrollControlIntoView(row);
        }

        // The last control of a panel is the one at the top.
        private void Arrange()
        {
            for (var i = 0; i < Rows.Count; i++)
                list.Controls.SetChildIndex(Rows[i], Rows.Count - 1 - i);
        }

        private void CountPages()
        {
            if (working || result != null)
                return;
            var pages = Rows.Where(row => row.Tick.Checked).Sum(row => row.Pages);
            Status.Text = pages == 0 ? "לא סומן אף קובץ" : PagesText(pages);
            CreateButton.Enabled = pages > 0;
        }

        private void LeaveOut(MailFile file, Problem problem)
        {
            leftOut.Add(new KeyValuePair<MailFile, Problem>(file, problem));
            LeftOutTitle.Text = "לא ייכנסו ל-PDF:";
            LeftOutList.Text = string.Join("\n", leftOut.Select(item => "• " + InHebrew(item.Key.Name) + ": " + Reason(item.Value)));
            LeftOutList.Height = LeftOutList.GetPreferredSize(new Size(leftOutPanel.Width - SystemInformation.VerticalScrollBarWidth, 0)).Height;
            leftOutPanel.Height = Math.Min(LeftOutList.Height, Pixels(120));
            LeftOutTitle.Visible = leftOutPanel.Visible = true;
        }

        private void Failed(FileRow row, Problem problem)
        {
            Rows.Remove(row);
            list.Controls.Remove(row);
            LeaveOut(row.File, problem);
            Tell("ה-PDF לא נוצר, כי " + InHebrew(row.File.Name) + " לא נכנס. אפשר ללחוץ שוב וליצור אותו בלי הקובץ הזה.");
            row.Dispose();
        }

        private void Done(string path)
        {
            result = path;
            if (leftOut.Count == 0)
            {
                ShowResult();
                return;
            }
            LeftOutTitle.Text = leftOut.Count == 1 ? "ה-PDF נוצר, אבל קובץ אחד לא נכנס:" : "ה-PDF נוצר, אבל " + leftOut.Count + " קבצים לא נכנסו:";
            LeftOutTitle.Font = new Font(Font, FontStyle.Bold);
            CreateButton.Text = "פתח את התיקייה";
            CreateButton.Enabled = true;
            End();
        }

        private void ShowResult()
        {
            try
            {
                show(result);
            }
            catch (Exception)
            {
                Message.ForeColor = SystemColors.ControlText;
                Tell("ה-PDF נשמר בתיקייה " + InHebrew(Path.GetDirectoryName(result)) + " בשם " + InHebrew(Path.GetFileName(result)));
                CreateButton.Visible = false;
                End();
                return;
            }
            stopped = true;
            if (!working)
                Close();
        }

        private void End()
        {
            list.Visible = false;
            Status.Text = "";
            StopButton.Text = "סגור";
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            base.OnFormClosing(e);
            if (!working)
                return;
            // The background work stops after the file it is on, and then closes the window. Closing again
            // does not wait: a damaged file may never be finished, and Outlook is locked until then.
            var again = stopped;
            stopped = true;
            Status.Text = Stopping;
            e.Cancel = !again && e.CloseReason != CloseReason.WindowsShutDown;
        }

        private static void AddRow(TableLayoutPanel parts, Control part)
        {
            parts.Controls.Add(part, 0, parts.RowCount++);
            parts.SetColumnSpan(part, 2);
        }
    }
}
