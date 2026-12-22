using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using PdfMaker;

namespace AllToOnePdf
{
    /// <summary>One photo or PDF in the window.</summary>
    internal sealed class FileRow : TableLayoutPanel
    {
        // A picture inside the text of the email with a shorter side than this is probably a logo.
        private const int SmallestPhoto = 400;

        internal readonly CheckBox Tick = new CheckBox { AutoSize = true, Anchor = AnchorStyles.None, Checked = true };
        internal readonly Label Caption = new Label { AutoSize = false, AutoEllipsis = true, UseMnemonic = false, Dock = DockStyle.Fill, TextAlign = ContentAlignment.BottomLeft };
        internal readonly Label Note = new Label { AutoSize = false, AutoEllipsis = true, UseMnemonic = false, Dock = DockStyle.Fill, ForeColor = SystemColors.GrayText };
        internal readonly Button Up = new Button { Text = "↑", AccessibleName = "הזז למעלה", Dock = DockStyle.Fill };
        internal readonly Button Down = new Button { Text = "↓", AccessibleName = "הזז למטה", Dock = DockStyle.Fill };
        internal readonly Button Turn = new Button { Text = "סובב", Dock = DockStyle.Fill };
        private readonly PictureBox picture = new PictureBox { SizeMode = PictureBoxSizeMode.Zoom, Dock = DockStyle.Fill };

        public FileRow(MailFile file, FileReport report, Func<int, int> pixels)
        {
            File = file;
            Pages = report.Pages;
            CanTurn = !report.IsPdf;
            Dock = DockStyle.Top;
            Height = pixels(64);
            ColumnCount = 6;
            RowCount = 2;
            foreach (var width in new[] { 28, 68, 0, 36, 36, 64 })
                ColumnStyles.Add(width == 0 ? new ColumnStyle(SizeType.Percent, 100) : new ColumnStyle(SizeType.Absolute, pixels(width)));
            RowStyles.Add(new RowStyle(SizeType.Percent, 50));
            RowStyles.Add(new RowStyle(SizeType.Percent, 50));

            var logo = CanTurn && file.InText && report.ShortSide < SmallestPhoto;
            Tick.Checked = !logo;
            Tick.AccessibleName = file.Name;
            Caption.Text = PdfWindow.InHebrew(file.Name);
            Note.Text = string.Join(". ", new[]
            {
                report.IsPdf ? PdfWindow.PagesText(report.Pages) : null,
                logo ? "כנראה לוגו" : null,
                report.Signed && report.HasExtras ? "חתימה דיגיטלית, הערות וקבצים לא יעברו"
                    : report.Signed ? "החתימה הדיגיטלית לא תעבור"
                    : report.HasExtras ? "הערות וקבצים שבתוך ה-PDF לא יעברו" : null,
            }.Where(note => note != null));
            picture.Image = CanTurn ? Picture(report.Thumbnail) : PdfTile();
            Turn.Click += (sender, args) =>
            {
                QuarterTurns = (QuarterTurns + 1) % 4;
                picture.Image.RotateFlip(RotateFlipType.Rotate90FlipNone);
                picture.Refresh();
            };

            Add(Tick, 0, 0, 2);
            Add(picture, 1, 0, 2);
            Add(Caption, 2, 0, 1);
            Add(Note, 2, 1, 1);
            Add(Up, 3, 0, 2);
            Add(Down, 4, 0, 2);
            if (CanTurn)
                Add(Turn, 5, 0, 2);
            Up.Margin = Down.Margin = Turn.Margin = new Padding(pixels(3), pixels(15), pixels(3), pixels(15));
        }

        public MailFile File { get; }
        public int Pages { get; }
        public bool CanTurn { get; }
        public int QuarterTurns { get; private set; }

        private void Add(Control control, int column, int row, int rows)
        {
            Controls.Add(control, column, row);
            SetRowSpan(control, rows);
        }

        private static Image Picture(byte[] jpg)
        {
            using (var file = new MemoryStream(jpg))
            using (var image = Image.FromStream(file))
                return new Bitmap(image); // A copy, so the memory stream may close.
        }

        private static Image PdfTile()
        {
            var tile = new Bitmap(120, 150);
            using (var paint = Graphics.FromImage(tile))
            using (var font = new Font("Segoe UI", 34, FontStyle.Bold, GraphicsUnit.Pixel))
            using (var middle = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
            {
                paint.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAlias;
                paint.Clear(Color.White);
                paint.DrawRectangle(Pens.DarkGray, 0, 0, tile.Width - 1, tile.Height - 1);
                paint.FillRectangle(Brushes.Firebrick, 0, 50, tile.Width, 50);
                paint.DrawString("PDF", font, Brushes.White, new RectangleF(0, 50, tile.Width, 50), middle);
            }
            return tile;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
                picture.Image?.Dispose();
            base.Dispose(disposing);
        }
    }
}
