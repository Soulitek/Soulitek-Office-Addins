using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using PdfSharp.Pdf;
using PdfSharp.Pdf.Advanced;
using PdfSharp.Pdf.IO;

namespace PdfMaker
{
    /// <summary>
    /// A PDF file from the email. Its pages are copied as they are. What lies on top of them (form
    /// fields, stamps, drawings) belongs to the file and not to the page, and gets lost or mixed up
    /// when files are joined. So it is drawn into the page first.
    /// </summary>
    internal static class PdfFile
    {
        private static readonly string[] LinksAndWindows = { "/Link", "/Popup" };
        private static readonly string[] Notes = { "/Text", "/FileAttachment" };
        private static readonly string[] MarksOnText = { "/Highlight", "/Underline", "/StrikeOut", "/Squiggly", "/Caret" };

        public static FileReport Look(string path)
        {
            using (var pdf = Open(path))
            {
                var catalog = pdf.Internals.Catalog.Elements;
                return new FileReport
                {
                    IsPdf = true,
                    Pages = pdf.PageCount,
                    Signed = IsSigned(FormOf(pdf)?.Elements.GetArray("/Fields"), null, new HashSet<PdfDictionary>()),
                    HasExtras = catalog.GetDictionary("/Names")?.Elements.GetDictionary("/EmbeddedFiles") != null
                        || pdf.Pages.Cast<PdfPage>().SelectMany(VisibleMarksOf).Any(StaysBehind),
                };
            }
        }

        public static void AddTo(PdfDocument target, string path)
        {
            using (var pdf = Open(path))
            {
                var pages = pdf.Pages.Cast<PdfPage>().ToList();
                // All pages before the first is copied: pages can share one list of pieces.
                foreach (var page in pages)
                    DrawMarks(pdf, page);
                foreach (var page in pages)
                {
                    var added = target.AddPage(page);
                    // How much to enlarge the page. PDFsharp does not copy it.
                    if (page.Elements.ContainsKey("/UserUnit"))
                        added.Elements.SetReal("/UserUnit", page.Elements.GetReal("/UserUnit"));
                }
            }
        }

        private static PdfDocument Open(string path)
        {
            if (IsCutInLastUpdate(path))
                throw new ProblemException(Problem.Damaged);
            var needsPassword = false;
            PdfDocument pdf;
            try
            {
                pdf = PdfReader.Open(path, PdfDocumentOpenMode.Import, asked =>
                {
                    needsPassword = true;
                    asked.Abort = true;
                });
            }
            catch (Exception) when (needsPassword)
            {
                throw new ProblemException(Problem.Password);
            }
            if (needsPassword)
                throw new ProblemException(Problem.Password);

            try
            {
                Check(pdf);
                return pdf;
            }
            catch
            {
                pdf.Dispose();
                throw;
            }
        }

        /// <summary>
        /// Filling or signing a PDF can add to its end and leave the older version in front. When the
        /// addition is cut, PDFsharp silently opens the older version. A whole PDF ends with an end mark.
        /// </summary>
        private static bool IsCutInLastUpdate(string path)
        {
            bool ended = false, cut = false;
            foreach (var line in File.ReadLines(path, Encoding.GetEncoding(28591)))
            {
                int end = line.LastIndexOf("%%EOF", StringComparison.Ordinal), part = line.LastIndexOf(" obj", StringComparison.Ordinal);
                if (end < 0 && part < 0)
                    continue;
                ended |= end >= 0;
                cut = ended && part > end;
            }
            return cut;
        }

        /// <summary>PDFsharp follows the list of pages without end when it holds itself, and that would close Outlook.</summary>
        private static bool HoldsItself(PdfDictionary pages)
        {
            var seen = new HashSet<PdfDictionary>();
            var left = new Stack<PdfDictionary>();
            left.Push(pages);
            while (left.Count > 0)
            {
                var item = left.Pop();
                var kids = item?.Elements.GetArray("/Kids");
                if (kids == null)
                    continue;
                if (!seen.Add(item))
                    return true;
                for (var i = 0; i < kids.Elements.Count; i++)
                    left.Push(kids.Elements.GetDictionary(i));
            }
            return false;
        }

        private static void Check(PdfDocument pdf)
        {
            var catalog = pdf.Internals.Catalog.Elements;
            if (HoldsItself(catalog.GetDictionary("/Pages")))
                throw new ProblemException(Problem.Damaged);
            if (catalog.GetDictionary("/Collection") != null)
                throw new ProblemException(Problem.Portfolio);
            // Only Adobe Reader can draw such a form. For the others there is a page that says "please wait".
            var form = FormOf(pdf)?.Elements;
            if (catalog.GetBoolean("/NeedsRendering") || form != null && form.ContainsKey("/XFA") && !(form.GetArray("/Fields")?.Elements.Count > 0))
                throw new ProblemException(Problem.Form);
            // The list of hidden layers belongs to the file. Without it, everything is shown.
            var layers = catalog.GetDictionary("/OCProperties")?.Elements.GetDictionary("/D")?.Elements;
            if (layers != null && (layers.GetArray("/OFF")?.Elements.Count > 0 || layers.GetName("/BaseState") == "/OFF"))
                throw new ProblemException(Problem.Layers);
            if (pdf.PageCount == 0)
                throw new ProblemException(Problem.Damaged);

            var drawAgain = form?.GetBoolean("/NeedAppearances") == true;
            if (pdf.Pages.Cast<PdfPage>().SelectMany(VisibleMarksOf).Any(mark => KindOf(mark) == "/Widget" ? LosesItsValue(mark, drawAgain) : HasNoPicture(mark)))
                throw new ProblemException(Problem.Form);
        }

        private static PdfDictionary FormOf(PdfDocument pdf) => pdf.Internals.Catalog.Elements.GetDictionary("/AcroForm");

        private static bool IsSigned(PdfArray fields, string kind, HashSet<PdfDictionary> seen)
        {
            if (fields == null)
                return false;
            for (var i = 0; i < fields.Elements.Count; i++)
            {
                var field = fields.Elements.GetDictionary(i);
                if (field == null || !seen.Add(field))
                    continue;
                var own = field.Elements.ContainsKey("/FT") ? field.Elements.GetName("/FT") : kind;
                if (own == "/Sig" && field.Elements.ContainsKey("/V") || IsSigned(field.Elements.GetArray("/Kids"), own, seen))
                    return true;
            }
            return false;
        }

        private static IEnumerable<PdfDictionary> VisibleMarksOf(PdfPage page)
        {
            const int hidden = 2, notOnScreen = 32;
            var marks = page.Elements.GetArray("/Annots");
            for (var i = 0; i < (marks?.Elements.Count ?? 0); i++)
            {
                var mark = marks.Elements.GetDictionary(i);
                if (mark != null && (mark.Elements.GetInteger("/F") & (hidden | notOnScreen)) == 0)
                    yield return mark;
            }
        }

        private static string KindOf(PdfDictionary mark) => mark.Elements.GetName("/Subtype");

        /// <summary>
        /// A typed text, a drawn signature or a stamp that Adobe Reader draws by itself. The joined file
        /// cannot. A mark on text is different: the text under it stays, and the row says what is lost.
        /// </summary>
        private static bool HasNoPicture(PdfDictionary mark)
        {
            var kind = KindOf(mark);
            return !LinksAndWindows.Contains(kind) && !Notes.Contains(kind) && !MarksOnText.Contains(kind) && LookOf(mark) == null;
        }

        /// <summary>Something that the user sees or can open in the file, and that will not be in the joined one.</summary>
        private static bool StaysBehind(PdfDictionary mark)
        {
            var kind = KindOf(mark);
            if (kind == "/Widget" || LinksAndWindows.Contains(kind))
                return false;
            return Notes.Contains(kind) || LookOf(mark) == null
                || MarksOnText.Contains(kind) && !string.IsNullOrWhiteSpace(mark.Elements.GetString("/Contents"));
        }

        /// <summary>A field with a value that is not drawn: Adobe Reader would draw it, the joined file cannot.</summary>
        private static bool LosesItsValue(PdfDictionary field, bool drawAgain)
        {
            var value = Inherited(field, "/V");
            if (!IsFilled(value))
                return false;
            switch ((Inherited(field, "/FT") as PdfName)?.Value)
            {
                // "Off" is right for the other boxes of a group. The box that has a picture for the value should be on.
                case "/Btn": return field.Elements.GetName("/AS") == "/Off"
                    ? drawAgain && value is PdfName state && field.Elements.GetDictionary("/AP")?.Elements.GetDictionary("/N")?.Elements.ContainsKey(state.Value) == true
                    : LookOf(field) == null;
                case "/Tx":
                case "/Ch": return drawAgain || !DrawsText(LookOf(field));
                default: return false;
            }
        }

        private static PdfItem Inherited(PdfDictionary field, string key)
        {
            for (var depth = 0; field != null && depth < 20; depth++, field = field.Elements.GetDictionary("/Parent"))
                if (field.Elements.ContainsKey(key))
                    return field.Elements[key] is PdfReference reference ? reference.Value : field.Elements[key];
            return null;
        }

        private static bool IsFilled(PdfItem value)
        {
            switch (value)
            {
                case null:
                case PdfNull _: return false;
                case PdfString text: return !string.IsNullOrWhiteSpace(text.Value);
                case PdfStringObject text: return !string.IsNullOrWhiteSpace(text.Value);
                case PdfName name: return name.Value != "/Off" && name.Value != "/";
                case PdfArray list: return list.Elements.Count > 0;
                default: return true;
            }
        }

        private static bool DrawsText(PdfDictionary look)
        {
            var drawing = look == null ? "" : Encoding.ASCII.GetString(look.Stream.UnfilteredValue);
            var hasLetters = Regex.IsMatch(drawing, @"[(](?!\s*[)])|<\s*[0-9A-Fa-f]");
            return drawing.Contains(" Do") || hasLetters && new[] { "Tj", "TJ", "'", "\"" }.Any(drawing.Contains);
        }

        /// <summary>The picture of a mark. A tick box has one for each state.</summary>
        private static PdfDictionary LookOf(PdfDictionary mark)
        {
            var look = mark.Elements.GetDictionary("/AP")?.Elements.GetDictionary("/N");
            if (look == null || look.Stream != null)
                return look;
            var state = mark.Elements.GetName("/AS");
            look = string.IsNullOrEmpty(state) ? null : look.Elements.GetDictionary(state);
            return look?.Stream == null ? null : look;
        }

        private static void DrawMarks(PdfDocument pdf, PdfPage page)
        {
            var drawing = new StringBuilder();
            foreach (var mark in VisibleMarksOf(page))
            {
                var kind = KindOf(mark);
                var look = LinksAndWindows.Contains(kind) || Notes.Contains(kind) ? null : LookOf(mark);
                if (look == null)
                    continue;

                // On a mark these may be missing. On a piece of a page they may not.
                look.Elements.SetName("/Type", "/XObject");
                look.Elements.SetName("/Subtype", "/Form");
                var fonts = FormOf(pdf)?.Elements["/DR"];
                if (!look.Elements.ContainsKey("/Resources") && fonts != null)
                    look.Elements["/Resources"] = fonts.Clone();

                drawing.Append("q ").Append(PlaceOf(mark, look)).Append(" cm ").Append(NameFor(look, pdf, page)).Append(" Do Q\n");
            }
            page.Elements.Remove("/Annots");
            if (drawing.Length == 0)
                return;
            // The page may end turned or enlarged. q and Q around it undo that.
            page.Contents.PrependContent().CreateStream(Encoding.ASCII.GetBytes("q\n"));
            page.Contents.AppendContent().CreateStream(Encoding.ASCII.GetBytes("\nQ\n" + drawing));
        }

        /// <summary>Puts the piece on the page's list of pieces, under a name that is still free.</summary>
        private static string NameFor(PdfDictionary look, PdfDocument pdf, PdfPage page)
        {
            var pieces = Child(Child(page, "/Resources", pdf), "/XObject", pdf);
            var number = 1;
            while (pieces.Elements.ContainsKey("/Mark" + number))
                number++;
            pieces.Elements["/Mark" + number] = look.Reference;
            return "/Mark" + number;
        }

        private static PdfDictionary Child(PdfDictionary parent, string key, PdfDocument pdf)
        {
            var child = parent.Elements.GetDictionary(key);
            if (child == null)
                parent.Elements[key] = child = new PdfDictionary(pdf);
            return child;
        }

        /// <summary>
        /// How the PDF standard places a mark: its own box, after its own matrix, is stretched
        /// to fill the mark's rectangle on the page. (ISO 32000-1, 12.5.5)
        /// </summary>
        private static string PlaceOf(PdfDictionary mark, PdfDictionary look)
        {
            var rectangle = mark.Elements.GetRectangle("/Rect");
            var box = look.Elements.GetRectangle("/BBox");
            var numbers = look.Elements.GetArray("/Matrix");
            var m = numbers == null ? new double[] { 1, 0, 0, 1, 0, 0 } : Enumerable.Range(0, 6).Select(numbers.Elements.GetReal).ToArray();

            var x = new[] { box.X1, box.X2 }.SelectMany(a => new[] { box.Y1, box.Y2 }, (a, b) => m[0] * a + m[2] * b + m[4]).ToArray();
            var y = new[] { box.X1, box.X2 }.SelectMany(a => new[] { box.Y1, box.Y2 }, (a, b) => m[1] * a + m[3] * b + m[5]).ToArray();
            double width = x.Max() - x.Min(), height = y.Max() - y.Min();
            var wide = width > 0 ? Math.Abs(rectangle.X2 - rectangle.X1) / width : 1;
            var high = height > 0 ? Math.Abs(rectangle.Y2 - rectangle.Y1) / height : 1;
            var place = new[]
            {
                wide, 0, 0, high,
                Math.Min(rectangle.X1, rectangle.X2) - x.Min() * wide,
                Math.Min(rectangle.Y1, rectangle.Y2) - y.Min() * high,
            };
            return string.Join(" ", place.Select(number => number.ToString("0.#####", CultureInfo.InvariantCulture)));
        }
    }
}
