using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace AllToOnePdf.Tests
{
    /// <summary>
    /// Small PDF files written by hand, object by object, so a test can hold exactly the case it needs.
    /// Object 1 is the catalog, 2 the list of pages, 3 the font, 4 the first page and 5 its text.
    /// </summary>
    internal sealed class SamplePdf
    {
        private static readonly Encoding Bytes = Encoding.GetEncoding(28591);
        private readonly List<string> objects = new List<string> { null, null, "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>" };
        private readonly List<int> pages = new List<int>();

        public string Catalog { get; set; } = "";
        public string AllPages { get; set; } = "/MediaBox [0 0 595 842] /Resources << /Font << /F1 3 0 R >> >>";

        public int Add(string content)
        {
            objects.Add(content);
            return objects.Count;
        }

        public static string Stream(string content, string details = "") =>
            "<< " + details + " /Length " + content.Length + " >>\nstream\n" + content + "\nendstream";

        /// <summary>What a mark on the page looks like: a text in a box of 200 x 20.</summary>
        public static string Look(string text) =>
            Stream("BT /F1 12 Tf 2 5 Td (" + text + ") Tj ET", "/Type /XObject /Subtype /Form /BBox [0 0 200 20] /Resources << /Font << /F1 3 0 R >> >>");

        public SamplePdf Page(string text, string details = "")
        {
            pages.Add(Add("<< /Type /Page /Parent 2 0 R /Contents " + (objects.Count + 2) + " 0 R " + details + " >>"));
            Add(Stream("BT /F1 24 Tf 50 700 Td (" + text + ") Tj ET"));
            return this;
        }

        /// <summary>A page with one field.</summary>
        public static SamplePdf Form(string text, string field, string look, string form = "")
        {
            var pdf = Mark(text, "/Subtype /Widget /T (name) " + field, look);
            pdf.Catalog = "/AcroForm << /Fields [6 0 R] " + form + " >>";
            return pdf;
        }

        /// <summary>A page with one mark, such as a field, a stamp or a note.</summary>
        public static SamplePdf Mark(string text, string mark, string look)
        {
            var pdf = new SamplePdf().Page(text, "/Annots [6 0 R]");
            pdf.Add("<< /Type /Annot /P 4 0 R /Rect [50 600 250 620] " + mark + (look == null ? "" : " /AP << /N 7 0 R >>") + " >>");
            if (look != null)
                pdf.Add(look);
            return pdf;
        }

        public void Save(string path)
        {
            objects[0] = "<< /Type /Catalog /Pages 2 0 R " + Catalog + " >>";
            objects[1] = "<< /Type /Pages /Count " + pages.Count + " /Kids [" + string.Join(" ", pages.ConvertAll(page => page + " 0 R")) + "] " + AllPages + " >>";
            var file = new StringBuilder("%PDF-1.7\n");
            var places = new List<int>();
            for (var i = 0; i < objects.Count; i++)
            {
                places.Add(file.Length);
                file.Append(i + 1).Append(" 0 obj\n").Append(objects[i]).Append("\nendobj\n");
            }
            var table = file.Length;
            file.Append("xref\n0 ").Append(objects.Count + 1).Append("\n0000000000 65535 f \n");
            foreach (var place in places)
                file.Append(place.ToString("D10", CultureInfo.InvariantCulture)).Append(" 00000 n \n");
            file.Append("trailer\n<< /Size ").Append(objects.Count + 1).Append(" /Root 1 0 R >>\nstartxref\n").Append(table).Append("\n%%EOF\n");
            File.WriteAllBytes(path, Bytes.GetBytes(file.ToString()));
        }

        /// <summary>A small file that PDFsharp never finishes reading: "the table before this one" is the table itself.</summary>
        public static void SaveNeverEnding(string path)
        {
            new SamplePdf().Page("one").Save(path);
            var file = Bytes.GetString(File.ReadAllBytes(path));
            var table = file.Substring(file.LastIndexOf("startxref", System.StringComparison.Ordinal)).Split('\n')[1];
            File.WriteAllBytes(path, Bytes.GetBytes(file.Replace("/Root 1 0 R", "/Root 1 0 R /Prev " + table)));
        }

        /// <summary>A form that was filled later: what was typed is added after the end of the first version. Returns where that starts.</summary>
        public static int SaveFilledLater(string path)
        {
            Form("one", "/FT /Tx", null).Save(path);
            var first = Bytes.GetString(File.ReadAllBytes(path));
            var field = "6 0 obj\n<< /Type /Annot /P 4 0 R /Rect [50 600 250 620] /Subtype /Widget /T (name) /FT /Tx /V (Dana) /AP << /N 7 0 R >> >>\nendobj\n";
            var look = "7 0 obj\n" + Look("Dana") + "\nendobj\n";
            var table = first.Length + field.Length + look.Length;
            File.WriteAllBytes(path, Bytes.GetBytes(first + field + look
                + "xref\n6 2\n" + first.Length.ToString("D10", CultureInfo.InvariantCulture) + " 00000 n \n" + (first.Length + field.Length).ToString("D10", CultureInfo.InvariantCulture) + " 00000 n \n"
                + "trailer\n<< /Size 8 /Root 1 0 R /Prev " + first.LastIndexOf("xref\n0", System.StringComparison.Ordinal) + " >>\nstartxref\n" + table + "\n%%EOF\n"));
            return first.Length;
        }

        /// <summary>The drawing commands of one page, with those of the pieces that are placed on it.</summary>
        public static string Drawing(PdfSharp.Pdf.PdfPage page)
        {
            var text = new StringBuilder(Bytes.GetString(page.Contents.CreateSingleContent().Stream.UnfilteredValue));
            var pieces = page.Elements.GetDictionary("/Resources")?.Elements.GetDictionary("/XObject");
            if (pieces != null)
                foreach (var name in pieces.Elements.Keys)
                    text.Append('\n').Append(name).Append(": ").Append(Bytes.GetString(pieces.Elements.GetDictionary(name).Stream.UnfilteredValue));
            return text.ToString();
        }
    }
}
