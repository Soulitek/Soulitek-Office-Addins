using System;
using System.IO;
using System.Linq;
using System.Text;

namespace PdfMaker
{
    internal enum Kind { Other, Photo, Heic, Pdf }

    /// <summary>What a file really is. The name is not used: phones sometimes give a JPG the name .heic.</summary>
    internal static class FileKind
    {
        private static readonly string[] HeicBrands = { "heic", "heix", "heim", "heis", "hevc", "hevx", "mif1", "msf1" };

        public static Kind Of(string path)
        {
            var start = new byte[1024];
            int length;
            using (var file = File.OpenRead(path))
                length = file.Read(start, 0, start.Length);
            // One character for each byte, so the text can be compared with the bytes of the file.
            var text = Encoding.GetEncoding(28591).GetString(start, 0, length);

            if (text.StartsWith("\u00FF\u00D8\u00FF", StringComparison.Ordinal) || text.StartsWith("\u0089PNG\r\n\u001A\n", StringComparison.Ordinal))
                return Kind.Photo;
            if (text.Contains("%PDF-"))
                return Kind.Pdf;
            return IsHeic(text) ? Kind.Heic : Kind.Other;
        }

        private static bool IsHeic(string text)
        {
            if (text.Length < 12 || text.Substring(4, 4) != "ftyp")
                return false;
            var end = Math.Max(12, Math.Min(text[2] * 256 + text[3], text.Length));
            var box = text.Substring(8, end - 8);
            return HeicBrands.Contains(box.Substring(0, 4)) && !box.Contains("avif");
        }
    }
}
