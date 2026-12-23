using System;
using System.IO;
using PdfSharp.Drawing;
using PdfSharp.Pdf;

namespace PdfMaker
{
    /// <summary>The PDF that is being made.</summary>
    internal sealed class JoinedPdf
    {
        // A4, in points (72 in an inch).
        private const double Short = 595;
        private const double Long = 842;
        private const double Margin = 20;

        private readonly PdfDocument document = new PdfDocument();

        /// <summary>A page for one photo. A wide photo gets a wide page.</summary>
        public void AddPhoto(byte[] jpg, int width, int height)
        {
            double pageWidth = width > height ? Long : Short, pageHeight = width > height ? Short : Long;
            var scale = Math.Min((pageWidth - 2 * Margin) / width, (pageHeight - 2 * Margin) / height);
            using (var picture = XImage.FromStream(new MemoryStream(jpg)))
            {
                var page = document.AddPage();
                page.Width = XUnit.FromPoint(pageWidth);
                page.Height = XUnit.FromPoint(pageHeight);
                using (var paint = XGraphics.FromPdfPage(page))
                    paint.DrawImage(picture, (pageWidth - width * scale) / 2, (pageHeight - height * scale) / 2, width * scale, height * scale);
            }
        }

        public void AddPdf(string path) => PdfFile.AddTo(document, path);

        public void Save(string path) => document.Save(path);
    }
}
