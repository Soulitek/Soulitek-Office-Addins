using System;
using System.IO;
using System.Linq;
using System.Text;
using PdfMaker;
using Xunit;

namespace AllToOnePdf.Tests
{
    public class FileKindTests : IDisposable
    {
        private readonly string path = Path.GetTempFileName();

        public void Dispose() => File.Delete(path);

        [Fact]
        public void A_jpg_is_a_photo()
        {
            Assert.Equal(Kind.Photo, KindOf(new byte[] { 0xFF, 0xD8, 0xFF, 0xE0 }));
        }

        [Fact]
        public void A_png_is_a_photo()
        {
            Assert.Equal(Kind.Photo, KindOf(new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A }));
        }

        [Theory]
        [InlineData("heic")]
        [InlineData("heix")]
        [InlineData("hevc")]
        [InlineData("mif1")]
        [InlineData("msf1")]
        public void An_iphone_photo_is_known_by_its_brand(string brand)
        {
            Assert.Equal(Kind.Heic, KindOf(Box(brand, "mif1", "heic")));
        }

        [Fact]
        public void A_video_is_not_an_iphone_photo()
        {
            Assert.Equal(Kind.Other, KindOf(Box("qt  ", "qt  ")));
            Assert.Equal(Kind.Other, KindOf(Box("isom", "mp41")));
        }

        [Fact]
        public void An_avif_picture_is_not_an_iphone_photo()
        {
            Assert.Equal(Kind.Other, KindOf(Box("avif", "mif1", "miaf")));
            Assert.Equal(Kind.Other, KindOf(Box("mif1", "avif", "miaf")));
        }

        [Fact]
        public void A_pdf_is_known_by_its_first_line()
        {
            Assert.Equal(Kind.Pdf, KindOf(Encoding.ASCII.GetBytes("%PDF-1.7\n")));
        }

        [Fact]
        public void A_pdf_may_have_a_few_bytes_before_its_first_line()
        {
            Assert.Equal(Kind.Pdf, KindOf(new byte[1000].Concat(Encoding.ASCII.GetBytes("%PDF-1.7\n")).ToArray()));
        }

        [Theory]
        [InlineData("")]
        [InlineData("hello")]
        [InlineData("PK\u0003\u0004 a word file")]
        [InlineData("GIF89a")]
        public void Anything_else_is_other(string text)
        {
            Assert.Equal(Kind.Other, KindOf(Encoding.ASCII.GetBytes(text)));
        }

        private Kind KindOf(byte[] content)
        {
            File.WriteAllBytes(path, content);
            return FileKind.Of(path);
        }

        private static byte[] Box(string major, params string[] others)
        {
            var body = Encoding.ASCII.GetBytes("ftyp" + major + "\0\0\0\0" + string.Concat(others));
            return new byte[] { 0, 0, 0, (byte)(body.Length + 4) }.Concat(body).Concat(new byte[40]).ToArray();
        }
    }
}
