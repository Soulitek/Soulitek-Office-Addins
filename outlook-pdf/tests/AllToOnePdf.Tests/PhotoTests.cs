using System;
using System.Drawing;
using System.Drawing.Imaging;
using PixelFormat = System.Drawing.Imaging.PixelFormat;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using PdfMaker;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;
using Xunit;

namespace AllToOnePdf.Tests
{
    public class PhotoTests : IDisposable
    {
        private readonly string path = Path.GetTempFileName();
        private readonly string result = Path.GetTempFileName();

        public void Dispose()
        {
            File.Delete(path);
            File.Delete(result);
        }

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(4)]
        [InlineData(5)]
        [InlineData(6)]
        [InlineData(7)]
        [InlineData(8)]
        public void A_phone_photo_is_turned_the_right_way(int direction)
        {
            Samples.SavePhoneJpg(path, direction);
            var jpg = Photo.ToJpg(path, Kind.Photo, 0, out var width, out var height);

            Assert.Equal(Samples.Straight, Samples.CornersOf(jpg));
            Assert.Equal((1200, 900), (width, height));
            Assert.Equal(Samples.Straight, Samples.CornersOf(Photo.Look(path, Kind.Photo).Thumbnail));
        }

        // Windows turns an iPhone photo by itself. Turning it again would leave it on its side.
        [Theory]
        [InlineData("straight", "Red Green Blue Yellow", 1200, 900)]
        [InlineData("turned", "Blue Red Yellow Green", 900, 1200)]
        [InlineData("turned-as-iphone", "Blue Red Yellow Green", 900, 1200)]
        public void An_iphone_photo_is_turned_once(string name, string corners, int width, int height)
        {
            var jpg = Photo.ToJpg(Samples.Heic(name), Kind.Heic, 0, out var actualWidth, out var actualHeight);

            Assert.Equal(corners, Samples.CornersOf(jpg));
            Assert.Equal((width, height), (actualWidth, actualHeight));
            Assert.Equal(corners, Samples.CornersOf(Photo.Look(Samples.Heic(name), Kind.Heic).Thumbnail));
        }

        [Theory]
        [InlineData(1, "Blue Red Yellow Green")]
        [InlineData(2, "Yellow Blue Green Red")]
        [InlineData(3, "Green Yellow Red Blue")]
        [InlineData(4, "Red Green Blue Yellow")]
        public void The_user_can_turn_it_more(int quarterTurns, string corners)
        {
            Samples.SavePhoneJpg(path, 6);
            Assert.Equal(corners, Samples.CornersOf(Photo.ToJpg(path, Kind.Photo, quarterTurns, out _, out _)));
        }

        [Theory]
        [InlineData(4000, 3000, 2200, 1650)]
        [InlineData(3000, 4000, 1650, 2200)]
        [InlineData(300, 200, 300, 200)]
        public void A_large_photo_is_reduced_and_a_small_one_is_not(int width, int height, int newWidth, int newHeight)
        {
            using (var picture = Samples.Corners(width, height))
                Samples.SaveJpg(picture, path);
            Photo.ToJpg(path, Kind.Photo, 0, out var actualWidth, out var actualHeight);

            Assert.Equal((newWidth, newHeight), (actualWidth, actualHeight));
            Assert.Equal(Math.Min(width, height), Photo.Look(path, Kind.Photo).ShortSide);
        }

        [Fact]
        public void Transparent_parts_become_white()
        {
            using (var picture = Samples.Corners(400, 400, PixelFormat.Format32bppArgb))
                picture.Save(path, ImageFormat.Png);
            var jpg = Photo.ToJpg(path, Kind.Photo, 0, out _, out _);

            using (var made = new Bitmap(new MemoryStream(jpg)))
                Assert.Equal("White", Samples.NameOf(made.GetPixel(200, 200)));
            Assert.Equal(Samples.Straight, Samples.CornersOf(jpg));
        }

        [Fact]
        public void What_the_phone_wrote_in_the_photo_is_not_kept()
        {
            Samples.SavePhoneJpg(path, 1, "a made-up place");
            Assert.Contains("a made-up place", Encoding.ASCII.GetString(File.ReadAllBytes(path)));

            var jpg = Encoding.ASCII.GetString(Photo.ToJpg(path, Kind.Photo, 0, out _, out _));
            Assert.DoesNotContain("a made-up place", jpg);
            Assert.DoesNotContain("Exif", jpg);
        }

        [Fact]
        public void Print_and_gray_colors_are_opened()
        {
            foreach (var format in new[] { PixelFormats.Cmyk32, PixelFormats.Gray8 })
            {
                Samples.SavePhoneJpg(path, 1);
                var source = BitmapFrame.Create(new MemoryStream(File.ReadAllBytes(path)));
                var encoder = new JpegBitmapEncoder();
                encoder.Frames.Add(BitmapFrame.Create(new FormatConvertedBitmap(source, format, null, 0)));
                using (var file = File.Create(path))
                    encoder.Save(file);

                var jpg = Photo.ToJpg(path, Kind.Photo, 0, out var width, out _);
                Assert.Equal(1200, width);
                // Print colors are weaker, but the red corner must be red and the paper white.
                using (var made = new Bitmap(new MemoryStream(jpg)))
                {
                    Assert.Equal("White", Samples.NameOf(made.GetPixel(600, 450)));
                    if (format == PixelFormats.Cmyk32)
                        Assert.Equal("Red", Samples.NameOf(made.GetPixel(100, 100)));
                }
            }
        }

        [Fact]
        public void A_broken_color_profile_does_not_matter()
        {
            Samples.SavePhoneJpg(path, 1);
            var profile = Encoding.ASCII.GetBytes("ICC_PROFILE\0\u0001\u0001" + new string('x', 200));
            var file = File.ReadAllBytes(path);
            File.WriteAllBytes(path, file.Take(2).Concat(new byte[] { 0xFF, 0xE2, 0, (byte)(profile.Length + 2) })
                .Concat(profile).Concat(file.Skip(2)).ToArray());
            Assert.Equal(Samples.Straight, Samples.CornersOf(Photo.ToJpg(path, Kind.Photo, 0, out _, out _)));
        }

        [Fact]
        public void A_photo_that_was_cut_in_the_middle_is_damaged()
        {
            // Windows opens all of these, and the missing part is gray or blank.
            Samples.SavePhoneJpg(path, 1);
            Assert.Equal(Problem.Damaged, LookAtTheFirstPart());
            using (var picture = Samples.Corners(1200, 900))
                picture.Save(path, ImageFormat.Png);
            Assert.Equal(Problem.Damaged, LookAtTheFirstPart());
            File.Copy(Samples.Heic("straight"), path, true);
            Assert.Equal(Problem.Damaged, LookAtTheFirstPart());
        }

        // Some phones add their own data after the photo.
        [Fact]
        public void More_data_after_the_photo_does_not_matter()
        {
            Samples.SavePhoneJpg(path, 1);
            File.AppendAllText(path, "something of the phone");
            Assert.Equal(Problem.None, new Maker().Look(path).Problem);

            File.Copy(Samples.Heic("straight"), path, true);
            File.AppendAllText(path, "something of the phone");
            Assert.Equal(Problem.None, new Maker().Look(path).Problem);
        }

        // The small picture that phones keep inside a photo has an end of its own.
        [Fact]
        public void The_end_of_the_small_picture_inside_is_not_the_end_of_the_photo()
        {
            Samples.SavePhoneJpg(path, 1);
            var file = File.ReadAllBytes(path);
            File.WriteAllBytes(path, file.Take(2).Concat(new byte[] { 0xFF, 0xE5, 0, 6, 0xFF, 0xD8, 0xFF, 0xD9 }).Concat(file.Skip(2)).ToArray());
            Assert.Equal(Problem.None, new Maker().Look(path).Problem);
            Assert.Equal(Problem.Damaged, LookAtTheFirstPart());
        }

        [Fact]
        public void An_iphone_photo_that_cannot_be_opened_says_so()
        {
            Assert.Equal(Problem.CannotOpenHeic, new Maker().Look(Samples.Heic("unknown-codec")).Problem);
        }

        [Fact]
        public void A_photo_gets_one_page_in_its_own_direction()
        {
            var maker = new Maker();
            maker.Begin();
            Samples.SavePhoneJpg(path, 6);
            Assert.Equal(Problem.None, maker.Add(path, 0));
            Assert.Equal(Problem.None, maker.Add(path, 1));
            maker.Save(result);

            using (var pdf = PdfReader.Open(result, PdfDocumentOpenMode.Import))
            {
                Assert.Equal(new[] { (842.0, 595.0), (595.0, 842.0) }, pdf.Pages.Cast<PdfPage>().Select(page => (page.Width.Point, page.Height.Point)));
                // 1200 x 900 inside 802 x 555, in the middle.
                Assert.Contains("740 0 0 555 51 20 cm", Encoding.ASCII.GetString(pdf.Pages[0].Contents.CreateSingleContent().Stream.UnfilteredValue));
            }
        }

        [Fact]
        public void A_photo_that_fails_adds_nothing()
        {
            var maker = new Maker();
            maker.Begin();
            Samples.SavePhoneJpg(path, 1);
            maker.Add(path, 0);
            File.WriteAllText(path, "text");
            Assert.Equal(Problem.NotSupported, maker.Add(path, 0));
            maker.Save(result);
            using (var pdf = PdfReader.Open(result, PdfDocumentOpenMode.Import))
                Assert.Equal(1, pdf.PageCount);
        }

        // What Windows' photo code leaves on a thread would outlive the closed area.
        [Fact]
        public void The_callers_thread_stays_clean()
        {
            Samples.SavePhoneJpg(path, 1);
            Dispatcher left = null;
            var thread = new System.Threading.Thread(() =>
            {
                new Maker().Look(path);
                left = Dispatcher.FromThread(System.Threading.Thread.CurrentThread);
            });
            thread.Start();
            thread.Join();
            Assert.Null(left);
        }

        private Problem LookAtTheFirstPart()
        {
            var file = File.ReadAllBytes(path);
            File.WriteAllBytes(path, file.Take(file.Length / 2).ToArray());
            return new Maker().Look(path).Problem;
        }
    }
}
