using System;
using System.IO;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace PdfMaker
{
    /// <summary>
    /// Opens a photo with Windows' own decoder and writes it again as a smaller JPG.
    /// It is always written again, so what the phone saved inside it, such as the place, is not kept.
    /// </summary>
    internal static class Photo
    {
        // About 190 dots per inch on A4.
        private const int LongSide = 2200;
        private const int ThumbnailLongSide = 200;
        private const int Quality = 80;

        public static FileReport Look(string path, Kind kind)
        {
            var small = Open(path, kind, ThumbnailLongSide, 0, out var shortSide);
            return new FileReport { Pages = 1, ShortSide = shortSide, Thumbnail = Write(small) };
        }

        public static byte[] ToJpg(string path, Kind kind, int quarterTurns, out int width, out int height)
        {
            var photo = Open(path, kind, LongSide, quarterTurns, out _);
            width = photo.PixelWidth;
            height = photo.PixelHeight;
            return Write(photo);
        }

        private static BitmapSource Open(string path, Kind kind, int longSide, int quarterTurns, out int shortSide)
        {
            if (!WholePhoto.Is(path, kind))
                throw new ProblemException(Problem.Damaged);
            try
            {
                int width, height, direction;
                using (var file = File.OpenRead(path))
                {
                    var frame = BitmapDecoder.Create(file, BitmapCreateOptions.PreservePixelFormat | BitmapCreateOptions.IgnoreColorProfile, BitmapCacheOption.None).Frames[0];
                    width = frame.PixelWidth;
                    height = frame.PixelHeight;
                    // Windows already turned an iPhone photo.
                    direction = kind == Kind.Heic ? 1 : DirectionOf(frame);
                }
                shortSide = Math.Min(width, height);

                BitmapSource photo;
                try
                {
                    photo = Decode(path, width, height, longSide, BitmapCreateOptions.None);
                }
                catch (Exception e) when (!(e is OutOfMemoryException))
                {
                    // A broken color profile stops Windows. The photo itself can still be good.
                    photo = Decode(path, width, height, longSide, BitmapCreateOptions.IgnoreColorProfile);
                }
                return OnWhite(Turned(photo, direction, quarterTurns));
            }
            catch (Exception e) when (kind == Kind.Heic && !(e is OutOfMemoryException))
            {
                throw new ProblemException(Problem.CannotOpenHeic);
            }
        }

        private static BitmapSource Decode(string path, int width, int height, int longSide, BitmapCreateOptions options)
        {
            using (var file = File.OpenRead(path))
            {
                var photo = new BitmapImage();
                photo.BeginInit();
                photo.CacheOption = BitmapCacheOption.OnLoad;
                photo.CreateOptions = options;
                // Given before decoding, so a JPG or PNG is never in memory at its full size.
                if (Math.Max(width, height) > longSide)
                {
                    if (width >= height)
                        photo.DecodePixelWidth = longSide;
                    else
                        photo.DecodePixelHeight = longSide;
                }
                photo.StreamSource = file;
                photo.EndInit();
                return photo;
            }
        }

        /// <summary>How the phone was held: a number from 1 to 8.</summary>
        private static int DirectionOf(BitmapFrame frame)
        {
            try
            {
                return (frame.Metadata as BitmapMetadata)?.GetQuery("System.Photo.Orientation") is ushort direction ? direction : 1;
            }
            catch (Exception e) when (!(e is OutOfMemoryException))
            {
                return 1; // Broken details do not make the photo itself bad.
            }
        }

        private static BitmapSource Turned(BitmapSource photo, int direction, int quarterTurns)
        {
            var turns = direction == 3 || direction == 4 ? 2 : direction == 5 || direction == 6 ? 1 : direction == 7 || direction == 8 ? 3 : 0;
            var mirrored = direction == 2 || direction == 4 || direction == 5 || direction == 7;

            if (turns != 0)
                photo = new TransformedBitmap(photo, new RotateTransform(90 * turns));
            if (mirrored)
                photo = new TransformedBitmap(photo, new ScaleTransform(-1, 1));
            if (quarterTurns % 4 != 0)
                photo = new TransformedBitmap(photo, new RotateTransform(90 * (quarterTurns % 4)));
            return photo;
        }

        /// <summary>A JPG has no transparent parts. Without this they would turn black.</summary>
        private static BitmapSource OnWhite(BitmapSource photo)
        {
            int width = photo.PixelWidth, height = photo.PixelHeight, stride = width * 4;
            var pixels = new byte[stride * height];
            new FormatConvertedBitmap(photo, PixelFormats.Bgra32, null, 0).CopyPixels(pixels, stride, 0);
            for (var i = 0; i < pixels.Length; i += 4)
            {
                int alpha = pixels[i + 3], white = 255 * (255 - alpha);
                if (alpha == 255)
                    continue;
                pixels[i] = (byte)((pixels[i] * alpha + white) / 255);
                pixels[i + 1] = (byte)((pixels[i + 1] * alpha + white) / 255);
                pixels[i + 2] = (byte)((pixels[i + 2] * alpha + white) / 255);
            }
            return BitmapSource.Create(width, height, 96, 96, PixelFormats.Bgr32, null, pixels, stride);
        }

        private static byte[] Write(BitmapSource photo)
        {
            var encoder = new JpegBitmapEncoder { QualityLevel = Quality };
            encoder.Frames.Add(BitmapFrame.Create(photo));
            using (var jpg = new MemoryStream())
            {
                encoder.Save(jpg);
                return jpg.ToArray();
            }
        }
    }
}
