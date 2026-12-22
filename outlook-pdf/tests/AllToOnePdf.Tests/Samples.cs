using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Text;

namespace AllToOnePdf.Tests
{
    /// <summary>
    /// Made-up files. The photo is white with a different color in every corner,
    /// so a photo that was turned or mirrored the wrong way is easy to notice.
    /// </summary>
    internal static class Samples
    {
        public const string Straight = "Red Green Blue Yellow";

        public static string Heic(string name) =>
            Path.Combine(Path.GetDirectoryName(new Uri(typeof(Samples).Assembly.CodeBase).LocalPath), "samples", name + ".heic");

        public static Bitmap Corners(int width, int height, PixelFormat format = PixelFormat.Format24bppRgb)
        {
            var picture = new Bitmap(width, height, format);
            var side = Math.Min(width, height) / 4;
            using (var paint = Graphics.FromImage(picture))
            {
                if (!Image.IsAlphaPixelFormat(format))
                    paint.Clear(Color.White);
                paint.FillRectangle(Brushes.Red, 0, 0, side, side);
                paint.FillRectangle(Brushes.Green, width - side, 0, side, side);
                paint.FillRectangle(Brushes.Blue, 0, height - side, side, side);
                paint.FillRectangle(Brushes.Yellow, width - side, height - side, side, side);
            }
            return picture;
        }

        public static void SaveJpg(Bitmap picture, string path) => picture.Save(path, ImageFormat.Jpeg);

        /// <summary>A photo as a phone saves it: the pixels lie on their side, and a number tells how to turn them.</summary>
        public static void SavePhoneJpg(string path, int direction, string place = "x")
        {
            // How to undo what each number asks for.
            var undo = new[]
            {
                RotateFlipType.RotateNoneFlipNone, RotateFlipType.RotateNoneFlipX, RotateFlipType.Rotate180FlipNone,
                RotateFlipType.Rotate180FlipX, RotateFlipType.Rotate90FlipX, RotateFlipType.Rotate270FlipNone,
                RotateFlipType.Rotate270FlipX, RotateFlipType.Rotate90FlipNone,
            };
            using (var picture = Corners(1200, 900))
            {
                picture.RotateFlip(undo[direction - 1]);
                picture.SetPropertyItem(Item(0x0112, 3, BitConverter.GetBytes((ushort)direction)));
                picture.SetPropertyItem(Item(0x010E, 2, Encoding.ASCII.GetBytes(place + "\0")));
                SaveJpg(picture, path);
            }
        }

        private static PropertyItem Item(int id, short type, byte[] value)
        {
            var item = (PropertyItem)FormatterServices.GetUninitializedObject(typeof(PropertyItem));
            item.Id = id;
            item.Type = type;
            item.Len = value.Length;
            item.Value = value;
            return item;
        }

        /// <summary>The colors of the corners: top left, top right, bottom left, bottom right.</summary>
        public static string CornersOf(byte[] file)
        {
            using (var picture = new Bitmap(new MemoryStream(file)))
            {
                int side = Math.Min(picture.Width, picture.Height) / 8, right = picture.Width - side, bottom = picture.Height - side;
                return string.Join(" ", NameOf(picture.GetPixel(side, side)), NameOf(picture.GetPixel(right, side)),
                    NameOf(picture.GetPixel(side, bottom)), NameOf(picture.GetPixel(right, bottom)));
            }
        }

        public static string NameOf(Color color) =>
            new[] { Color.Red, Color.Green, Color.Blue, Color.Yellow, Color.White, Color.Black, Color.Gray }
                .OrderBy(known => Math.Abs(known.R - color.R) + Math.Abs(known.G - color.G) + Math.Abs(known.B - color.B))
                .First().Name;
    }
}
