using System;
using System.IO;

namespace PdfMaker
{
    /// <summary>
    /// Windows opens a photo that was cut in the middle and leaves the missing part gray or blank,
    /// without an error. So the structure of the file is checked here: does it reach its own end?
    /// </summary>
    internal static class WholePhoto
    {
        public static bool Is(string path, Kind kind)
        {
            var file = File.ReadAllBytes(path);
            try
            {
                return kind == Kind.Heic ? HeicIsWhole(file) : file[0] == 0xFF ? JpgIsWhole(file) : PngIsWhole(file);
            }
            catch (IndexOutOfRangeException)
            {
                return false; // The file ended before its structure did.
            }
        }

        /// <summary>Parts with a length each, then the photo itself, which ends with FF D9.</summary>
        private static bool JpgIsWhole(byte[] file)
        {
            var at = 2;
            while (file[at + 1] != 0xDA)
            {
                if (file[at] != 0xFF)
                    return false;
                at += file[at + 1] == 0xFF ? 1 : 2 + file[at + 2] * 256 + file[at + 3];
            }
            while (file[at] != 0xFF || file[at + 1] != 0xD9)
                at++;
            return true;
        }

        /// <summary>After 8 bytes, parts of: length, name, content, checksum. The last one is IEND.</summary>
        private static bool PngIsWhole(byte[] file)
        {
            long at = 8;
            while (Name(file, at) != "IEND")
                at += 12 + Number(file, at);
            return true;
        }

        /// <summary>Boxes of: length, name, content. The photo is in "mdat", and "meta" tells how to read it.</summary>
        private static bool HeicIsWhole(byte[] file)
        {
            bool meta = false, photo = false;
            for (long at = 0; at + 8 <= file.Length && !(meta && photo);)
            {
                long length = Number(file, at), end = length == 0 ? file.Length : at + length;
                if (length == 1)
                    end = at + (Number(file, at + 8) << 32) + Number(file, at + 12);
                if (end < at + 8 || end > file.Length)
                    return false;
                meta |= Name(file, at) == "meta";
                photo |= Name(file, at) == "mdat";
                at = end;
            }
            return meta && photo;
        }

        private static long Number(byte[] file, long at) =>
            ((long)file[at] << 24) + (file[at + 1] << 16) + (file[at + 2] << 8) + file[at + 3];

        private static string Name(byte[] file, long at) => string.Concat((char)file[at + 4], (char)file[at + 5], (char)file[at + 6], (char)file[at + 7]);
    }
}
