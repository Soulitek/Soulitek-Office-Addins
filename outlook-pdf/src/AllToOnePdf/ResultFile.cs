using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;

namespace AllToOnePdf
{
    /// <summary>The name and the place of the finished PDF.</summary>
    internal static class ResultFile
    {
        private const int LongestSender = 60;

        public static string NameFor(string sender, DateTime date)
        {
            var from = From(Clean(sender));
            return "מסמכים " + (from == "" ? "" : from + " ") + date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) + ".pdf";
        }

        /// <summary>"From" with the name. In Hebrew it is a letter that joins the name, and before a foreign name it needs a line.</summary>
        public static string From(string name) => name == "" ? "" : (name[0] >= 'א' && name[0] <= 'ת' ? "מ" : "מ-") + name;

        private static string Clean(string sender)
        {
            var letters = sender.Where(letter => letter != '"' && char.GetUnicodeCategory(letter) != UnicodeCategory.Format)
                .Select(letter => Path.GetInvalidFileNameChars().Contains(letter) ? ' ' : letter);
            var name = string.Join(" ", string.Concat(letters).Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries));
            return name.Substring(0, Math.Min(name.Length, LongestSender)).Trim(' ', '.');
        }

        /// <summary>Moves the PDF to the folder. If the name is taken, a number is added. Returns the full path.</summary>
        public static string Keep(string made, string folder, string name)
        {
            for (var number = 1; ; number++)
            {
                var path = Path.Combine(folder, number == 1 ? name : Path.GetFileNameWithoutExtension(name) + " (" + number + ")" + Path.GetExtension(name));
                if (File.Exists(path) || Directory.Exists(path))
                    continue;
                File.Move(made, path); // Fails, and does not replace, if the file appeared just now.
                return path;
            }
        }

        public static string Downloads()
        {
            SHGetKnownFolderPath(new Guid("374DE290-123F-4565-9164-39C4925E467B"), 0, IntPtr.Zero, out var folder);
            return folder;
        }

        /// <summary>
        /// Opens the folder with the file selected. A Windows function does it, because security
        /// software can forbid Outlook to start other programs.
        /// </summary>
        public static void Show(string path)
        {
            SHParseDisplayName(path, IntPtr.Zero, out var item, 0, out _);
            try
            {
                SHOpenFolderAndSelectItems(item, 0, IntPtr.Zero, 0);
            }
            finally
            {
                Marshal.FreeCoTaskMem(item);
            }
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
        private static extern void SHGetKnownFolderPath([MarshalAs(UnmanagedType.LPStruct)] Guid folder, uint flags, IntPtr token, out string path);

        [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
        private static extern void SHParseDisplayName(string name, IntPtr context, out IntPtr item, uint attributesIn, out uint attributesOut);

        [DllImport("shell32.dll", PreserveSig = false)]
        private static extern void SHOpenFolderAndSelectItems(IntPtr folder, uint count, IntPtr items, uint flags);
    }
}
