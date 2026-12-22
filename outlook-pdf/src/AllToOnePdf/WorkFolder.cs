using System;
using System.IO;

namespace AllToOnePdf
{
    /// <summary>The copies of the attachments, for as long as the window is open.</summary>
    internal sealed class WorkFolder : IDisposable
    {
        public static readonly string DefaultRoot = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "AllToOnePdf");

        public WorkFolder(string root)
        {
            Path = System.IO.Path.Combine(root, Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(Path);
        }

        public string Path { get; }

        public void Dispose() => Delete(Path);

        /// <summary>What stayed behind because Outlook closed in the middle.</summary>
        public static void DeleteLeftovers(string root) => Delete(root);

        private static void Delete(string folder)
        {
            try
            {
                foreach (var file in Directory.GetFiles(folder, "*", SearchOption.AllDirectories))
                    File.SetAttributes(file, FileAttributes.Normal); // A read-only file cannot be deleted.
                Directory.Delete(folder, true);
            }
            catch (Exception e) when (e is IOException || e is UnauthorizedAccessException)
            {
                // Not there, or a file is still open. The next start of Outlook tries again.
            }
        }
    }
}
