using System;
using System.IO;

namespace CheckBeforeSending.Setup
{
    /// <summary>Puts the add-in in the folder that Word loads at start for the current user, and takes it out.</summary>
    internal class Installation
    {
        private readonly string folder, file;

        public Installation(string folder)
        {
            this.folder = folder;
            file = Path.Combine(folder, "CheckBeforeSending.dotm");
        }

        public static Installation ForThisUser() => new Installation(
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), @"Microsoft\Word\STARTUP"));

        public bool IsInstalled => File.Exists(file);

        public void Install(byte[] addIn)
        {
            Directory.CreateDirectory(folder);
            File.WriteAllBytes(file, addIn);
        }

        public void Remove()
        {
            if (IsInstalled) File.Delete(file);
        }
    }
}
