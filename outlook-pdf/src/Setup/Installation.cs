using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using Microsoft.Win32;

namespace AllToOnePdf.Setup
{
    /// <summary>Puts the add-in on the computer for the current user, and takes it off.</summary>
    internal class Installation
    {
        private const string Id = "{79835C53-1759-453D-AA4A-415C9117CEF9}";
        private const string Name = "AllToOnePdf.Connect";
        private const string Library = "AllToOnePdf.dll";
        // The second place is where 32-bit Outlook looks on 64-bit Windows.
        private static readonly string[] ClassIds = { @"CLSID\" + Id, @"WOW6432Node\CLSID\" + Id };

        private readonly string folder, copies;
        private readonly RegistryKey classes, addins;

        /// <param name="copies">Where the add-in keeps copies of attachments while its window is open.</param>
        public Installation(string folder, string copies, RegistryKey classes, RegistryKey addins)
        {
            this.folder = folder;
            this.copies = copies;
            this.classes = classes;
            this.addins = addins;
        }

        public static Installation ForThisUser() => new Installation(
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "AllToOnePdf"),
            Path.Combine(Path.GetTempPath(), "AllToOnePdf"),
            Registry.CurrentUser.CreateSubKey(@"Software\Classes"),
            Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Office\Outlook\Addins"));

        public bool IsInstalled
        {
            get { using (var key = addins.OpenSubKey(Name)) return key != null; }
        }

        public void Install(Dictionary<string, byte[]> files)
        {
            Directory.CreateDirectory(folder);
            foreach (var file in files) File.WriteAllBytes(Path.Combine(folder, file.Key), file.Value);
            // What only an older version had.
            foreach (var path in Directory.GetFiles(folder).Where(path => !files.ContainsKey(Path.GetFileName(path)))) File.Delete(path);

            // Read from the file, so .NET gets the name and address in its own spelling.
            var assembly = AssemblyName.GetAssemblyName(Path.Combine(folder, Library));
            foreach (var classId in ClassIds)
            {
                Write(classes, classId, ("", Name));
                Write(classes, classId + @"\ProgId", ("", Name));
                Write(classes, classId + @"\InprocServer32", ("", "mscoree.dll"), ("ThreadingModel", "Both"), ("Class", Name),
                    ("Assembly", assembly.FullName), ("RuntimeVersion", "v4.0.30319"), ("CodeBase", assembly.CodeBase));
            }
            Write(classes, Name + @"\CLSID", ("", Id));
            // Last: from here on Outlook tries to load the add-in.
            Write(addins, Name, ("FriendlyName", "הכול ל-PDF אחד"),
                ("Description", "מחבר את התמונות וקובצי ה-PDF של המייל לקובץ PDF אחד"), ("LoadBehavior", 3));
        }

        public void Remove()
        {
            // First: a file in use stops the removal while the button still counts as installed, so it can be done again.
            DeleteFolder(copies);
            DeleteFolder(folder);
            addins.DeleteSubKeyTree(Name, false);
            classes.DeleteSubKeyTree(Name, false);
            foreach (var classId in ClassIds) classes.DeleteSubKeyTree(classId, false);
        }

        private static void DeleteFolder(string folder)
        {
            if (!Directory.Exists(folder)) return;
            foreach (var file in Directory.GetFiles(folder, "*", SearchOption.AllDirectories))
                File.SetAttributes(file, FileAttributes.Normal); // A read-only file cannot be deleted.
            Directory.Delete(folder, true);
        }

        private static void Write(RegistryKey parent, string path, params (string Name, object Value)[] values)
        {
            using (var key = parent.CreateSubKey(path))
                foreach (var (name, value) in values) key.SetValue(name, value);
        }
    }
}
