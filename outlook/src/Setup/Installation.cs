using System;
using System.IO;
using System.Reflection;
using Microsoft.Win32;

namespace ReplyOnWhatsApp.Setup
{
    /// <summary>Puts the add-in on the computer for the current user, and takes it off.</summary>
    internal class Installation
    {
        private const string Id = "{DD2CCC8A-9DD5-459D-A3D3-43CF578321ED}";
        private const string Name = "ReplyOnWhatsApp.Connect";
        private const string Library = "ReplyOnWhatsApp.dll";
        // The second place is where 32-bit Outlook looks on 64-bit Windows.
        private static readonly string[] ClassIds = { @"CLSID\" + Id, @"WOW6432Node\CLSID\" + Id };

        private readonly string folder;
        private readonly RegistryKey classes, addins;

        public Installation(string folder, RegistryKey classes, RegistryKey addins)
        {
            this.folder = folder;
            this.classes = classes;
            this.addins = addins;
        }

        public static Installation ForThisUser() => new Installation(
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ReplyOnWhatsApp"),
            Registry.CurrentUser.CreateSubKey(@"Software\Classes"),
            Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Office\Outlook\Addins"));

        public bool IsInstalled
        {
            get { using (var key = addins.OpenSubKey(Name)) return key != null; }
        }

        public void Install(byte[] dll)
        {
            Directory.CreateDirectory(folder);
            var path = Path.Combine(folder, Library);
            File.WriteAllBytes(path, dll);

            // Read from the file, so .NET gets the name and address in its own spelling.
            var assembly = AssemblyName.GetAssemblyName(path);
            foreach (var classId in ClassIds)
            {
                Write(classes, classId, ("", Name));
                Write(classes, classId + @"\ProgId", ("", Name));
                Write(classes, classId + @"\InprocServer32", ("", "mscoree.dll"), ("ThreadingModel", "Both"), ("Class", Name),
                    ("Assembly", assembly.FullName), ("RuntimeVersion", "v4.0.30319"), ("CodeBase", assembly.CodeBase));
            }
            Write(classes, Name + @"\CLSID", ("", Id));
            // Last: from here on Outlook tries to load the add-in.
            Write(addins, Name, ("FriendlyName", "ענה בוואטסאפ"),
                ("Description", "פותח צ'אט בוואטסאפ עם מי ששלח את המייל"), ("LoadBehavior", 3));
        }

        public void Remove()
        {
            // First: a file in use stops the removal while the button still counts as installed, so it can be done again.
            if (Directory.Exists(folder)) Directory.Delete(folder, true);
            addins.DeleteSubKeyTree(Name, false);
            classes.DeleteSubKeyTree(Name, false);
            foreach (var classId in ClassIds) classes.DeleteSubKeyTree(classId, false);
        }

        private static void Write(RegistryKey parent, string path, params (string Name, object Value)[] values)
        {
            using (var key = parent.CreateSubKey(path))
                foreach (var (name, value) in values) key.SetValue(name, value);
        }
    }
}
