using System;
using System.IO;
using System.Reflection;
using PdfMaker;

namespace AllToOnePdf
{
    /// <summary>
    /// An application domain of its own for the PDF work, with its own folder and settings.
    /// PDFsharp's files cannot meet those of other add-ins, and all of it goes away on closing.
    /// </summary>
    internal sealed class ClosedArea : IDisposable
    {
        private readonly AppDomain domain;

        static ClosedArea()
        {
            // Outlook loads the add-in by its path. .NET then looks for PdfMaker in Outlook's
            // folder too, does not find it, and refuses to talk to the closed area.
            var maker = typeof(Maker).Assembly;
            AppDomain.CurrentDomain.AssemblyResolve += (sender, asked) => asked.Name == maker.FullName ? maker : null;
        }

        public ClosedArea()
        {
            var folder = Path.GetDirectoryName(new Uri(typeof(Maker).Assembly.CodeBase).LocalPath);
            domain = AppDomain.CreateDomain("AllToOnePdf", null, new AppDomainSetup
            {
                ApplicationBase = folder,
                ConfigurationFile = Path.Combine(folder, "PdfMaker.dll.config"),
            });
            Maker = (Maker)domain.CreateInstanceAndUnwrap(typeof(Maker).Assembly.FullName, typeof(Maker).FullName);
        }

        public Maker Maker { get; }

        public void Dispose()
        {
            try
            {
                AppDomain.Unload(domain);
            }
            catch (CannotUnloadAppDomainException)
            {
                // It stays until Outlook closes. The PDF is already made, so there is nothing to tell the user.
            }
        }
    }
}
