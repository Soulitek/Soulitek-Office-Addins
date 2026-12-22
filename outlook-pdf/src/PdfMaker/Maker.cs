using System;
using System.IO;
using System.Runtime.ExceptionServices;
using System.Threading;
using System.Windows.Threading;

namespace PdfMaker
{
    /// <summary>
    /// The only door to the closed area. The caller is outside it and does not have PDFsharp,
    /// so nothing of PDFsharp may leave: not a type and not an exception.
    /// </summary>
    public sealed class Maker : MarshalByRefObject
    {
        private JoinedPdf joined;

        // The door stays open for as long as the area does.
        public override object InitializeLifetimeService() => null;

        /// <summary>A photo or a PDF, by its first bytes. Also a file that cannot be read: <see cref="Look"/> then says so.</summary>
        public bool CanGoIn(string path)
        {
            try
            {
                return FileKind.Of(path) != Kind.Other;
            }
            catch (Exception)
            {
                return true;
            }
        }

        /// <summary>Opens the file and checks that it can go into the PDF.</summary>
        public FileReport Look(string path)
        {
            try
            {
                return OnOwnThread(() =>
                {
                    var kind = FileKind.Of(path);
                    switch (kind)
                    {
                        case Kind.Photo:
                        case Kind.Heic: return Photo.Look(path, kind);
                        case Kind.Pdf: return PdfFile.Look(path);
                        default: throw new ProblemException(Problem.NotSupported);
                    }
                });
            }
            catch (Exception e)
            {
                return new FileReport { Problem = ProblemOf(e) };
            }
        }

        /// <summary>Starts a new PDF.</summary>
        public void Begin() => joined = new JoinedPdf();

        /// <summary>Adds the pages of one file. A photo is turned by <paramref name="quarterTurns"/> times 90 degrees more.</summary>
        public Problem Add(string path, int quarterTurns)
        {
            try
            {
                return OnOwnThread(() =>
                {
                    var kind = FileKind.Of(path);
                    switch (kind)
                    {
                        case Kind.Photo:
                        case Kind.Heic:
                            var jpg = Photo.ToJpg(path, kind, quarterTurns, out var width, out var height);
                            joined.AddPhoto(jpg, width, height);
                            return Problem.None;
                        case Kind.Pdf:
                            joined.AddPdf(path);
                            return Problem.None;
                        default:
                            return Problem.NotSupported;
                    }
                });
            }
            catch (Exception e)
            {
                return ProblemOf(e);
            }
        }

        public void Save(string path)
        {
            try
            {
                joined.Save(path);
            }
            catch (Exception e)
            {
                throw new IOException(e.Message);
            }
        }

        /// <summary>
        /// Windows' photo code ties itself to the thread it runs on. A thread that ends here
        /// leaves nothing of the closed area behind in Outlook.
        /// </summary>
        private static T OnOwnThread<T>(Func<T> work)
        {
            var result = default(T);
            ExceptionDispatchInfo error = null;
            var thread = new Thread(() =>
            {
                try
                {
                    result = work();
                }
                catch (Exception e)
                {
                    error = ExceptionDispatchInfo.Capture(e);
                }
                finally
                {
                    try
                    {
                        Dispatcher.CurrentDispatcher.InvokeShutdown();
                    }
                    catch (Exception)
                    {
                        // Windows has no room for one more hidden window. An error that leaves a thread would close Outlook.
                    }
                }
            });
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            thread.Join();
            error?.Throw();
            return result;
        }

        private static Problem ProblemOf(Exception e)
        {
            return e is ProblemException known ? known.Problem : e is OutOfMemoryException ? Problem.TooLarge : Problem.Damaged;
        }
    }
}
