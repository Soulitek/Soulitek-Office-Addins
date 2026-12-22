using System;

namespace PdfMaker
{
    /// <summary>Why a file cannot go into the PDF.</summary>
    public enum Problem { None, NotSupported, Damaged, CannotOpenHeic, Password, Form, Portfolio, TooLarge }

    /// <summary>What was found in one file. Only simple types, because it leaves the closed area.</summary>
    [Serializable]
    public sealed class FileReport
    {
        public Problem Problem { get; set; }
        public bool IsPdf { get; set; }
        public int Pages { get; set; }
        /// <summary>The short side of a photo, in pixels.</summary>
        public int ShortSide { get; set; }
        /// <summary>A small JPG of the photo.</summary>
        public byte[] Thumbnail { get; set; }
        public bool Signed { get; set; }
        public bool HasComments { get; set; }
    }

    internal sealed class ProblemException : Exception
    {
        public ProblemException(Problem problem) => Problem = problem;

        public Problem Problem { get; }
    }
}
