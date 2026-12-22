using System;
using System.Collections.Generic;
using PdfMaker;

namespace AllToOnePdf
{
    /// <summary>One attachment, already saved in the work folder.</summary>
    internal sealed class MailFile
    {
        /// <summary>The name in the email. Shown to the user, and never used as a file name.</summary>
        public string Name;
        public string Path;
        /// <summary>Shown inside the text of the email, like the logo in a signature.</summary>
        public bool InText;
        public Problem Problem;
    }

    internal sealed class MailFiles
    {
        public string Sender;
        public DateTime Date;
        public readonly List<MailFile> Files = new List<MailFile>();
    }
}
