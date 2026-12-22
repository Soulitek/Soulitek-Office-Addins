using System;
using System.Collections.Generic;
using System.IO;

namespace ReplyOnWhatsApp
{
    /// <summary>What happens on a click: find the number, ask only when it is not clear, open the chat.</summary>
    internal class ReplyAction
    {
        private readonly NumberStore store;
        private readonly Func<IList<FoundNumber>, string, string> ask;
        private readonly Action<string> open, tell;
        private readonly bool appInstalled;

        /// <param name="ask">Gets the found numbers and the remembered one. Returns the number to open, or null.</param>
        public ReplyAction(NumberStore store, Func<IList<FoundNumber>, string, string> ask, Action<string> open, Action<string> tell, bool appInstalled)
        {
            this.store = store;
            this.ask = ask;
            this.open = open;
            this.tell = tell;
            this.appInstalled = appInstalled;
        }

        public void Run(MailData mail)
        {
            if (mail == null)
            {
                tell("בחר מייל אחד שקיבלת");
                return;
            }
            var found = PhoneNumbers.Find(MailText.NewestPart(mail.Body));
            var clear = found.Count == 1;
            var number = clear ? found[0].Number : ask(found, Remembered(mail.SenderAddress));
            if (number == null) return;
            open(ChatLink.Build(number, MailText.FirstLine(mail.SenderName, mail.Subject), appInstalled));
            if (!clear) Remember(mail.SenderAddress, number);
        }

        // Remembering is only a convenience. When the file cannot be used, the chat still opens.

        private string Remembered(string address)
        {
            try { return store.Get(address); }
            catch (Exception error) when (error is IOException || error is UnauthorizedAccessException) { return null; }
        }

        private void Remember(string address, string number)
        {
            try { store.Set(address, number); }
            catch (Exception error) when (error is IOException || error is UnauthorizedAccessException) { }
        }
    }
}
