using System;
using System.Windows.Forms;

namespace ReplyOnWhatsApp
{
    internal static class Credit
    {
        private const string Site = "Soulitek.co.il";
        public const string Text = "נבנה באהבה על ידי " + Site;
        public const string Url = "https://soulitek.co.il";

        public static LinkLabel CreateLabel(Action<string> open)
        {
            var label = new LinkLabel
            {
                Text = Text,
                LinkArea = new LinkArea(Text.Length - Site.Length, Site.Length),
                AutoSize = true
            };
            label.LinkClicked += (sender, args) => open(Url);
            return label;
        }
    }
}
