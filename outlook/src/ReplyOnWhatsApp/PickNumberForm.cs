using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace ReplyOnWhatsApp
{
    /// <summary>Opens when the email or the meeting has no single clear number.</summary>
    internal class PickNumberForm : Form
    {
        internal readonly Label Question = new Label { AutoSize = true, Margin = new Padding(3, 0, 3, 8) };
        internal readonly List<RadioButton> Choices = new List<RadioButton>();
        internal readonly RadioButton Other = new RadioButton { Text = "מספר אחר:", AutoSize = true, Anchor = AnchorStyles.Left };
        internal readonly TextBox Typed = new TextBox { Width = 170, RightToLeft = RightToLeft.No, Anchor = AnchorStyles.Left };
        internal readonly Button OpenButton = new Button { Text = "פתח צ'אט", AutoSize = true, Padding = new Padding(8, 2, 8, 2) };
        internal readonly Label ErrorLabel = new Label { AutoSize = true, ForeColor = Color.Firebrick };
        internal readonly LinkLabel CreditLabel;

        /// <summary>The number to open, or null when the user cancelled.</summary>
        public string Chosen { get; private set; }

        /// <param name="place">Where the numbers were searched, for the question.</param>
        /// <param name="rememberedFirst">Select the remembered number also when it is not one of the found ones.</param>
        public PickNumberForm(IList<FoundNumber> found, string remembered, Action<string> open,
            string title = "ענה בוואטסאפ", string place = "במייל", bool rememberedFirst = false)
        {
            Text = title;
            Font = new Font("Segoe UI", 10);
            RightToLeft = RightToLeft.Yes;
            RightToLeftLayout = true;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = MinimizeBox = ShowIcon = ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            Padding = new Padding(12);

            Question.Text = found.Count > 0 ? "לאיזה מספר לפתוח צ'אט?"
                : remembered == null ? $"לא נמצא נייד {place}. לאיזה מספר לפתוח צ'אט?"
                : $"לא נמצא נייד {place}. זה המספר מהפעם הקודמת:";
            var rows = new TableLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 2, Dock = DockStyle.Fill };
            AddRow(rows, Question);
            foreach (var number in found)
            {
                // The marks keep a + on the left side of the number, and the number first also when the line is in English.
                var choice = new RadioButton
                {
                    Text = $"\u200E{PhoneNumbers.Display(number.Number)}\u200E\u200F   {number.Line}",
                    Tag = number.Number, AutoSize = true, UseMnemonic = false
                };
                Choices.Add(choice);
                AddRow(rows, choice);
            }
            rows.Controls.Add(Other);
            rows.Controls.Add(Typed);
            AddRow(rows, ErrorLabel);

            var cancel = new Button { Text = "ביטול", AutoSize = true, Padding = new Padding(8, 2, 8, 2), DialogResult = DialogResult.Cancel };
            var buttons = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Anchor = AnchorStyles.Left };
            buttons.Controls.Add(OpenButton);
            buttons.Controls.Add(cancel);
            AddRow(rows, buttons);

            CreditLabel = Credit.CreateLabel(open);
            CreditLabel.Font = new Font("Segoe UI", 8.5f);
            CreditLabel.Margin = new Padding(3, 10, 3, 0);
            AddRow(rows, CreditLabel);
            Controls.Add(rows);

            AcceptButton = OpenButton;
            CancelButton = cancel;
            OpenButton.Click += (sender, args) => Choose();
            Typed.Click += (sender, args) => Other.Checked = true;
            Typed.TextChanged += (sender, args) => Other.Checked = true;

            var selected = Choices.FirstOrDefault(choice => (string)choice.Tag == remembered);
            if (selected == null && remembered != null) Typed.Text = PhoneNumbers.Display(remembered);
            // In an email, one address can serve several people, so a number from this email comes before the remembered one.
            if (selected == null && remembered != null && rememberedFirst) selected = Other;
            selected = selected ?? Choices.FirstOrDefault() ?? Other;
            selected.Checked = true;
            // A radio button is selected when it gets the focus, so the focus must start at the right one.
            ActiveControl = selected == Other ? (Control)Typed : selected;
        }

        private void Choose()
        {
            var number = Other.Checked ? PhoneNumbers.Parse(Typed.Text) : (string)Choices.First(choice => choice.Checked).Tag;
            if (number == null)
            {
                ErrorLabel.Text = "המספר לא תקין";
                Typed.Focus();
                return;
            }
            Chosen = number;
            DialogResult = DialogResult.OK;
        }

        private static void AddRow(TableLayoutPanel rows, Control control)
        {
            rows.Controls.Add(control);
            rows.SetColumnSpan(control, 2);
        }
    }
}
