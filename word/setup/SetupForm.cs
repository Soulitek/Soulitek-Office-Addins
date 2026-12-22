using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using ReplyOnWhatsApp;

namespace CheckBeforeSending.Setup
{
    /// <summary>One window for all the steps: the text and the buttons change. Same window as in the Outlook setup.</summary>
    internal class SetupForm : Form
    {
        private const string Title = "בדיקה לפני שליחה";

        internal readonly Label Message = new Label { AutoSize = true, MaximumSize = new Size(380, 0), Margin = new Padding(3, 0, 3, 12) };
        internal readonly List<Button> Buttons = new List<Button>();
        internal readonly LinkLabel CreditLabel;

        private readonly FlowLayoutPanel buttonRow = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink };
        private readonly Installation installation;
        private readonly Func<WordState> word;

        public SetupForm(Installation installation, Func<WordState> word, Action<string> open)
        {
            this.installation = installation;
            this.word = word;

            Text = Title;
            Font = new Font("Segoe UI", 10);
            RightToLeft = RightToLeft.Yes;
            RightToLeftLayout = true;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = MinimizeBox = ShowIcon = false;
            StartPosition = FormStartPosition.CenterScreen;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            MinimumSize = new Size(340, 0);
            Padding = new Padding(16);

            CreditLabel = Credit.CreateLabel(open);
            CreditLabel.Font = new Font("Segoe UI", 8.5f);
            CreditLabel.Margin = new Padding(3, 12, 3, 0);

            var rows = new TableLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1, Dock = DockStyle.Fill };
            rows.Controls.Add(Message);
            rows.Controls.Add(buttonRow);
            rows.Controls.Add(CreditLabel);
            Controls.Add(rows);
            ShowNext();
        }

        private void ShowNext()
        {
            var state = word();
            if (state.Running)
                Show("סגור את Word ונסה שוב", Do("נסה שוב", ShowNext), Close("ביטול"));
            else if (installation.IsInstalled)
                Show("הכפתור כבר מותקן. לעדכן או להסיר?", Do("עדכן", Install), Do("הסר", Remove), Close("ביטול"));
            else if (state.Installed)
                Show($"להתקין את הכפתור \"{Title}\"?", Do("התקן", Install), Close("ביטול"));
            else
                Show("לא נמצא Word במחשב הזה", Close("סגור"));
        }

        private void Install() => Change(() => installation.Install(Program.CarriedAddIn()),
            "הותקן. פתח את Word וחפש את הכפתור בלשונית \"בית\"");

        private void Remove() => Change(installation.Remove, "הכפתור הוסר");

        private void Change(Action change, string done)
        {
            // Word may have been opened while this window was waiting.
            if (word().Running)
            {
                ShowNext();
                return;
            }
            try
            {
                change();
                Show(done, Close("סגור"));
            }
            catch (Exception error)
            {
                Show("לא הצליח: " + error.Message, Close("סגור"));
            }
        }

        private void Show(string message, params Button[] buttons)
        {
            Message.Text = message;
            Buttons.Clear();
            Buttons.AddRange(buttons);
            buttonRow.Controls.Clear();
            buttonRow.Controls.AddRange(buttons);
            AcceptButton = buttons[0];
            CancelButton = buttons[buttons.Length - 1];
            ActiveControl = buttons[0];
        }

        private static Button Do(string label, Action action)
        {
            var button = NewButton(label);
            button.Click += (sender, args) => action();
            return button;
        }

        private static Button Close(string label)
        {
            var button = NewButton(label);
            button.DialogResult = DialogResult.Cancel;
            return button;
        }

        private static Button NewButton(string label) => new Button { Text = label, AutoSize = true, Padding = new Padding(8, 2, 8, 2) };
    }
}
