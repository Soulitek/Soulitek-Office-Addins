using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace ReplyOnWhatsApp.Setup
{
    /// <summary>One window for all the steps: the text and the buttons change.</summary>
    internal class SetupForm : Form
    {
        internal readonly Label Message = new Label { AutoSize = true, MaximumSize = new Size(380, 0), Margin = new Padding(3, 0, 3, 12) };
        internal readonly List<Button> Buttons = new List<Button>();
        internal readonly LinkLabel CreditLabel;

        private readonly FlowLayoutPanel buttonRow = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink };
        private readonly Installation installation;
        private readonly Func<OutlookState> outlook;

        public SetupForm(Installation installation, Func<OutlookState> outlook, Action<string> open)
        {
            this.installation = installation;
            this.outlook = outlook;

            Text = Product.Title;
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
            var state = outlook();
            switch (SetupFlow.Next(state.Installed, state.Running, installation.IsInstalled))
            {
                case SetupFlow.NoOutlook:
                    Show("לא נמצא אאוטלוק קלאסי במחשב הזה", Close("סגור"));
                    break;
                case SetupFlow.CloseOutlook:
                    Show("סגור את אאוטלוק ונסה שוב", Do("נסה שוב", ShowNext), Close("ביטול"));
                    break;
                case SetupFlow.OfferInstall:
                    Show($"להתקין את הכפתור \"{Product.Title}\"?", Do("התקן", Install), Close("ביטול"));
                    break;
                default:
                    Show("הכפתור כבר מותקן. לעדכן או להסיר?\nההסרה תמחק גם את המספרים שנשמרו",
                        Do("עדכן", Install), Do("הסר", Remove), Close("ביטול"));
                    break;
            }
        }

        private void Install() => Change(() => installation.Install(Program.CarriedAddIn()),
            "הותקן. פתח את אאוטלוק וחפש את הכפתור " + Product.Place);

        private void Remove() => Change(installation.Remove, "הכפתור הוסר");

        private void Change(Action change, string done)
        {
            // Outlook may have been opened while this window was waiting.
            if (outlook().Running)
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
