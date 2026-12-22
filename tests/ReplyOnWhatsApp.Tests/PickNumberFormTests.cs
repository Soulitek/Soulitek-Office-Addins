using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using Xunit;

namespace ReplyOnWhatsApp.Tests
{
    public class PickNumberFormTests
    {
        private static readonly FoundNumber Dana = new FoundNumber { Number = "972501234567", Line = "דנה, נייד 050-1234567" };
        private static readonly FoundNumber Yossi = new FoundNumber { Number = "972527654321", Line = "יוסי 052-7654321" };
        private readonly List<string> opened = new List<string>();

        private PickNumberForm Form(string remembered, params FoundNumber[] found) =>
            new PickNumberForm(found, remembered, opened.Add);

        // PerformClick does nothing on a window that is not on the screen.
        private static void Raise(Control control, string method, EventArgs args) =>
            control.GetType().GetMethod(method, BindingFlags.Instance | BindingFlags.NonPublic, null, new[] { args.GetType() }, null)
                .Invoke(control, new object[] { args });
        private static void Click(Control control) => Raise(control, "OnClick", new EventArgs());

        [Fact]
        public void Shows_each_number_with_its_line_and_selects_the_first()
        {
            var form = Form(null, Dana, Yossi);
            Assert.Equal(2, form.Choices.Count);
            Assert.Contains("050-1234567", form.Choices[0].Text);
            Assert.Contains("יוסי 052-7654321", form.Choices[1].Text);
            Assert.True(form.Choices[0].Checked);
            Click(form.OpenButton);
            Assert.Equal("972501234567", form.Chosen);
        }

        [Fact]
        public void Selects_the_remembered_number()
        {
            var form = Form(Yossi.Number, Dana, Yossi);
            Assert.True(form.Choices[1].Checked);
            Assert.Equal("", form.Typed.Text);
            Click(form.OpenButton);
            Assert.Equal(Yossi.Number, form.Chosen);
        }

        [Fact]
        public void Remembered_number_that_is_not_in_the_email_is_filled_in_but_not_selected()
        {
            var form = Form("972541111111", Dana, Yossi);
            Assert.Equal("054-1111111", form.Typed.Text);
            Assert.False(form.Other.Checked);
            Click(form.OpenButton);
            Assert.Equal(Dana.Number, form.Chosen);
        }

        [Fact]
        public void Remembered_number_is_selected_when_the_email_has_none()
        {
            var form = Form("972541111111");
            Assert.Contains("זה המספר מהפעם הקודמת", form.Question.Text);
            Assert.True(form.Other.Checked);
            Click(form.OpenButton);
            Assert.Equal("972541111111", form.Chosen);
        }

        [Fact]
        public void Without_numbers_the_user_types_one()
        {
            var form = Form(null);
            Assert.Empty(form.Choices);
            Assert.True(form.Other.Checked);
            Assert.Equal("", form.Typed.Text);
            form.Typed.Text = "050-1234567";
            Click(form.OpenButton);
            Assert.Equal("972501234567", form.Chosen);
            Assert.Equal(DialogResult.OK, form.DialogResult);
        }

        [Theory]
        [InlineData("12345")]
        [InlineData("")]
        public void A_bad_number_keeps_the_window_open(string typed)
        {
            var form = Form(null);
            Assert.Equal("", form.ErrorLabel.Text);
            form.Typed.Text = typed;
            Click(form.OpenButton);
            Assert.Null(form.Chosen);
            Assert.Equal("המספר לא תקין", form.ErrorLabel.Text);
            Assert.Equal(DialogResult.None, form.DialogResult);
        }

        [Fact]
        public void Typing_moves_the_selection_to_the_typed_number()
        {
            var form = Form(null, Dana, Yossi);
            form.Typed.Text = "054-1111111";
            Assert.True(form.Other.Checked);
            Assert.False(form.Choices[0].Checked);
        }

        [Fact]
        public void Nothing_is_chosen_before_the_button() => Assert.Null(Form(null, Dana, Yossi).Chosen);

        [Fact]
        public void Is_Hebrew_and_closes_with_the_keyboard()
        {
            var form = Form(null, Dana, Yossi);
            Assert.Equal(RightToLeft.Yes, form.RightToLeft);
            Assert.True(form.RightToLeftLayout);
            Assert.Equal("ענה בוואטסאפ", form.Text);
            Assert.Same(form.OpenButton, form.AcceptButton);
            Assert.Equal(DialogResult.Cancel, form.CancelButton.DialogResult);
        }

        [Fact]
        public void Credit_has_a_link_to_the_site()
        {
            var form = Form(null);
            var link = form.CreditLabel;
            Assert.Equal("נבנה באהבה על ידי Soulitek.co.il", link.Text);
            Assert.Equal("Soulitek.co.il", link.Text.Substring(link.LinkArea.Start, link.LinkArea.Length));
            Raise(link, "OnLinkClicked", new LinkLabelLinkClickedEventArgs(link.Links[0]));
            Assert.Equal(new[] { "https://soulitek.co.il" }, opened);
            Assert.Equal(DialogResult.None, form.DialogResult);
        }

        [Fact]
        public void Every_control_is_in_the_window()
        {
            var form = Form(null, Dana, Yossi);
            IEnumerable<Control> All(Control parent) => parent.Controls.Cast<Control>().SelectMany(c => new[] { c }.Concat(All(c)));
            var all = All(form).ToList();
            foreach (var control in form.Choices.Concat(new Control[] { form.Other, form.Typed, form.OpenButton, form.ErrorLabel, form.CreditLabel }))
                Assert.Contains(control, all);
        }
    }
}
