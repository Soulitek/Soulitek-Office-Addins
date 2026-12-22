using ReplyOnWhatsApp;
using Xunit;

namespace RemindOnWhatsApp.Tests
{
    /// <summary>The small window of the first add-in, with the texts and the order of this one.</summary>
    public class MeetingWindowTests
    {
        private static readonly FoundNumber Own = new FoundNumber { Number = "972501234567", Line = "איתן 050-1234567" };
        private static readonly FoundNumber Dana = new FoundNumber { Number = "972527654321", Line = "דנה 052-7654321" };

        private static PickNumberForm Form(string remembered, params FoundNumber[] found) =>
            new PickNumberForm(found, remembered, link => { }, "תזכורת לפגישה", "בפגישה", rememberedFirst: true);

        [Fact]
        public void Texts()
        {
            Assert.Equal("תזכורת לפגישה", Form(null).Text);
            Assert.Equal("לא נמצא נייד בפגישה. לאיזה מספר לפתוח צ'אט?", Form(null).Question.Text);
            Assert.Equal("לא נמצא נייד בפגישה. זה המספר מהפעם הקודמת:", Form(Dana.Number).Question.Text);
        }

        // The number in the text can be the user's own. The remembered one was picked for this customer.
        [Fact]
        public void The_remembered_number_comes_before_another_number_in_the_text()
        {
            var form = Form(Dana.Number, Own);
            Assert.True(form.Other.Checked);
            Assert.False(form.Choices[0].Checked);
            Assert.Equal("052-7654321", form.Typed.Text);
            Assert.Same(form.Typed, form.ActiveControl);
        }

        [Fact]
        public void A_remembered_number_that_is_in_the_text_is_selected_there()
        {
            var form = Form(Dana.Number, Own, Dana);
            Assert.True(form.Choices[1].Checked);
            Assert.Equal("", form.Typed.Text);
        }

        [Fact]
        public void Without_a_remembered_number_the_first_is_selected() => Assert.True(Form(null, Own, Dana).Choices[0].Checked);
    }
}
