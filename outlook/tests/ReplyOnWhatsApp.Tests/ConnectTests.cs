using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Xml.Linq;
using Xunit;

namespace ReplyOnWhatsApp.Tests
{
    public class ConnectTests
    {
        private static XElement Button(string xml) =>
            XDocument.Parse(xml).Descendants().Single(e => e.Name.LocalName == "button");

        [Theory]
        [InlineData("Microsoft.Outlook.Explorer", "TabMail")]
        [InlineData("Microsoft.Outlook.Mail.Read", "TabReadMessage")]
        public void Button_is_on_the_right_tab(string window, string tab)
        {
            var xml = new Connect().GetCustomUI(window);
            Assert.Equal(tab, XDocument.Parse(xml).Descendants().Single(e => e.Name.LocalName == "tab").Attribute("idMso").Value);
            Assert.Equal("ענה בוואטסאפ", Button(xml).Attribute("label").Value);
            Assert.Contains("נבנה באהבה על ידי Soulitek.co.il", Button(xml).Attribute("supertip").Value);
        }

        [Fact]
        public void Other_windows_get_no_button() =>
            Assert.Null(new Connect().GetCustomUI("Microsoft.Outlook.Mail.Compose"));

        [Fact]
        public void Outlook_can_call_the_button_by_name()
        {
            var click = Button(new Connect().GetCustomUI("Microsoft.Outlook.Explorer")).Attribute("onAction").Value;
            Assert.NotNull(typeof(Connect).GetMethod(click));
            Assert.True(Marshal.IsTypeVisibleFromCom(typeof(Connect)));
            Assert.Equal("DD2CCC8A-9DD5-459D-A3D3-43CF578321ED", typeof(Connect).GUID.ToString().ToUpperInvariant());
            Assert.Equal("ReplyOnWhatsApp.Connect", Marshal.GenerateProgIdForType(typeof(Connect)));
        }

        [Fact]
        public void The_button_shows_the_WhatsApp_icon()
        {
            var button = Button(new Connect().GetCustomUI("Microsoft.Outlook.Explorer"));
            Assert.Null(button.Attribute("imageMso"));
            var method = typeof(Connect).GetMethod(button.Attribute("getImage").Value);
            using (var picture = Assert.IsType<Bitmap>(method.Invoke(new Connect(), new object[] { null })))
            {
                Assert.Equal(new Size(64, 64), picture.Size);
                Assert.Equal(Color.FromArgb(0x25, 0xD3, 0x66), picture.GetPixel(32, 4));
                Assert.Equal(0, picture.GetPixel(0, 0).A);
            }
        }

        private readonly List<string> opened = new List<string>(), told = new List<string>();
        private Connect AddIn() => new Connect { Open = opened.Add, Tell = told.Add };

        [Fact]
        public void A_click_opens_the_chat()
        {
            AddIn().OnReplyClick(new FakeControl { Context = new FakeMainWindow(new FakeMail()) });
            Assert.Contains("972501234567", Assert.Single(opened));
            Assert.Empty(told);
        }

        [Fact]
        public void A_click_without_an_email_gives_a_message()
        {
            AddIn().OnReplyClick(new FakeControl { Context = new FakeMainWindow() });
            Assert.Equal(new[] { "בחר מייל אחד שקיבלת" }, told);
        }

        [Fact]
        public void An_unexpected_error_does_not_reach_Outlook()
        {
            AddIn().OnReplyClick(null);
            Assert.Equal(new[] { "משהו השתבש, נסה שוב" }, told);
        }
    }
}
