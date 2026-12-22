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
    }
}
