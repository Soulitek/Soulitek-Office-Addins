using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Xml.Linq;
using ReplyOnWhatsApp.Tests;
using Xunit;

namespace RemindOnWhatsApp.Tests
{
    public class ConnectTests
    {
        private const string Calendar = "Microsoft.Outlook.Explorer", MeetingWindow = "Microsoft.Outlook.Appointment";

        private static List<XElement> All(string window, string element) =>
            XDocument.Parse(new Connect().GetCustomUI(window)).Descendants().Where(e => e.Name.LocalName == element).ToList();

        private static string IdMso(XElement element) => element.Attribute("idMso")?.Value;

        // The names are from Microsoft's own lists. With one wrong name Outlook shows no button at all, and no error.
        [Fact]
        public void Button_is_everywhere_a_meeting_can_be_selected()
        {
            var places = All(Calendar, "button").Select(button => button.Parent.Parent).Select(tab => (IdMso(tab.Parent), IdMso(tab)));
            Assert.Equal(new (string, string)[]
            {
                (null, "TabCalendar"),
                (null, "TabCalendarTableView"),
                ("TabSetAppointment", "TabAppointment"),
                ("TabSetReccurringAppointment", "TabRecurringAppointment")
            }, places);
            Assert.Equal(new[] { "tabs", "contextualTabs" }, All(Calendar, "ribbon").Single().Elements().Select(e => e.Name.LocalName));
        }

        [Fact]
        public void Button_is_in_the_window_of_a_meeting()
        {
            var tab = Assert.Single(All(MeetingWindow, "button")).Parent.Parent;
            Assert.Equal("TabAppointment", IdMso(tab));
            Assert.Equal("tabs", tab.Parent.Name.LocalName);
        }

        [Theory]
        [InlineData("Microsoft.Outlook.Mail.Read")]
        [InlineData("Microsoft.Outlook.MeetingRequest.Read")]
        public void Other_windows_get_no_button(string window) => Assert.Null(new Connect().GetCustomUI(window));

        [Theory]
        [InlineData(Calendar)]
        [InlineData(MeetingWindow)]
        public void Every_button_is_complete(string window)
        {
            var ids = XDocument.Parse(new Connect().GetCustomUI(window)).Descendants().Attributes("id").Select(id => id.Value).ToList();
            Assert.Equal(ids.Count, ids.Distinct().Count());
            Assert.All(All(window, "button"), button =>
            {
                Assert.Equal("תזכורת לפגישה", button.Attribute("label").Value);
                Assert.Contains("נבנה באהבה על ידי Soulitek.co.il", button.Attribute("supertip").Value);
                Assert.NotNull(typeof(Connect).GetMethod(button.Attribute("onAction").Value, new[] { typeof(object) }));
                var picture = typeof(Connect).GetMethod(button.Attribute("getImage").Value, new[] { typeof(object) });
                using (var bitmap = Assert.IsType<Bitmap>(picture.Invoke(new Connect(), new object[] { null })))
                    Assert.Equal(new Size(64, 64), bitmap.Size);
            });
        }

        [Fact]
        public void Outlook_can_tell_the_two_add_ins_apart()
        {
            Assert.True(Marshal.IsTypeVisibleFromCom(typeof(Connect)));
            Assert.Equal("F539C00F-F6BD-4212-89B9-A9CB204EC0C9", typeof(Connect).GUID.ToString().ToUpperInvariant());
            Assert.Equal("RemindOnWhatsApp.Connect", Marshal.GenerateProgIdForType(typeof(Connect)));
        }

        private readonly List<string> opened = new List<string>(), told = new List<string>();
        private Connect AddIn() => new Connect { Open = opened.Add, Tell = told.Add, Now = () => new DateTime(2026, 12, 22, 9, 0, 0) };

        [Fact]
        public void A_click_opens_the_chat_with_the_reminder()
        {
            AddIn().OnReminderClick(new FakeControl { Context = new FakeMainWindow(new FakeMeeting()) });
            var link = Assert.Single(opened);
            Assert.Contains("972501234567", link);
            Assert.Contains("תזכורת לפגישה שלנו מחר, יום רביעי 23.12, ב-10:00.", Uri.UnescapeDataString(link));
            Assert.Empty(told);
        }

        [Fact]
        public void A_click_without_a_meeting_gives_a_message()
        {
            AddIn().OnReminderClick(new FakeControl { Context = new FakeMainWindow() });
            Assert.Equal(new[] { "בחר פגישה אחת ביומן" }, told);
        }

        [Fact]
        public void An_unexpected_error_does_not_reach_Outlook()
        {
            AddIn().OnReminderClick(null);
            Assert.Equal(new[] { "משהו השתבש, נסה שוב" }, told);
        }
    }
}
