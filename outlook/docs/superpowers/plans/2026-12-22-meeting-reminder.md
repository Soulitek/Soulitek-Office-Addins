# Meeting Reminder Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A local button in the calendar of classic Outlook that opens a WhatsApp chat with a reminder for the selected meeting already written.

**Architecture:** A second add-in with its own installer, next to `ReplyOnWhatsApp`. It compiles the existing source files it needs (numbers, window, link, installer) instead of copying them. Writing the message and deciding who gets it are plain functions with no Outlook. The Outlook part reads the meeting through `dynamic`, so tests pass ordinary objects.

**Tech Stack:** C# on .NET Framework 4.8, Windows Forms, .NET SDK 9 for building, xUnit.

**Spec:** `docs/superpowers/specs/2026-12-22-meeting-reminder-design.md`

## Global Constraints

- Classic Outlook for Windows, 32-bit and 64-bit, `AnyCPU`. No NuGet packages in the add-in or the setup.
- No network requests, no log. The only file written after installation is `numbers.txt`. Nothing is ever sent.
- User-visible text is Hebrew, right to left. The credit is exactly `נבנה באהבה על ידי Soulitek.co.il`, its link exactly `https://soulitek.co.il`.
- No exception may leave a method that Outlook calls. Show `משהו השתבש, נסה שוב` instead.
- Tests never start Outlook, connect to it or read a real calendar. No real names, numbers or meetings.
- Do not install from the Claude app. Do not push or publish.
- `ReplyOnWhatsApp` behaves exactly as before: its 209 tests pass without changes to them.

**Fixed values:** class ID `{F539C00F-F6BD-4212-89B9-A9CB204EC0C9}`, ProgID `RemindOnWhatsApp.Connect`, folder `%LOCALAPPDATA%\RemindOnWhatsApp`, installer `RemindOnWhatsApp-Setup.exe`, version 1.0.0.

## Review Focus

1. The user's own number is the only one in an invitation that was sent to a customer: the window opens, no chat with oneself. Test in Task 2.
2. A pasted Zoom invitation whose only Israeli number is a dial-in number: the window opens. Test in Task 2.
3. A meeting from a series: the date of the selected one, and a clear message for the whole series. Tests in Tasks 2 and 3.
4. A long address: the whole link stays under 2,083 characters, the longest Windows opens. Test in Task 1.
5. A tab or button name that is wrong or used twice hides the button without an error: the ribbon text has exactly the names from the design, and every id once. Test in Task 4.

## Files

| File | Responsibility |
|---|---|
| `src/RemindOnWhatsApp/StreetAddress.cs` | Is this location a street address, and its Waze link |
| `src/RemindOnWhatsApp/ReminderText.cs` | The message |
| `src/RemindOnWhatsApp/ReminderAction.cs` | What happens on a click |
| `src/RemindOnWhatsApp/SelectedMeeting.cs` | Reading the selected meeting from Outlook |
| `src/RemindOnWhatsApp/Connect.cs`, `CalendarRibbon.xml`, `MeetingRibbon.xml`, `Button.xml` | What Outlook loads |
| `src/Setup/Product.cs`, `src/RemindOnWhatsApp.Setup/Product.cs` | What differs between the two installers |
| `tests/RemindOnWhatsApp.Tests/` | One test file per source file |

Changes in existing files: `MailText.FirstName` becomes `internal`. `PickNumberForm` gets optional parameters. `src/Setup` reads its names from `Product`.

---

### Task 1: The message

**Files:** Create `src/RemindOnWhatsApp/RemindOnWhatsApp.csproj` (links `PhoneNumbers`, `NumberStore`, `PickNumberForm`, `ChatLink`, `MailText`, `PlainText`, `Credit`, `OfficeInterfaces` and `WhatsApp.png` from `../ReplyOnWhatsApp`), `StreetAddress.cs`, `ReminderText.cs`, the test project. Modify `MailText.cs`, `ReplyOnWhatsApp.sln`.

**Interfaces, produces:**
- `static string StreetAddress.From(string location)`: the address with single spaces, or `null` when it does not look like one.
- `static string StreetAddress.WazeLink(string address)`
- `static string ReminderText.Build(string attendeeName, DateTime start, bool allDay, string location, DateTime now)`. `attendeeName` is `null` when there is not exactly one other attendee.

- [ ] **Step 1: Write the failing tests** (`now` is Tuesday 22.12.2026 09:00)

| Start | All day | Name | Expected first line |
|---|---|---|---|
| 23.12 10:00 | no | `דנה כהן` | `היי דנה, תזכורת לפגישה שלנו מחר, יום רביעי 23.12, ב-10:00.` |
| 22.12 17:30 | no | `null` | `היי, תזכורת לפגישה שלנו היום, יום שלישי 22.12, ב-17:30.` |
| 24.12 9:05 | no | `dana@x.co.il` | `היי, תזכורת לפגישה שלנו ביום חמישי 24.12, ב-9:05.` |
| 26.12 | yes | `null` | `היי, תזכורת לפגישה שלנו בשבת 26.12.` |
| 23.12 | yes | `null` | `היי, תזכורת לפגישה שלנו מחר, יום רביעי 23.12.` |
| 3.1.2027 8:00 | no | `null` | `היי, תזכורת לפגישה שלנו ביום ראשון 3.1, ב-8:00.` |

With location `הרצל 10, רעננה` two lines follow: `כתובת: הרצל 10, רעננה` and `ניווט בוויז: https://waze.com/ul?q=` + the encoded address. With location `Zoom` nothing follows.

`From` returns the address for: `הרצל 10, רעננה`, `רחוב הרצל 10א רעננה`, `ז'בוטינסקי 5, תל אביב`, `הרצל 10, קומה 3`, `10 Herzl St, Raanana`, `Herzl 10`, `  הרצל   10 ` (gives `הרצל 10`), and `הרצל 10` with direction marks inside. It returns `null` for: `null`, empty, `רעננה`, `חדר 2`, `חדר ישיבות 2`, `קומה 3`, `Building 1 Room 1 or Suite 123`, `Microsoft Teams Meeting`, `Zoom 123 456 789`, `זום 10`, `https://zoom.us/j/123`, `הרצל 10 או https://zoom.us/j/1`, `הרצל 10, 050-1234567`, `טלפון 03-1234567`, `שעה 10:00`, `יום רביעי 23.12`, and an address of 81 characters.

`WazeLink("ז'בוטינסקי 5 (קומה 2)")` has no `'`, `(`, `)` or space after `q=`, and decodes back to the address. The full `ChatLink.Build` link for an 80-letter Hebrew address and a 20-letter Hebrew name is shorter than 2,083.

- [ ] **Step 2:** Run `dotnet test`. Expected: the new project does not build, or FAIL.
- [ ] **Step 3:** Implement. Times and dates use `CultureInfo.InvariantCulture`. `Uri.EscapeDataString` can leave `!*'()`, so encode those too.
- [ ] **Step 4:** Run `dotnet test`. Expected: PASS, 209 old tests included.
- [ ] **Step 5:** Commit.

### Task 2: What happens on a click

**Files:** Create `ReminderAction.cs`. Modify `PickNumberForm.cs`.

**Interfaces, produces:**
- `class Attendee { string Name; string Address; }`
- `class MeetingData { DateTime Start, End; bool AllDay, Cancelled, WholeSeries; string Subject, Location, Notes; List<Attendee> Others; }`
- `ReminderAction(NumberStore store, Func<IList<FoundNumber>, string, string> ask, Action<string> open, Action<string> tell, bool appInstalled, DateTime now)` with `void Run(MeetingData meeting)`
- `PickNumberForm(IList<FoundNumber> found, string remembered, Action<string> open, string title = "ענה בוואטסאפ", string place = "במייל", bool rememberedFirst = false)`. `place` is used in `לא נמצא נייד במייל`.

- [ ] **Step 1: Write the failing tests**

No attendees, opens at once without asking: one number in the subject, in the location, or in notes the user typed. The same number twice counts as one.

Asks, with the found numbers in the order subject, location, notes:
- no number; two numbers
- no attendees, the only number in notes with `https://`, or below a quoted email header
- one attendee, one number in the subject, location or notes

A foreign number in the notes is not in the list. A foreign number in the subject is.

Remembering: with one attendee the answer is stored and offered next time. With none, or with two, nothing is stored and the offered number is `null`. Cancel opens and stores nothing. The chat opens also when the file is locked.

The name is in the message with one attendee, and not with two.

Messages, with nothing opened and nothing asked: `null` gives `בחר פגישה אחת ביומן`; whole series `בחר פגישה אחת מהסדרה, ולא את כל הסדרה`; cancelled `הפגישה הזאת בוטלה`; ended a minute ago, or all-day yesterday `הפגישה הזאת כבר עברה`. A whole series that began last year gives the series message. A meeting that started ten minutes ago and an all-day meeting today still open a chat.

`PickNumberForm` with the new parameters: title and `לא נמצא נייד בפגישה`; `rememberedFirst` selects the remembered number also when it is not in the list.

- [ ] **Step 2:** Run. Expected: FAIL. **Step 3:** Implement. **Step 4:** Run `dotnet test`. Expected: PASS. **Step 5:** Commit.

### Task 3: Reading the meeting from Outlook

**Files:** Create `SelectedMeeting.cs`, `FakeCalendar.cs` in the tests.

**Interfaces, produces:** `static MeetingData SelectedMeeting.Read(dynamic window)`: `null` when there is not exactly one meeting.

Outlook's values: explorer 34, open item window 35, appointment 26. `MeetingStatus` 3 received, 5 and 7 cancelled. `RecurrenceState` 1 whole series. `Recipient.Type` 3 room.

- [ ] **Step 1: Write the failing tests:** a selected meeting and an open one give all fields. `null` for nothing selected, two selected, a selected email, and a view whose `Selection` throws. An occurrence keeps its own `Start` and is not `WholeSeries`; state 1 is. Status 5 and 7 are `Cancelled`. Attendees: the user's own addresses (any letter case) and rooms are left out; the organizer of a received meeting is added once, also when listed as a recipient; when the organizer's address cannot be read, the name still counts as another person; an Exchange attendee gives the normal address; an attendee that Outlook did not recognise keeps the name with no address. Notes that throw give an empty string.
- [ ] **Step 2:** Run. Expected: FAIL. **Step 3:** Implement. **Step 4:** Run `dotnet test`. Expected: PASS. **Step 5:** Commit.

### Task 4: The button and the installer

**Files:** Create `Connect.cs`, the three XML files, `src/RemindOnWhatsApp.Setup/` (compiles `../Setup/*.cs` except `Product.cs`), its tests. Modify `src/Setup/Installation.cs`, `SetupForm.cs`, `Program.cs`, `Setup.csproj`; create `src/Setup/Product.cs`.

**Interfaces, produces:**
- `Connect` with `GetCustomUI`, `Bitmap OnGetImage(object)`, `void OnReminderClick(object)`, and `internal` `Open`, `Tell`, `Now`.
- `static class Product` in each setup project: `const string Id, Name, Folder, Library, Title, Description, Place`. `Place` ends the sentence `הותקן. פתח את אאוטלוק וחפש את הכפתור `.

- [ ] **Step 1: Write the failing tests:** `Microsoft.Outlook.Explorer` gives exactly the four calendar places of the design, `Microsoft.Outlook.Appointment` gives `TabAppointment` with no tab set, every other window `null`. Every `id` is unique. Each button has the label `תזכורת לפגישה`, the credit in `supertip`, and callbacks that exist on `Connect`. The class ID and ProgID are the fixed values and differ from the first add-in's. A click opens the chat with a reminder, a click with nothing selected gives the message, `OnReminderClick(null)` gives `משהו השתבש, נסה שוב`. Installing writes `RemindOnWhatsApp.dll` and the registry values, removing deletes them and leaves the entries of `ReplyOnWhatsApp` in place. The window asks `להתקין את הכפתור "תזכורת לפגישה"?` and ends with `הותקן. פתח את אאוטלוק וחפש את הכפתור ביומן`.
- [ ] **Step 2:** Run. Expected: FAIL. **Step 3:** Implement. **Step 4:** Run `dotnet test`. Expected: PASS. **Step 5:** Commit.

### Task 5: Documents and the setup file

**Files:** Create `docs/meeting-reminder.md` (Hebrew: what it does, installation, IT, privacy). Modify the front `README.md`, `outlook/README.md` (one link), `docs/manual-test.md`.

- [ ] **Step 1:** Write them. The privacy part says what goes to WhatsApp: number, first name, day, hour and address, and never the subject or notes. The manual test starts with the button's place and a meeting from a series.
- [ ] **Step 2:** Run `dotnet test` and `dotnet build -c Release`. Copy the setup to `dist/RemindOnWhatsApp-Setup.exe`.
- [ ] **Step 3:** Commit. Give Eitan the setup file and the manual test.
