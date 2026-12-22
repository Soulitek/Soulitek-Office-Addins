# Reply on WhatsApp Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A local button in classic Outlook that opens a WhatsApp chat with the sender of the selected email, with the first line written.

**Architecture:** One small library that Outlook loads (a COM add-in), and one setup program that carries it inside. Finding numbers, writing the first line and building the link are plain functions with no Outlook. The Outlook part reads the selected email through `dynamic`, so tests can pass ordinary objects.

**Tech Stack:** C# on .NET Framework 4.8 (`net48`), Windows Forms, .NET SDK 9 for building, xUnit for tests.

**Spec:** `docs/superpowers/specs/2026-12-22-reply-on-whatsapp-design.md`

## Global Constraints

- Classic Outlook for Windows, 32-bit and 64-bit. Build as `AnyCPU`.
- No network requests, no log. The only file written after installation is `numbers.txt`.
- Nothing is ever sent. The only things started are a `whatsapp://send` or `https://wa.me/` link built by `ChatLink.Build`, and `Credit.Url` when the user clicks it.
- No NuGet packages in the add-in or the setup. Packages only for building and testing: the .NET Framework reference assemblies, `xunit`, `xunit.runner.visualstudio`, `Microsoft.NET.Test.Sdk`.
- User-visible text is Hebrew, right to left. The credit is exactly `נבנה באהבה על ידי Soulitek.co.il`, and its link is exactly `https://soulitek.co.il`.
- No exception may leave a method that Outlook calls. Show `משהו השתבש, נסה שוב` instead.
- **Tests never start Outlook, connect to it or read real email.** Only Eitan clicks the button in his Outlook.
- **Install only from Eitan's own terminal or by a double-click.** Registry and `%LOCALAPPDATA%` changes made by the Claude app are visible only to that app, so Outlook would not see them.
- Nothing is pushed or published.

## Review Focus

1. A reply where only the quoted part has a number (often the user's own): the window opens, no chat with that number. Test in Task 2.
2. A Hebrew email with invisible direction marks inside the number: the number is still found. Test in Task 2.
3. A sender that is a company or an address (`משרד כהן בע"מ`, `info@x.co.il`): no "היי משרד". Test in Task 2.
4. An encrypted email whose text cannot be read: the window opens, no error. Test in Task 4.
5. Updating while Outlook is open: the setup asks to close Outlook and changes nothing. Test in Task 5.

## Files

| File | Responsibility |
|---|---|
| `src/ReplyOnWhatsApp/Connect.cs`, `Ribbon.xml` | What Outlook loads: the button and its click |
| `src/ReplyOnWhatsApp/PhoneNumbers.cs` | Finding, checking and displaying numbers |
| `src/ReplyOnWhatsApp/MailText.cs` | The sender's own part of the email, and the first line |
| `src/ReplyOnWhatsApp/ChatLink.cs` | Building the link |
| `src/ReplyOnWhatsApp/Credit.cs` | The credit text and link, compiled into both projects |
| `src/ReplyOnWhatsApp/NumberStore.cs` | Remembered numbers |
| `src/ReplyOnWhatsApp/PickNumberForm.cs` | The small window |
| `src/ReplyOnWhatsApp/SelectedMail.cs` | Reading the selected email from Outlook |
| `src/ReplyOnWhatsApp/ReplyAction.cs` | What happens on a click |
| `src/Setup/Installation.cs`, `SetupForm.cs`, `Program.cs` | Install, update, remove |
| `tests/ReplyOnWhatsApp.Tests/` | One test file per source file |

A number is always a string of digits with the country code and no `+`: `972501234567`.

---

### Task 1: A button that opens a chat (the trial)

Answers the two open questions before anything else is built: does Outlook load the add-in without administrator rights, and does WhatsApp open with Hebrew text.

**Files:** Create `.gitignore` (`bin/`, `obj/`, `dist/`), `ReplyOnWhatsApp.sln`, both projects in `src/`, the test project, `Connect.cs`, `Ribbon.xml`, `ChatLink.cs`, `PhoneNumbers.cs` (only `Parse`), `Installation.cs`, `Program.cs`.

**Interfaces, produces:**
- `static string PhoneNumbers.Parse(string typed)`: a number, or `null` when not valid. Accepts Israeli numbers of 9 or 10 digits that start with `0`, and 8 to 15 digits after `+` or `00`.
- `static string ChatLink.Build(string number, string text, bool appInstalled)`; throws `ArgumentException` when `number` is not 8 to 15 digits.
- `static bool ChatLink.AppInstalled()`: true when `HKEY_CLASSES_ROOT\whatsapp` exists.
- `Installation(string folder, RegistryKey classes, RegistryKey addins)` with `void Install(byte[] dll)`, `void Remove()`, `bool IsInstalled`.
- `ReplyOnWhatsApp-Setup.exe /install` and `/remove`: no windows, exit code 0 on success.

**Fixed values:**
- Class ID `{DD2CCC8A-9DD5-459D-A3D3-43CF578321ED}`, ProgID `ReplyOnWhatsApp.Connect`.
- `Connect` declares the two Office interfaces itself, so no Office files are needed: `IDTExtensibility2` `{B65AD801-ABAF-11D0-BB8B-00A0C90F2744}` and `IRibbonExtensibility` `{000C0396-0000-0000-C000-000000000046}`. It needs `[ComVisible(true)]` and `ClassInterfaceType.AutoDispatch`, or the button's click is not found.
- Ribbon: `Microsoft.Outlook.Explorer` gets a group on `TabMail`, `Microsoft.Outlook.Mail.Read` gets one on `TabReadMessage`. Any other window gets `null`. Large button, label `ענה בוואטסאפ`, `imageMso="ReviewNewComment"`, `supertip` with the credit text.
- Folder: `%LOCALAPPDATA%\ReplyOnWhatsApp`.
- Registry, all under `HKEY_CURRENT_USER`: `Software\Microsoft\Office\Outlook\Addins\ReplyOnWhatsApp.Connect` (`FriendlyName`, `Description`, `LoadBehavior` = 3). `Software\Classes\ReplyOnWhatsApp.Connect\CLSID`. `InprocServer32` (`mscoree.dll`, `ThreadingModel` = `Both`, `Class`, `Assembly`, `RuntimeVersion` = `v4.0.30319`, `CodeBase`) under both `Software\Classes\CLSID\{...}` and `Software\Classes\WOW6432Node\CLSID\{...}`, the second for 32-bit Outlook.

- [ ] **Step 1: Write the failing tests**

```csharp
[Theory]
[InlineData("050-1234567", "972501234567")]
[InlineData("03-1234567", "97231234567")]
[InlineData("+44 7700 900123", "447700900123")]
[InlineData("00972501234567", "972501234567")]
[InlineData("12345", null)]
[InlineData("דנה", null)]
public void Parse(string typed, string expected) => Assert.Equal(expected, PhoneNumbers.Parse(typed));

[Fact] public void Link_for_the_app() => Assert.Equal(
    "whatsapp://send?phone=972501234567&text=%D7%94%D7%99%D7%99%20%26%20%22a%22",
    ChatLink.Build("972501234567", "היי & \"a\"", appInstalled: true));

[Fact] public void Link_for_the_browser() => Assert.Equal(
    "https://wa.me/972501234567?text=a%20b", ChatLink.Build("972501234567", "a b", appInstalled: false));

[Fact] public void Link_refuses_anything_but_digits() => Assert.Throws<ArgumentException>(
    () => ChatLink.Build("972&x=1", "a", appInstalled: true));
```

Installation tests use a temporary folder and a key under `HKEY_CURRENT_USER\Software\ReplyOnWhatsAppTests`, removed at the end: `Install` writes the DLL and every value above; `Install` twice works; `Remove` leaves no file, folder or key, and does not touch another add-in's key next to it.

- [ ] **Step 2:** Run `dotnet test`. Expected: FAIL.
- [ ] **Step 3:** Implement. In this task the click asks for a number with `Microsoft.VisualBasic.Interaction.InputBox` and opens a chat with `היי, זה ניסיון:`. Task 4 replaces this.
- [ ] **Step 4:** Run `dotnet test`. Expected: PASS.
- [ ] **Step 5:** Run `dotnet build -c Release`, copy the setup to `dist/ReplyOnWhatsApp-Setup.exe`. Commit.
- [ ] **Step 6: Stop and ask Eitan** to close Outlook, run the setup, open Outlook, click the button and type his own number. Pass: the button is there, WhatsApp opens on the right chat, the Hebrew line is whole. If it fails, go back to the design before Task 2.

### Task 2: Numbers and first line

**Files:** Modify `PhoneNumbers.cs`. Create `MailText.cs`. Tests for both.

**Interfaces, produces:**
- `class FoundNumber { string Number; string Line; }`: `Line` is the line it was found in, trimmed, at most 60 characters.
- `static List<FoundNumber> PhoneNumbers.Find(string text)`: in order, each number once.
- `static string PhoneNumbers.Display(string number)`: `050-1234567`, or `+447700900123` for a foreign number.
- `static string MailText.NewestPart(string body)`
- `static string MailText.FirstLine(string senderName, string subject)`

- [ ] **Step 1: Write the failing tests**

`Find` returns `972501234567` for each of: `050-1234567`, `050 123 4567`, `(050) 1234567`, `050.123.4567`, `0501234567`, `+972-50-1234567`, `+972 (0)50-1234567`, `972501234567`, `https://wa.me/972501234567`, and `050-1234567` with U+200E, U+200F, U+202A or U+202C before, after and between the digits.

`Find` returns nothing for: `03-1234567`, `+972-3-1234567`, `077-1234567`, `חשבונית 90501234567`, `05012345678`, an empty string, `null`.

`Find` returns two items for `נייד 050-1234567\nיוסי 052-7654321\nשוב 050-1234567`, with the lines `נייד 050-1234567` and `יוסי 052-7654321`. `Find("+44 7700 900123")` returns `447700900123`.

`NewestPart` returns only what is above the first of these, and an empty string when nothing is above it:
- a line that starts with `From:` or `מאת:`, when one of the next three lines starts with `Sent:`, `Date:`, `To:`, `נשלח:`, `תאריך:` or `אל:`
- `-----Original Message-----`, `-----הודעה מקורית-----`, `---------- Forwarded message ---------`
- Gmail's header, also when it is split over two lines: starts with `On ` and ends with `wrote:`, or starts with `בתאריך` and ends with `:`

It keeps the whole text when a line only starts with `מאת:` and no header line follows. Direction marks at the start of a line do not hide the header.

```csharp
[Theory]
[InlineData("דנה כהן", "הצעת מחיר", "היי דנה, לגבי המייל \"הצעת מחיר\":")]
[InlineData("Cohen, Dana", "Quote", "היי Dana, לגבי המייל \"Quote\":")]
[InlineData("דנה כהן", "RE: השב: FW: הצעת מחיר", "היי דנה, לגבי המייל \"הצעת מחיר\":")]
[InlineData("דנה כהן", "", "היי דנה, לגבי המייל שלך:")]
[InlineData("משרד כהן בע\"מ", "הצעה", "היי, לגבי המייל \"הצעה\":")]
[InlineData("info@x.co.il", "הצעה", "היי, לגבי המייל \"הצעה\":")]
[InlineData("Support Team", "הצעה", "היי, לגבי המייל \"הצעה\":")]
[InlineData("דנה", "הצעה", "היי דנה, לגבי המייל \"הצעה\":")]
public void FirstLine(string sender, string subject, string expected) =>
    Assert.Equal(expected, MailText.FirstLine(sender, subject));
```

A subject over 100 characters is cut and ends with `...`. The name is dropped when it has a digit, `@`, more than three words, or one of these words: `בע"מ`, `משרד`, `חברת`, `קבוצת`, `צוות`, `שירות`, `תמיכה`, `Ltd`, `Inc`, `Team`, `Support`, `Service`, `Info`, `Office`, `Sales`, `noreply`, `no-reply`.

- [ ] **Step 2:** Run `dotnet test`. Expected: the new tests FAIL.
- [ ] **Step 3:** Implement. Remove direction marks (U+200E, U+200F, U+202A to U+202E, U+2066 to U+2069) before searching.
- [ ] **Step 4:** Run `dotnet test`. Expected: PASS. Commit.

### Task 3: Remembered numbers and the window

**Files:** Create `NumberStore.cs`, `PickNumberForm.cs`, `Credit.cs`. Tests for the first two.

**Interfaces:**
- Consumes: `FoundNumber`, `PhoneNumbers.Parse`, `PhoneNumbers.Display`.
- Produces: `NumberStore(string file)` with `string Get(string address)` (`null` when unknown) and `void Set(string address, string number)`.
- Produces: `Credit.Text`, `Credit.Url` (constants) and `static LinkLabel Credit.CreateLabel(Action<string> open)`; only `Soulitek.co.il` is the link part.
- Produces: `PickNumberForm(IList<FoundNumber> found, string remembered, Action<string> open)` with `string Chosen` (`null` until a valid choice), internal controls `Choices` (radio buttons), `Typed`, `OpenButton`, `ErrorLabel`, `CreditLabel`.

- [ ] **Step 1: Write the failing tests**
  - Store: set then get; address in another letter case is the same; the last set wins; a missing file gives `null`; a damaged line is skipped and the others still work; Hebrew in the folder path works. File format: one `address<TAB>number` per line, UTF-8.
  - Window, without showing it: two found numbers give two choices with number and line, the first selected; the remembered number is selected when it is one of them; a remembered number that is not in the email appears in `Typed`, selected; no numbers and nothing remembered gives an empty, selected `Typed`; typing `12345` and pressing `OpenButton` leaves `Chosen` as `null` and shows `המספר לא תקין`; typing `050-1234567` gives `972501234567`; `RightToLeft` is on; `CreditLabel` has the exact text, its link part is `Soulitek.co.il`, and clicking it calls `open` with `https://soulitek.co.il` and leaves the window open.
- [ ] **Step 2:** Run `dotnet test`. Expected: the new tests FAIL.
- [ ] **Step 3:** Implement. Texts as in the spec's window. Enter opens the chat, Esc cancels.
- [ ] **Step 4:** Run `dotnet test`. Expected: PASS.
- [ ] **Step 5:** Save the window as an image with `DrawToBitmap`, for two numbers and for none, and look at it: right to left, nothing cut. Commit.

### Task 4: The click

**Files:** Create `SelectedMail.cs`, `ReplyAction.cs`. Modify `Connect.cs`. Tests for the first two.

**Interfaces:**
- Consumes: everything from Tasks 1 to 3.
- Produces: `class MailData { string SenderName; string SenderAddress; string Subject; string Body; }`
- Produces: `static MailData SelectedMail.Read(dynamic window)`: `window` is Outlook's main window or an open email. `null` when there is not exactly one received email.
- Produces: `ReplyAction(NumberStore store, Func<IList<FoundNumber>, string, string> ask, Action<string> open, Action<string> tell, bool appInstalled)` with `void Run(MailData mail)`.

**Outlook details:** the main window has `Selection`, an open email has `CurrentItem`. An email has `Class` = 43. For an Exchange sender (`SenderEmailType` = `EX`) the address is `Sender.GetExchangeUser().PrimarySmtpAddress`, or `SenderEmailAddress` when that fails. An email is the user's own when its address is the `SmtpAddress` of one of `Session.Accounts`.

- [ ] **Step 1: Write the failing tests** with plain fake objects
  - `Read`: one email; open email; nothing selected, two emails, a meeting request, and the user's own email all give `null`; an Exchange sender gives the SMTP address; a `Body` that throws gives an empty body and keeps the sender.
  - `Run(null)`: `tell` gets `בחר מייל אחד שקיבלת`, nothing opens.
  - `Run`, one number: opens the exact link at once, does not ask, does not remember.
  - `Run`, two numbers: asks with both and the remembered number; the answer is opened and remembered.
  - `Run`, no number: asks with an empty list; cancel (`null`) opens nothing and remembers nothing.
  - `Run`, a number only in the quoted part: asks with an empty list.
- [ ] **Step 2:** Run `dotnet test`. Expected: the new tests FAIL.
- [ ] **Step 3:** Implement, and connect the button to it. The window opens over the Outlook window that was clicked. `numbers.txt` is in the installation folder.
- [ ] **Step 4:** Run `dotnet test`. Expected: PASS. Commit.

### Task 5: Setup windows and instructions

**Files:** Modify `Program.cs`, `Installation.cs`. Create `SetupForm.cs`, `README.md` (Hebrew), `LICENSE` (MIT), `docs/manual-test.md`. Tests for the setup's decisions.

**Interfaces, produces:** `static string SetupFlow.Next(bool outlookInstalled, bool outlookRunning, bool installed)`, one of `NoOutlook`, `CloseOutlook`, `OfferInstall`, `OfferUpdateOrRemove`.

- [ ] **Step 1: Write the failing tests:** no classic Outlook gives `NoOutlook`; Outlook running gives `CloseOutlook`, installed or not; otherwise by `installed`. `/install` with Outlook running changes nothing and exits with 2. `Install` keeps an existing `numbers.txt`; `Remove` deletes it.
- [ ] **Step 2:** Run `dotnet test`. Expected: the new tests FAIL.
- [ ] **Step 3:** Implement. `SetupForm` is one window for all four states, with `Credit.CreateLabel` at the bottom. Texts: `לא נמצא אאוטלוק קלאסי במחשב הזה`, `סגור את אאוטלוק ונסה שוב`, `להתקין את הכפתור "ענה בוואטסאפ"?`, `הכפתור כבר מותקן. לעדכן או להסיר?`, `ההסרה תמחק גם את המספרים שנשמרו`, `הותקן. פתח את אאוטלוק וחפש את הכפתור בלשונית "בית"`. Classic Outlook is found through `App Paths\OUTLOOK.EXE` in the registry; a running one is the process `OUTLOOK`.
- [ ] **Step 4:** Run `dotnet test`. Expected: PASS.
- [ ] **Step 5:** README: what it does, installing, removing, privacy, limits, the IT command. Commit.
- [ ] **Step 6: Eitan runs `docs/manual-test.md`** in his Outlook: update over the trial version; an email with one number, with two, with none; a reply with a quoted signature; an open email window; two emails selected; a sent email; remove, and the button is gone after Outlook restarts.

## Final checks

- [ ] `dotnet test`: 0 failed.
- [ ] No match in `src/` for `HttpClient`, `WebClient`, `WebRequest`, `Socket`. `Process.Start` appears once in the add-in. `soulitek` appears only in `Credit.cs` and as the tooltip in `Ribbon.xml`.
- [ ] One fresh review of the whole branch.
