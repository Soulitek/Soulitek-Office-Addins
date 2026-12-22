# "Meeting reminder" button for Outlook: design

Date: 2026-12-22. Approved by Eitan in chat, as a separate add-in. Items marked **(call)** are choices made while writing this document; the main ones were in the summary Eitan approved.

## Why

Customers forget meetings, and that costs a small business money. A WhatsApp reminder helps, but today the user has to find the number, open a chat and copy the date, hour and address by hand.

**Success:** the user picks a meeting, clicks once, and the customer's chat is open with a correct reminder. The user presses send.

**Failure, even if the code works:** a wrong date or hour, a chat with the wrong person, something private in the message, or the existing button "ענה בוואטסאפ" stops working.

The fixed rules of "ענה בוואטסאפ" stay: one-time local installation per user, classic Outlook only, no AI, no network, no log, nothing is sent by the button.

## What the user sees

A button, **תזכורת לפגישה**, in the calendar and in the window of an open meeting.

```
Calendar: Wednesday 10:00, "דנה 050-1234567", location "הרצל 10, רעננה"
[תזכורת לפגישה]  ->  chat with 050-1234567 opens

   היי, תזכורת לפגישה שלנו מחר, יום רביעי 23.12, ב-10:00.
   כתובת: הרצל 10, רעננה
   ניווט בוויז: https://waze.com/ul?q=%D7%94%D7%A8...
```

When the number is not clear, the existing small window opens with the title "תזכורת לפגישה".

## The message

- `היי דנה, תזכורת לפגישה שלנו מחר, יום רביעי 23.12, ב-10:00.`
- **"תזכורת" and not "מזכיר" (call):** "מזכיר" is masculine, and women use the button too.
- **Day:** `היום, יום שלישי 22.12` / `מחר, יום רביעי 23.12` / `ביום חמישי 24.12`. Saturday is `שבת`, without `יום`. The date is always there, because a customer may read "מחר" only the next day **(call)**.
- **All-day meeting:** no hour.
- **Name:** only when the meeting has exactly one other attendee and the name looks like a person's, by the same rule as in the email button. Otherwise `היי,`. A name is not guessed from the subject: "פגישה עם רואה החשבון" would become "היי רואה" **(call)**.
- **The subject and the notes are never in the message.** They can be private.

### Address and Waze

- Added only when the location looks like a street address: a word and a house number ("הרצל 10, רעננה", "10 Herzl St").
- Not added for an empty location, a web link, Teams, Zoom, Meet or Webex, a room, floor or office number ("חדר 2"), a location with a phone number, or one longer than 80 characters **(call)**. The length limit keeps the whole link short enough for Windows to open.
- The link is `https://waze.com/ul?q=<address>`, the address search from Waze's documentation. The button does not open it.
- The location goes into the message as it is written, also a floor or a gate code after the address **(call)**.

## Who gets it

Numbers are searched in the subject, the location and the notes, with the rules of the email button. Foreign numbers in the notes are skipped, because there they are almost always dial-in numbers **(call)**.

| The meeting | What happens |
|---|---|
| No other attendees, exactly one number | The chat opens at once |
| No other attendees, and the only number is in notes that hold a web link or a quoted email | The window opens. Such notes were pasted, and the number can be the user's own or a dial-in number **(call)** |
| Other attendees, any number | The window opens. Text that was sent to people can hold the user's own number **(call)** |
| Several numbers, or none | The window opens |

- **Remembering:** with exactly one other attendee, the picked or typed number is remembered for that email address, in this add-in's own file. The email button has its own file, and the two are not shared. In the meeting window the remembered number is the selected one, before numbers from the text **(call)**.
- **Not remembered:** a meeting without attendees has no address to remember by, and with several attendees it is not known whose number it is **(call)**. Writing the number in the meeting makes the next reminder one click.
- **Attendees** are the people in the meeting, including an organizer who is not the user. The user's own addresses, the user as organizer, and rooms are left out.

## When there is no chat

| Case | Message |
|---|---|
| Not exactly one meeting is selected | `בחר פגישה אחת ביומן` |
| The meeting ended, or began before today | `הפגישה הזאת כבר עברה` |
| The meeting was cancelled | `הפגישה הזאת בוטלה` |
| The whole series is selected (list view, or "open the series") | `בחר פגישה אחת מהסדרה, ולא את כל הסדרה` |

The last row is there because Outlook gives a series the date of its first meeting. A single occurrence has its own date, and that is the one used.

If the notes cannot be read, they count as empty.

## Approaches

| Approach | Trade-off |
|---|---|
| **Separate add-in (picked by Eitan)** | Keeps the README's promise, "every add-in is one button", and cannot break the existing button. Needs a second installer, and remembered numbers are not shared. |
| Same add-in and installer | One memory of numbers and one thing for Outlook to load. A mistake in the calendar part of the ribbon could hide the existing button too. |

**Names (call):** the add-in is `RemindOnWhatsApp`, like `ReplyOnWhatsApp`, and its installer is `RemindOnWhatsApp-Setup.exe`. It has its own folder, registry names and `numbers.txt`. Version 1.0.0.

**Shared code (call):** the new projects compile the existing source files for numbers, the small window, the chat link and the installer. There is no copied code and no shared file on the user's computer, so removing or updating one add-in does not touch the other. The existing add-in gets only small openings for this, and behaves exactly as before.

## What was checked in the documentation

| Subject | Result |
|---|---|
| Window of an open meeting | Ribbon ID `Microsoft.Outlook.Appointment`. Main window: `Microsoft.Outlook.Explorer`, also for the calendar. ([Microsoft](https://learn.microsoft.com/office/vba/outlook/how-to/office-fluent-ui-extensibility/implementing-the-iribbonextensibility-interface)) |
| One bad name in the ribbon | Outlook drops everything that the add-in added to that ribbon. ([Microsoft](https://learn.microsoft.com/office/vba/outlook/how-to/office-fluent-ui-extensibility/detecting-errors)) |
| Meeting | Class 26. `Start`, `End`, `AllDayEvent`, `Location`, `Body`, `Recipients`. ([Microsoft](https://learn.microsoft.com/office/vba/api/outlook.appointmentitem)) |
| Cancelled | `MeetingStatus` 5 or 7. ([Microsoft](https://learn.microsoft.com/office/vba/api/outlook.olmeetingstatus)) |
| Whole series | `RecurrenceState` 1. An occurrence is 2, a changed one is 3. ([Microsoft](https://learn.microsoft.com/office/vba/api/outlook.olrecurrencestate)) |
| Attendees | `Recipient.Type`: 0 organizer, 1 required, 2 optional, 3 room or equipment. ([Microsoft](https://learn.microsoft.com/office/vba/api/outlook.olmeetingrecipienttype)) |
| Waze | `https://waze.com/ul?q=`, with the address encoded. The app opens, or the website when there is no app. Hebrew is not mentioned. ([Waze](https://developers.google.com/waze/deeplinks)) |

**Tab names,** from Microsoft's own lists for Microsoft 365 (`outlookexplorercontrols.xlsx` and `outlookapptitemcontrols.xlsx`, [on its GitHub](https://github.com/OfficeDev/office-fluent-ui-command-identifiers)):

| Where the button is | Tab set | Tab |
|---|---|---|
| Calendar, Home | none | `TabCalendar` |
| Calendar shown as a list, Home | none | `TabCalendarTableView` |
| A meeting is selected | `TabSetAppointment` | `TabAppointment` |
| A meeting from a series is selected | `TabSetReccurringAppointment` (Microsoft's own spelling) | `TabRecurringAppointment` |
| The window of an open meeting | none | `TabAppointment` |

## Limits

- When the meeting is at the customer's place, the address in the message is the customer's own. The button cannot know that. The user deletes the two lines before sending.
- An address without a house number ("קניון רננים") gets no Waze link.
- With several attendees the button reminds one person per click, without a name.
- In someone else's calendar, a plain appointment with one number opens the chat at once, like in the user's own.
- A room that was invited as a normal attendee, and not as a room, looks like a person. The number picked for it is remembered, and is the selected one in the next meeting in that room.
- A street name that holds a word like "שער" or "מגדל" gets no Waze link, because the same words are used for gates and buildings.
- The Waze link is long and not pretty in Hebrew, because the address has to be encoded.

## Not in this version

Reminders by themselves at a set time, several meetings at once, editing the text in Outlook, asking the customer to confirm, maps other than Waze, reading Outlook contacts.
