# "Reply on WhatsApp" button for Outlook: design

Date: 2026-12-22. Approved by Eitan in chat. Items marked **(call)** are choices made while writing this document; he has not seen them yet.

## Why

Eitan asked for an "easy life" button for Outlook: one simple action, with no AI. In Israel an email often gets its answer on WhatsApp. Today that means finding the mobile number in the signature, saving or typing it, and explaining which email it is about.

Like the Word button, it must be a one-time local installation with no tie to him: no website, server, account, update check or support address.

**Success:** a non-technical person installs it once, clicks the button on an email, and is in the right WhatsApp chat with the first line written.

**Failure, even if the code works:** it opens a chat with the wrong person without the user noticing, sends something by itself, or slows down or breaks Outlook.

## What the user sees

A button, **ענה בוואטסאפ**, on the Home tab and in the window of an email that was received.

```
Email from Dana, "הצעת מחיר"
[ענה בוואטסאפ]  ->  chat with 050-1234567 opens

   היי דנה, לגבי המייל "הצעת מחיר":
```

When there is no single clear number, a small window opens (Hebrew, right to left):

```
+--------------------------------------------+
|  ענה בוואטסאפ                              |
|  לאיזה מספר לפתוח צ'אט?                    |
|  (o) 050-1234567   דנה כהן, נייד           |
|  ( ) 052-7654321   יוסי מהמחסן             |
|  ( ) מספר אחר: [______________]            |
|                     [פתח צ'אט]  [ביטול]    |
|  נבנה באהבה על ידי Soulitek.co.il          |
+--------------------------------------------+
```

## Rules

- The button never sends anything. The user presses send in WhatsApp.
- **One number in the email:** the chat opens at once, also when another number is remembered for that sender (decided by Eitan on 2026-12-22).
- **Several numbers:** the window opens. Each number shows the line it was found in **(call)**, so the user can tell whose it is.
- **No number:** the window opens and asks for one.
- **Remembering:** a number that was picked or typed is remembered for that sender's address. Next time it is already selected in the window when the email has that number or no number, and only filled in when the email has other numbers, because one address can serve several people **(call)**. The window still opens, so a wrong number can be seen and fixed.
- **Where it looks:** only in the part the sender wrote, not in the earlier emails quoted below it.
- **Which numbers:** Israeli mobiles (05X) in any common writing, but not dates, bank accounts and ID numbers that look alike, numbers in a `wa.me` link, and foreign numbers that start with `+`. Israeli landlines are skipped, but can be typed.
- **First line:** `היי דנה, לגבי המייל "הצעת מחיר":`
  - Without the name when the sender looks like a company or an address **(call)**: `היי, לגבי המייל "הצעת מחיר":`
  - `RE:`, `FW:`, `השב:` and `הועבר:` are removed from the subject. Without a subject: `היי דנה, לגבי המייל שלך:`
- **No WhatsApp on the computer:** the chat opens in the browser through `wa.me`.
- **Credit (added by Eitan on 2026-12-22):** `נבנה באהבה על ידי Soulitek.co.il`, where `Soulitek.co.il` is a link to `https://soulitek.co.il`. It is at the bottom of the small window and in the setup window. The button's tooltip shows the same text without a link, because Office tooltips cannot hold one.
- **A closed conversation in the list:** its newest received email in that folder **(call)**.
- **An email you sent, or not exactly one email selected (call):** a short message, `בחר מייל אחד שקיבלת`.

## Installation

One file, `ReplyOnWhatsApp-Setup.exe`. It installs for the current user, without administrator rights. Running it again offers to update or remove. If Outlook is open it asks the user to close it, and never closes it itself.

For IT: `/install` and `/remove` work without windows **(call)**. From an RMM tool it must run as the logged-on user.

## Privacy and security

- The add-in makes no network requests and keeps no log.
- Typed and picked numbers are kept in one text file on the computer. Removing the add-in deletes it.
- With the WhatsApp app, the link goes straight to the app. In the browser, the number and the first line pass through WhatsApp's site.
- Only two kinds of link are ever opened: the chat link that the add-in built itself from checked digits, and the credit link when the user clicks it. Links from the email are not opened.
- The credit is only a link. The add-in does not contact the site and works the same without it.

## Limits

- Classic Outlook for Windows only. New Outlook, Mac and the web do not run this kind of add-in.
- Without a paid signature Windows may show a warning at installation. Company rules can block the add-in.
- The number comes from the email. In a fake email it is the attacker's number.
- If the only number in the email belongs to someone else ("call Yossi, 052..."), that chat opens. The user sees it before sending.
- The add-in cannot know whether a number has WhatsApp. WhatsApp itself says so.
- It can be tested here only on 64-bit Outlook, version 16.0.20625.

## Approaches

| Approach | Trade-off |
|---|---|
| **Small add-in installed per user (picked)** | Local, no administrator rights. Needs an installer and works only in classic Outlook. |
| Macro, like the Word button | Outlook has one macro file per user, so installing would replace the user's own macros. Microsoft says it is not meant for distribution. |
| Web add-in | Also works in new Outlook, but loads from a website every time. Rejected by Eitan: everything must be local. |

## How it is built (call)

C# on .NET Framework 4.8, which is part of Windows 10 and 11, so the user installs nothing else. Built with the `dotnet` command, without Visual Studio. Finding numbers and writing the first line are plain functions that are tested without Outlook.

## Not in version 1

Sending by itself, attaching files, several emails at once, reading Outlook contacts, English interface, digital signature, automatic updates, new Outlook.

## Publishing

Separate approval, as with the Word add-in.
