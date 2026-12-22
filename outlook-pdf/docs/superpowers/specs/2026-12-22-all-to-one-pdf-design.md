# "Everything into one PDF" button for Outlook: design

Date: 2026-12-22. Approved by Eitan in chat, without Word files in version 1. Eitan picked the idea and one line: a customer sent 8 photos of documents, and we get one tidy file. Everything marked **(call)** was decided while writing this document.

## Why

Customers photograph documents with a phone and send them as many separate files. The office then saves each one, turns it the right way and joins them before filing or sending on.

**Success:** the user picks an email, clicks once, checks the list, and has one PDF with every document, readable and the right way up.

**Failure, even if the code works:** a document is missing and nobody noticed, Outlook freezes or closes, or a customer's document stays behind in a temporary folder.

The fixed rules of the other buttons stay: one-time local installation per user, classic Outlook only, no AI, no network, no log, no administrator rights.

## What the user sees

A button, **הכול ל-PDF אחד**, on the Home tab and in the window of an open email. It opens a window (Hebrew, right to left):

```
+--------------------------------------------------------------+
|  הכול ל-PDF אחד                                              |
|  מייל מדנה כהן, 22.12.2026                                   |
|                                                              |
|  [v]  (תמונה)  IMG_2041.jpg                 [↑] [↓] [סובב]   |
|  [v]  (תמונה)  IMG_2042.heic                [↑] [↓] [סובב]   |
|  [v]  (PDF)    חוזה.pdf, 4 עמודים            [↑] [↓]          |
|  [ ]  (תמונה)  image001.png, כנראה לוגו      [↑] [↓] [סובב]   |
|                                                              |
|  לא ייכנסו ל-PDF:                                            |
|   -  טבלה.xlsx     רק תמונות וקובצי PDF נכנסים               |
|   -  אישור.pdf     מוגן בסיסמה                                |
|                                                              |
|  6 עמודים                          [צור PDF]  [ביטול]        |
|  נבנה באהבה על ידי Soulitek.co.il                            |
+--------------------------------------------------------------+
```

After "צור PDF" the folder opens with the new file selected.

## What goes in

- **Photos:** JPG, PNG, and iPhone photos (HEIC) when Windows on that computer can open them.
- **PDF files:** all their pages, at their original size and quality.
- **Everything else** (Word, Excel, an attached email, a ZIP) is listed under "לא ייכנסו ל-PDF" with the reason. Nothing is skipped silently.
- The type is decided by the content of the file, not by its name **(call)**. Phones sometimes give a JPG the name `.heic`.
- The order at the start is the order in the email.
- A PDF that opens without a password but forbids editing or copying does go in, and the joined file no longer has those restrictions **(call)**.

**Word files are not in version 1 (decided by Eitan).** Converting them means opening a customer's file in Word in the background: it needs Word, it is slow, and the file is opened without Word's Protected View.

### Logos

A picture starts without a tick, and says "כנראה לוגו", only when both are true **(call)**: it is shown inside the text of the email, and its short side is under 400 pixels. A photo that a phone put inside the text is larger, so it stays ticked. The picture is always in the list.

## The PDF

- One photo on an A4 page, scaled to fit with a small margin. A wide photo gets a wide page **(call)**.
- A photo is turned the right way by the information the phone saved in it. "סובב" turns it by 90 degrees more.
- A photo is reduced to 2,200 pixels on its long side, JPG quality 80 **(call)**. That is about 190 dots per inch on A4: readable text, and roughly half a megabyte to one megabyte per photo. The real size is measured with sample photos.
- A photo is always written again and never copied as it is **(call)**. So the place where it was taken, which phones save inside the photo, does not get into the PDF.
- **Filled forms:** what was typed in a form becomes part of the page and can no longer be edited **(call)**. Without this, Adobe Reader can show forms from the second file on as empty (PDFsharp issue 264).
- **Digitally signed PDF:** the pages are copied, but the digital signature is not valid in a joined file. The row says so: `החתימה הדיגיטלית לא תעבור` **(call)**.

### Name and place

- `מסמכים מדנה כהן 2026-12-22.pdf`: the sender's name and the date of the email. When the name does not start with a Hebrew letter: `מסמכים מ-Dana Cohen 2026-12-22.pdf`. Characters that Windows does not allow are removed.
- If the file exists, ` (2)` is added. An existing file is never replaced.
- **It is saved in "הורדות" (Downloads) (call).** Documents and Desktop are often synced to OneDrive, and then a customer's document would leave the computer without the user knowing. OneDrive's folder backup covers Desktop, Documents and Pictures.

## When something goes wrong

| Case | What happens |
|---|---|
| Damaged file, also one that was cut inside its last update | Under "לא ייכנסו ל-PDF": `הקובץ פגום או לא נפתח` |
| iPhone photo that Windows cannot open | `המחשב הזה לא מצליח לפתוח תמונת אייפון (HEIC). אפשר לבקש מהלקוח JPG` |
| PDF that asks for a password to open | `מוגן בסיסמה` |
| Filled form whose text cannot be copied, or a mark (typed text, drawn signature, stamp) that only Adobe Reader can draw | `טופס או סימון שאי אפשר לאחד` |
| PDF with hidden layers: joining would show them | `קובץ PDF עם שכבות מוסתרות` |
| A file that is never finished | Closing the window twice stops the work at once |
| A file fails only while the PDF is made | No PDF is created. The file moves to "לא ייכנסו ל-PDF" and the user decides whether to press again |
| Files were left out | At the end the window stays open: `ה-PDF נוצר, אבל 2 קבצים לא נכנסו:` with their names. A picture whose tick the user removed is not counted |
| No photo and no PDF in the email | `במייל הזה אין תמונות (JPG, PNG, HEIC) או קובצי PDF` |
| No email, or several, selected | `בחר מייל אחד` |
| The PDF cannot be saved | `אי אפשר לשמור את הקובץ` and the reason. The window stays open |

A closed conversation in the list means its newest received email **(call)**, as in "ענה בוואטסאפ". One email that the user sent works too **(call)**.

Every file is opened and checked when the window opens, so the user sees a problem before pressing "צור PDF".

## Privacy

- The email and its attachments are only read, never changed.
- Copies are kept in one temporary folder while the window is open. They are named 1, 2, 3, so equal or unusual attachment names cannot clash. It is deleted at the end, after an error and on cancel. If Outlook closes in the middle, the next start of Outlook deletes what was left.
- No network requests and no log. The credit link opens the browser only when it is clicked.

## Approaches

| Approach | Trade-off |
|---|---|
| **The PDF work runs inside Outlook, in a closed area of its own (recommended)** | Works wherever "ענה בוואטסאפ" works. The library's files cannot clash with other add-ins, and the area is closed after every use. A very bad file could still, in a rare case, close Outlook. |
| A separate small program that the add-in starts | A crash cannot touch Outlook. But Microsoft Defender has a rule, off by default, that stops Outlook from starting other programs, and IT managers who secure offices turn it on. There the button would not work at all. Antivirus tools also suspect Outlook starting an unsigned program. |
| Without a library: every PDF page becomes a picture | No library to carry. But the text in PDF files can no longer be searched or copied, and the files grow. |

"A closed area" is a separate .NET application domain with its own folder and settings.

## The library: an exception to the rule

"ענה בוואטסאפ" has no outside code. Joining PDF files safely needs a library, so this button has one, **PDFsharp 6.2.4**.

| Library | Result |
|---|---|
| **PDFsharp 6.2.4 (picked)** | MIT in the package and in the `LICENSE` file of tag `v6.2.4`. Opens a PDF that has restrictions but needs no password. It brings several more small files, all from Microsoft; the ones checked are MIT. |
| PDFsharp 6.5.0 and later | AGPL or a paid license. Not usable here. The version is fixed to exactly `[6.2.4]`, and a test fails if it changes. |
| PDFsharp 1.50.5147 | MIT and a single file, but from the older line of the library. Not checked further. |
| PdfPig 0.1.16 | Apache-2.0. Made mainly for reading text. How well it joins files was not found in its documentation. |

The license texts of every file that is carried go into the setup file and into the repository.

## How it is built (call)

- A new add-in in `outlook-pdf/`, with its own class ID, ProgID (`AllToOnePdf.Connect`), folder, registry keys and setup file `AllToOnePdf-Setup.exe`. Nothing in `outlook/` or `word/` changes.
- C# on .NET Framework 4.8. Two parts: the add-in (Outlook, window, no outside code) and `PdfMaker` (photos and PDF, with PDFsharp), which runs in the closed area.
- Photos are opened with Windows' own decoder, one at a time and already reduced, on a background thread. The window shows progress and can be cancelled. Outlook waits behind the window, as with any Outlook dialog, but does not freeze.
- The folder is opened through a Windows function that does not start a new program from Outlook.
- A picture is "inside the text" when the email's HTML has `cid:` with the attachment's content ID.

## What was checked in the documentation

| Subject | Result |
|---|---|
| Attachments | `SaveAsFile` saves a copy. `Type` 1 is a normal file, 5 an attached email, 6 an embedded object. ([Microsoft](https://learn.microsoft.com/office/vba/api/outlook.olattachmenttype)) |
| Picture inside the text | The email's HTML points to it with `cid:` and the attachment's content ID. ([Microsoft](https://learn.microsoft.com/office/client-developer/outlook/mapi/pidtagattachcontentid-canonical-property)) |
| Starting a program from Outlook | A Defender rule blocks it when an IT manager turns it on. ([Microsoft](https://learn.microsoft.com/defender-endpoint/attack-surface-reduction-rules-reference#block-office-communication-application-from-creating-child-processes)) |
| HEIC | The HEVC codec might not be available on all PCs. ([Microsoft](https://learn.microsoft.com/windows/win32/wic/heif-codec)) |
| Memory | JPG and PNG are decoded straight to the smaller size. Other formats are opened at full size first. ([Microsoft](https://learn.microsoft.com/dotnet/api/system.windows.media.imaging.bitmapimage.decodepixelwidth)) |
| OneDrive folder backup | Desktop, Documents and Pictures. ([Microsoft](https://learn.microsoft.com/sharepoint/redirect-known-folders)) |
| Settings for a library inside another program | The reliable way is an application domain with its own settings. ([Microsoft](https://learn.microsoft.com/dotnet/framework/configure-apps/redirect-assembly-versions)) |
| PDFsharp license | 6.2.4 is MIT, 6.5.0 is AGPL. ([6.2.4](https://github.com/empira/PDFsharp/blob/v6.2.4/LICENSE), [6.5.0](https://github.com/empira/PDFsharp/blob/v6.5.0/LICENSE)) |
| Joined forms | Fields of the second file can be empty in Adobe Reader. ([PDFsharp](https://github.com/empira/PDFsharp/issues/264)) |

## Checked first, before the rest is built

1. The closed area loads PDFsharp and its files with no settings file from Outlook.
2. An iPhone photo is turned once and not twice. HEIC files hold the direction in two places, and Microsoft does not document which one its decoder applies.
3. The text of filled forms from two files with the same field names is visible after joining.
4. A HEIC photo on a computer without the codec. This computer has it, so the case is made on purpose.

## Limits

- Classic Outlook for Windows only.
- HEIC depends on Windows extensions that may be missing. JPG always works.
- No text recognition: the PDF of a photo is a picture.
- The setup file is not signed, so Windows may show a warning.
- Only 64-bit Outlook can be tried here. 32-bit is covered by running the photo work in a 32-bit test.

## Not in version 1

Word and Excel files, cropping and straightening, text recognition, choosing another folder, several emails at once, right-click on an attachment, sending the PDF, renaming in the window, digital signature, automatic updates, new Outlook.

## Publishing

Separate approval, as with the other add-ins.
