# Everything into One PDF Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A button in classic Outlook that turns the photos and PDF files of one email into one tidy PDF.

**Architecture:** Two libraries. `AllToOnePdf.dll` is what Outlook loads: the button, reading the email, the window. `PdfMaker.dll` opens photos and PDF files and builds the result with PDFsharp. It runs in an application domain of its own ("the closed area"), so PDFsharp's files and settings never meet other add-ins. A setup program carries all the files inside.

**Tech Stack:** C# on .NET Framework 4.8, Windows Forms for the window, WPF imaging (Windows' own photo decoder), PDFsharp 6.2.4, xUnit for tests.

**Spec:** `outlook-pdf/docs/superpowers/specs/2026-12-22-all-to-one-pdf-design.md`

## Global Constraints

- Work only in `outlook-pdf/`. Never edit `outlook/` or `word/`. The front `README.md` changes only in the last task.
- PDFsharp is exactly `[6.2.4]`. 6.5.0 and later is AGPL. A test checks the version.
- No other package in anything that is installed. `AllToOnePdf.dll` itself uses no package.
- No network requests, no log. The email and its attachments are only read.
- No exception may leave a method that Outlook calls or the top of a background thread: either would close Outlook. Show `משהו השתבש, נסה שוב`.
- The add-in starts no program from Outlook, except the credit link on the user's click.
- Text for the user is Hebrew, right to left. Credit: `נבנה באהבה על ידי Soulitek.co.il`, link `https://soulitek.co.il`.
- Tests never start Outlook, connect to it or read real email. Samples are made by the tests and hold no real document or name.
- Do not install from the Claude app. Do not push or publish.
- Photos: long side 2,200 pixels, JPG quality 80, A4, margin 20 points. Logo: inside the text and short side under 400 pixels.

## Results of the trials (done on 2026-12-22, before this plan)

| Question | Answer |
|---|---|
| Does PDFsharp load in a closed area, from a program with no settings file? | Yes. The add-in must answer `AssemblyResolve` for `PdfMaker`, or the cast fails with "Unable to cast transparent proxy". |
| Which files are needed? | Ten beside `PdfMaker.dll` and its `.config`. `PdfSharp.BarCodes`, `Charting`, `Quality`, `Snippets`, `Cryptography`, `WPFonts` and two Microsoft files are not. |
| Who turns a HEIC photo? | Windows' decoder already does, by the container's `irot`, and then reports direction 1. The phone's EXIF value is ignored. So a HEIC photo is never turned by the add-in itself. |
| What happens with a HEIC photo without its codec? | The decoder throws. A sample whose codec name is changed inside the file gives the same path on any computer. |

## Review Focus

1. A PDF whose filled fields have no drawn text (the file asks the viewer to draw it): refused as a form, never joined empty. Test in Task 3.
2. A PDF that is only a cover for files inside it (portfolio), or a form that shows "Please wait" outside Adobe: refused, not joined as one cover page. Test in Task 3.
3. A photo or PDF that was cut in the middle: refused or visibly cut in the thumbnail, never a silent blank page. Tests in Tasks 2 and 3.
4. The user closes the window while files are still being read: nothing is saved, no error, temporary files go away. Test in Task 6.
5. The sender's name has characters that are not allowed in a file name, or hidden direction marks: a valid, readable file name. Test in Task 4.

## Files

| File | Responsibility |
|---|---|
| `src/PdfMaker/Maker.cs` | The only door to the closed area: simple types in and out, no exception of PDFsharp leaves |
| `src/PdfMaker/FileKind.cs` | Photo, PDF or other, by the first bytes |
| `src/PdfMaker/Photo.cs` | Opening, turning, reducing, writing as JPG |
| `src/PdfMaker/PdfFile.cs` | Checking a PDF, drawing forms and marks into the page |
| `src/AllToOnePdf/Connect.cs`, `Ribbon.xml`, `Button.png`, `OfficeInterfaces.cs` | What Outlook loads |
| `src/AllToOnePdf/SelectedMail.cs` | Reading the selected email and saving its attachments |
| `src/AllToOnePdf/WorkFolder.cs` | The temporary folder and its deletion |
| `src/AllToOnePdf/ResultFile.cs` | File name, Downloads, never replacing, showing it in the folder |
| `src/AllToOnePdf/ClosedArea.cs` | Opening and closing the closed area |
| `src/AllToOnePdf/PdfWindow.cs`, `FileRow.cs`, `Credit.cs` | The window |
| `src/Setup/` | Install, update, remove. Same behaviour as `outlook/src/Setup/` |
| `tests/AllToOnePdf.Tests/` | One test file per source file, plus `Samples.cs` and `samples/*.heic` |

---

### Task 1: Projects, file kinds and the closed area

**Files:** Create `Directory.Build.props` (as in `outlook/`), `Directory.Build.targets` (drops the unneeded library files from every output), `AllToOnePdf.sln`, the four projects, `FileKind.cs`, `Maker.cs`, `ClosedArea.cs`.

**Interfaces, produces:**
- `enum Kind { Other, Photo, Heic, Pdf }`, `static Kind FileKind.Of(string path)`
- `enum Problem { None, NotSupported, Damaged, CannotOpenHeic, Password, Form, Portfolio, TooLarge }`
- `[Serializable] class FileReport { Problem Problem; bool IsPdf; int Pages; int ShortSide; byte[] Thumbnail; bool Signed; bool HasComments }`
- `class Maker : MarshalByRefObject`: `FileReport Look(string path)`, `void Begin()`, `Problem Add(string path, int quarterTurns)`, `void Save(string path)`
- `class ClosedArea : IDisposable { Maker Maker }`

- [ ] Tests: `FileKind` by content: JPG, PNG, HEIC brands `heic heix mif1 msf1 hevc`, `%PDF` within the first 1,024 bytes, a JPG named `.heic` is a `Photo`, empty file and text are `Other`.
- [ ] Tests: `ClosedArea` works; PDFsharp is loaded in the closed area and not in the caller's; every file it references is carried or part of .NET; PDFsharp is version `6.2.4.0`; the dropped files are not in the output.
- [ ] Implement, run `dotnet test outlook-pdf/AllToOnePdf.sln`, commit.

### Task 2: Photos

**Interfaces, produces:** `static FileReport Photo.Look(string path, Kind kind)`, `static byte[] Photo.ToJpg(string path, Kind kind, int quarterTurns, out int width, out int height)`, both internal. Problems are thrown as `ProblemException(Problem)` inside the library.

- [ ] Tests, with a 1,200 x 900 sample that has another color in every corner: all 8 EXIF directions give the same corners; HEIC with the direction in one place, in both and in none; `quarterTurns` 1 to 3; reduced to 2,200; a small photo is not enlarged in pixels; transparent PNG becomes white; the JPG has no EXIF (made-up GPS text in the source is not in the result); CMYK or gray does not fail.
- [ ] Tests, problems: cut JPG, cut PNG, cut HEIC, HEIC with an unknown codec is `CannotOpenHeic`.
- [ ] Tests, page: one page per photo, A4, wide photo gives a wide page, 20 point margin, 20 photos of 12 megapixels do not raise memory by more than 300 MB.
- [ ] Implement with `BitmapDecoder` for size and direction, `BitmapImage.DecodePixelWidth` for the reduced photo, `JpegBitmapEncoder` for writing. Commit.

### Task 3: PDF files

**Interfaces, produces:** `static FileReport PdfFile.Look(string path)`, `static void PdfFile.AddTo(PdfDocument target, string path)`, internal.

- [ ] Tests, joining: pages in order, original sizes and `/Rotate`, inherited page settings, text still found in the result.
- [ ] Tests, problems: password to open is `Password` (RC4 and AES); restrictions without a password join well; cut and empty files are `Damaged`; portfolio is `Portfolio`; `NeedsRendering` form is `Form`; a field with a value and no drawn text, or `NeedAppearances` with a filled text field, is `Form`.
- [ ] Tests, forms: two files with the same field name keep both texts; no fields are left; a ticked box is drawn by its state; hidden fields are not drawn; a stamp is kept.
- [ ] Tests, notes: `Signed` for a filled signature field, `HasComments` for a sticky note.
- [ ] Implement. Drawing a mark into the page: wrap the page's content in `q`/`Q`, add the mark's own picture as a form object with a new name, and place it by the rule of the PDF standard (box times matrix, fitted to `/Rect`). Then remove `/Annots`. Commit.

### Task 4: Email, folders and names

**Interfaces, produces:**
- `class MailFile { string Name; string Path; bool InText; Problem Problem }`, `class MailFiles { string Sender; DateTime Date; List<MailFile> Files }`
- `static object SelectedMail.Find(dynamic window)`, `static MailFiles SelectedMail.Read(dynamic mail, string folder)`
- `class WorkFolder : IDisposable { string Path; static void DeleteLeftovers() }`, under `%TEMP%\AllToOnePdf\`
- `static string ResultFile.NameFor(string sender, DateTime date)`, `static string ResultFile.Keep(string made, string folder, string name)`, `static string ResultFile.Downloads()`, `static void ResultFile.Show(string path)`

- [ ] Tests, `SelectedMail` with stand-ins: one email, none, two, an open email window, a view without a list, a closed conversation gives the newest, a draft and a meeting are refused; attachments saved as `1`, `2`, `3`; equal and Hebrew names; an attached email is `NotSupported` without saving; a failed save is `Damaged`; inside the text only when the HTML has `cid:` with the content ID.
- [ ] Tests, `NameFor`: `דנה כהן` gives `מסמכים מדנה כהן 2026-12-22.pdf`; `Dana Cohen` gives `מסמכים מ-Dana Cohen 2026-12-22.pdf`; empty gives `מסמכים 2026-12-22.pdf`; `דנה: "כהן"/בע"מ` and direction marks are cleaned; long names are cut to 60.
- [ ] Tests, `Keep`: ` (2)`, ` (3)`, and the existing file is unchanged. `WorkFolder`: deleted on dispose, leftovers deleted, a locked file does not throw.
- [ ] Implement, commit.

### Task 5: The window

**Interfaces, produces:** `class PdfWindow : Form` with `PdfWindow(MailFiles mail, Maker maker, Func<string> temporaryPdf, Func<string, string> keep, Action<string> show, Action<string> open)`. `internal Action<Action> InBackground, OnWindow` are replaced by direct calls in tests. `internal string Result`.

- [ ] Tests: a row per photo and PDF in the order of the email, with page count; logo unticked with `כנראה לוגו`; excluded list with the exact texts of the spec; `החתימה הדיגיטלית לא תעבור`; up, down, turn; `6 עמודים` counts ticked rows; button off while reading and with no ticked row.
- [ ] Tests, making: all in, the folder is shown and the window closes; files left out, the window stays with `ה-PDF נוצר, אבל 2 קבצים לא נכנסו:` and `פתח את התיקייה`; unticked photo is not counted; a file that fails while making moves to the list and nothing is saved; a save error keeps the window; Hebrew, right to left, credit link.
- [ ] Implement, take a picture of the window with sample files and look at it, commit.

### Task 6: The button

**Files:** `Connect.cs`, `Ribbon.xml`, `Button.png`, `OfficeInterfaces.cs`.

- [ ] Tests: right tab in both windows, label `הכול ל-PDF אחד`, class ID and ProgID, picture returned; `בחר מייל אחד`; `במייל הזה אין תמונות או קובצי PDF`; an error gives `משהו השתבש, נסה שוב`; a full click with stand-ins makes a PDF through the real closed area; closing in the middle saves nothing and leaves no temporary files.
- [ ] Implement, commit.

### Task 7: Setup

**Files:** `src/Setup/*`, `licenses/`, `tests/InstallationTests.cs`, `SetupTests.cs`.

- [ ] Tests as in `outlook/tests/`, plus: every carried file is written; an update removes files of an older version; an installed copy, loaded from its folder by a separate program the way Outlook loads it, makes a PDF; the license file names every carried library.
- [ ] Implement. All files are carried inside `AllToOnePdf-Setup.exe`. Commit.

### Task 8: Whole check and documents

- [ ] Make a sample PDF from made-up photos and PDF files, turn its pages into pictures, look at every page.
- [ ] Run the photo tests in a 32-bit process.
- [ ] Hebrew `README.md` (what, install, remove, IT, privacy, limits), `docs/manual-test.md`, `docs/images/window.png`.
- [ ] Front `README.md`: one table row. The rule about no outside code is explained in the add-in's README.
- [ ] `dotnet test` for `outlook-pdf` and `outlook`. Fresh review of the branch. Setup file copied to `dist/`.
