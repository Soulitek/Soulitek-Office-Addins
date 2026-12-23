# התקנה לאנשי IT

כל קובצי ההתקנה עובדים אותו דבר, גם בלי חלון.

| תוסף | קובץ |
|---|---|
| בדיקה לפני שליחה, ל-Word | `CheckBeforeSending-Setup.exe` |
| ענה בוואטסאפ, ל-Outlook קלאסי | `ReplyOnWhatsApp-Setup.exe` |
| תזכורת לפגישה, ל-Outlook קלאסי | `RemindOnWhatsApp-Setup.exe` |
| הכול ל-PDF אחד, ל-Outlook קלאסי | `AllToOnePdf-Setup.exe` |

התקנה או עדכון:

```powershell
(Start-Process .\CheckBeforeSending-Setup.exe /install -Wait -PassThru).ExitCode
```

להסרה: `/remove` במקום `/install`.

| קוד | משמעות |
|---|---|
| 0 | בוצע |
| 1 | נכשל |
| 2 | Word או Outlook פתוח, ולכן שום דבר לא השתנה |
| 3 | Word או Outlook קלאסי לא מותקן במחשב |

- **RMM:** מריצים בשם המשתמש המחובר ולא בשם SYSTEM, כי ההתקנה היא למשתמש אחד.
- **איפה הקבצים:** התוספים ל-Outlook נמצאים ב-`%LOCALAPPDATA%`, כל אחד בתיקייה שלו. התוסף ל-Word הוא קובץ אחד, `%APPDATA%\Microsoft\Word\STARTUP\CheckBeforeSending.dotm`.
- **תוכנת אבטחה:** הקבצים לא חתומים, והמתקין של Word שם קובץ מאקרו בתיקיית ההפעלה של Word. יש תוכנות שחוסמות את זה, ולכן כדאי לנסות קודם במחשב אחד.
- **SHA-256** של כל קובץ מופיע ב[דף הגרסאות](https://github.com/Soulitek/Soulitek-Office-Addins/releases/latest).

[כל התוספים](../README.md)
