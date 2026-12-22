Option Explicit

' All findings of a text, joined with "|".
Private Function Found(text As String) As String
    Dim item As Variant
    For Each item In Unfilled.FindUnfilled(text)
        Found = Found & IIf(Len(Found) > 0, "|", "") & item(1)
    Next item
End Function

Public Sub FindsBrackets()
    Testing.Expect Found("לכבוד [שם הלקוח]"), "[שם הלקוח]", "name"
    Testing.Expect Found("[הכנס כאן את פירוט השירותים שיינתנו ללקוח, לרבות לוחות זמנים ותנאי תשלום]"), _
        "[הכנס כאן את פירוט השירותים שיינתנו ללקוח, לרבות לוחות זמנים ותנאי תשלום]", "long instruction"
    Testing.Expect Found("סך של [●] ש""ח ועד [___] ימים"), "[●]|[___]", "blank marks"
    Testing.Expect Found("[" & String$(200, "a") & "]"), "[" & String$(200, "a") & "]", "200 characters"
End Sub

Public Sub SkipsOrdinaryBrackets()
    Testing.Expect Found("ראו [1] וגם [12]"), "", "source numbers"
    Testing.Expect Found("ציטוט [...] מקוצר, תיבה [ ]"), "", "shortened quote, tick box"
    Testing.Expect Found("לפי פקודת הנזיקין [נוסח חדש] וחוק סדר הדין הפלילי [נוסח משולב]"), "", "names of laws"
    Testing.Expect Found("[" & String$(201, "a") & "]"), "", "201 characters"
End Sub

Public Sub FindsOtherMarks()
    Testing.Expect Found("{{date}} <<name>>"), "{{date}}|<<name>>", "template marks"
    Testing.Expect Found("לכבוד «שם_לקוח»"), "«שם_לקוח»", "mail merge"
    Testing.Expect Found("TODO לבדוק, TBD, ???"), "TODO|TBD|???", "notes"
    Testing.Expect Found("lorem ipsum dolor"), "lorem ipsum", "sample text"
    Testing.Expect Found("Lorem ipsum. LOREM IPSUM"), "Lorem ipsum|LOREM IPSUM", "sample text, capitals"
End Sub

Public Sub FindsXThatStandsAlone()
    Testing.Expect Found("סכום: XXX ש""ח"), "XXX", "amount"
    Testing.Expect Found("שולם לXXX"), "XXX", "after a Hebrew letter"
    Testing.Expect Found("xxxx, XXX"), "xxxx|XXX", "small and capital"
    Testing.Expect Found("מידה XXXL, AXXX, XX, 1XXX"), "", "part of a word"
End Sub

Public Sub FindsPromptsOfEmptyFields()
    Testing.Expect Found("לחץ או הקש כאן להזנת טקסט."), "לחץ או הקש כאן להזנת טקסט", "text"
    Testing.Expect Found("לחץ או הקש כאן להזנת תאריך."), "לחץ או הקש כאן להזנת תאריך", "date"
    Testing.Expect Found("בחר פריט."), "בחר פריט.", "list"
    Testing.Expect Found("Click or tap here to enter text."), "Click or tap here to enter text", "text, English"
    Testing.Expect Found("Click or tap to enter a date."), "Click or tap to enter a date", "date, English"
    Testing.Expect Found("Choose an item."), "Choose an item.", "list, English"
End Sub

Public Sub SkipsOrdinaryText()
    Testing.Expect Found(""), "", "empty"
    Testing.Expect Found("חתימה: ________"), "", "signature line"
    Testing.Expect Found("a < b, {x}, << >, TODOS, ??"), "", "similar marks"
End Sub

Public Sub StopsAtTheEndOfALine()
    Testing.Expect Found("[one" & vbCr & "two]"), "", "paragraph"
    Testing.Expect Found("[one" & Chr$(11) & "two]"), "", "line"
    Testing.Expect Found("{{one" & vbCr & Chr$(7) & "two}}"), "", "table cell"
    Testing.Expect Found("[one" & vbCr & "[two]"), "[two]", "the next one is still found"
End Sub

Public Sub GivesThePosition()
    Testing.Expect Unfilled.FindUnfilled("abc [d]")(1)(0), 5, "position"
End Sub

Public Sub IsFastOnALongDocument()
    Dim text As String, started As Single, i As Long
    text = "שלום לכולם, זה סעיף רגיל בהסכם [ בלי סוף "
    For i = 1 To 14
        text = text & text
    Next i
    started = Timer
    Testing.Expect Found(text), "", "nothing in ordinary text"
    If Timer - started > 2 Then Testing.Expect Timer - started, "2", "seconds for " & Len(text) & " characters"
End Sub
