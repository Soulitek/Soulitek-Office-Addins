Option Explicit

' Presses the real buttons of the window, and reads what it shows.

Private Function Shown() As String
    Dim item As Object
    For Each item In CheckForm.Controls
        If TypeName(item) = "Label" Then If item.Visible Then Shown = Shown & item.Caption & vbLf
    Next item
End Function

Private Sub ExpectShown(text As String)
    Testing.Expect InStr(Shown(), text) > 0, True, "'" & text & "' in the window:" & vbLf & Shown()
End Sub

Private Function ButtonWith(caption As String, Optional number As Long = 1) As Object
    Dim item As Object, seen As Long
    For Each item In CheckForm.Controls
        If TypeName(item) = "CommandButton" Then
            If item.Visible And item.Caption = caption Then seen = seen + 1
            If seen = number Then Set ButtonWith = item: Exit Function
        End If
    Next item
End Function

Private Sub Press(caption As String, Optional number As Long = 1)
    Testing.Expect ButtonWith(caption, number) Is Nothing, False, "no button '" & caption & "' " & number
    ButtonWith(caption, number).Value = True
End Sub

Private Function OpenAndCheck(fileName As String) As Document
    Set OpenAndCheck = Testing.OpenCopy(fileName)
    Main.OnCheckClick Nothing
End Function

Public Sub ShowsAllFourChecks()
    Dim doc As Document
    Set doc = OpenAndCheck("dirty.docx")
    ExpectShown doc.Name & vbLf
    ExpectShown "הערות: 2" & vbLf
    ExpectShown "לבדוק מול דנה לפני שליחה" & vbLf
    ExpectShown "שינויים שלא אושרו: 3" & vbLf
    ExpectShown "טקסט שלא מולא: 2" & vbLf
    ExpectShown "פרטי מחבר: ישראל ישראלי" & vbLf
    ExpectShown "לא נבדקו: תמונות, תרשימים וקבצים מוטמעים."
End Sub

Public Sub ShowsAllFourChecksWhenClean()
    Dim doc As Document
    Set doc = OpenAndCheck("clean.docx")
    ExpectShown "הערות: אין" & vbLf
    ExpectShown "שינויים שלא אושרו: אין" & vbLf
    ExpectShown "טקסט שלא מולא: אין" & vbLf
    ExpectShown "פרטי מחבר: אין" & vbLf
    Testing.Expect ButtonWith("הצג") Is Nothing And ButtonWith("מחק את כולן") Is Nothing, True, "no buttons without findings"
    Testing.Expect doc.Saved, True, "not marked as changed"
End Sub

Public Sub LongTextKeepsItsBeginning()
    Dim doc As Document, text As String, item As Object, found As Boolean
    text = "ההתחלה של ההערה הארוכה " & Replace(String$(100, "-"), "-", "עוד מילים ")
    Set doc = Testing.NewDocument("text")
    doc.Comments.Add doc.Content, text
    Main.OnCheckClick Nothing
    For Each item In CheckForm.Controls
        If TypeName(item) = "Label" Then
            If Left$(item.Caption, 23) = Left$(text, 23) Then
                found = True
                Testing.Expect Right$(item.Caption, 3), "...", "end"
                Testing.Expect Len(item.Caption) > 60 And Len(item.Caption) < 300, True, "length " & Len(item.Caption)
                Testing.Expect item.Height < 60, True, "height " & item.Height
            End If
        End If
    Next item
    Testing.Expect found, True, "the beginning is shown"
End Sub

Public Sub SaysHowManyMore()
    Dim doc As Document
    Set doc = Testing.NewDocument(Replace(String$(25, "-"), "-", "XXX "))
    Main.OnCheckClick Nothing
    ExpectShown "טקסט שלא מולא: 25" & vbLf
    ExpectShown "ועוד 5" & vbLf
End Sub

Public Sub AFixNeedsTwoClicks()
    Dim doc As Document
    Set doc = OpenAndCheck("dirty.docx")
    Press "מחק את כולן"
    Testing.Expect doc.Comments.Count, 2, "comments after one click"
    Press "בטוח? לחץ שוב"
    Testing.Expect doc.Comments.Count, 0, "comments after two clicks"
    ExpectShown "הערות: אין" & vbLf
    Press "אשר את כולם"
    Testing.Expect doc.Revisions.Count, 3, "changes after one click"
    Press "בטוח? לחץ שוב"
    ExpectShown "שינויים שלא אושרו: אין" & vbLf
End Sub

Public Sub AnotherButtonCancelsTheQuestion()
    Dim doc As Document
    Set doc = OpenAndCheck("dirty.docx")
    Press "מחק את כולן"
    Press "הצג"
    Testing.Expect ButtonWith("בטוח? לחץ שוב") Is Nothing, True, "question after another button"
    Press "מחק את כולן"
    Press "אשר את כולם"
    Press "בטוח? לחץ שוב"
    Testing.Expect doc.Comments.Count, 2, "comments"
    ExpectShown "שינויים שלא אושרו: אין" & vbLf
End Sub

Public Sub WarnsBeforeClearingNames()
    Dim doc As Document
    Set doc = OpenAndCheck("dirty.docx")
    Press "נקה פרטים"
    ExpectShown "אי אפשר לשחזר אותם"
    Testing.Expect doc.RemovePersonalInformation, False, "setting after one click"
    Press "בטוח? לחץ שוב"
    ExpectShown "הפרטים יוסרו כשתשמור את המסמך"
    Testing.Expect ButtonWith("נקה פרטים") Is Nothing, True, "nothing more to clear"
    doc.Save
    Press "בדוק שוב"
    ExpectShown "פרטי מחבר: אין" & vbLf
End Sub

Public Sub ShowSelectsTheRightText()
    Dim doc As Document, other As Document
    Set doc = OpenAndCheck("dirty.docx")
    Set other = Testing.NewDocument("another document")
    other.Activate
    Press "הצג", 1
    Testing.Expect ActiveDocument.Name, doc.Name, "document in front"
    Testing.Expect Selection.Text, "המחיר כולל התקנה.", "comment"
    Press "הצג", 3
    Testing.Expect Selection.Text, "עד 30 יום", "change"
    Press "הצג", 6
    Testing.Expect Selection.Text, "[שם הלקוח]", "unfilled text"
    Press "הצג", 7
    Testing.Expect Selection.Text & Selection.StoryType, "XXX" & wdPrimaryHeaderStory, "unfilled text in the header"
    Testing.Expect doc.Saved, True, "a jump does not mark the document as changed"
End Sub

Public Sub ChecksAgainWhenThePlaceIsGone()
    Dim doc As Document
    Set doc = OpenAndCheck("dirty.docx")
    doc.Comments(1).Delete
    Press "הצג", 1
    ExpectShown "המסמך השתנה"
    ExpectShown "הערות: 1" & vbLf
End Sub

Public Sub ShowKeepsTheViewForHeaders()
    Dim doc As Document, i As Long
    Set doc = Testing.NewDocument("text")
    With doc.Sections(1)
        .PageSetup.DifferentFirstPageHeaderFooter = True
        .Headers(wdHeaderFooterFirstPage).Range.Text = "TODO"
        .Footers(wdHeaderFooterPrimary).Range.Text = "XXX"
        .Headers(wdHeaderFooterPrimary).Shapes.AddTextbox(1, 100, 20, 100, 40).TextFrame.TextRange.Text = "TBD"
    End With
    Main.OnCheckClick Nothing
    ExpectShown "טקסט שלא מולא: 3" & vbLf
    For i = 1 To 3
        doc.ActiveWindow.View.Type = wdPrintView
        doc.Range(0, 0).Select
        Press "הצג", i
        Testing.Expect InStr("TODO XXX TBD", Selection.Text) > 0 And Len(Selection.Text) >= 3, True, "selected '" & Selection.Text & "'"
        Testing.Expect doc.ActiveWindow.View.Type, wdPrintView, "view after " & Selection.Text
    Next i
End Sub

Public Sub ShowsAHeaderThatIsSwitchedOff()
    Dim doc As Document
    Set doc = Testing.NewDocument("text")
    doc.Sections(1).PageSetup.DifferentFirstPageHeaderFooter = True
    doc.Sections(1).Headers(wdHeaderFooterFirstPage).Range.Text = "TBD"
    doc.Sections(1).PageSetup.DifferentFirstPageHeaderFooter = False
    doc.Sections(1).Headers(wdHeaderFooterPrimary).Shapes.AddTextbox(1, 100, 20, 100, 40).TextFrame.TextRange.Text = "XXX"
    Main.OnCheckClick Nothing
    Press "הצג", 1 ' from a text box in a header
    Testing.Expect Selection.Text, "XXX", "selected"
    Press "הצג", 2
    Testing.Expect Selection.Text & Selection.StoryType, "TBD" & wdFirstPageHeaderStory, "selected"
    ExpectShown "בכותרת שלא מופיעה כרגע במסמך"
End Sub

Public Sub SaysWhenThePlaceCannotBeShown()
    Dim row As New ResultRow
    OpenAndCheck "clean.docx"
    Set row.Item = New Finding
    CheckForm.OnRowClick row
    ExpectShown "לא הצלחתי להציג את המקום הזה במסמך"
End Sub

Public Sub SaysWhenTheTextIsHidden()
    Dim doc As Document
    Set doc = Testing.NewDocument("text TBD")
    doc.Range(5, 8).Font.Hidden = True
    doc.ActiveWindow.View.ShowAll = False
    doc.ActiveWindow.View.ShowHiddenText = False
    Main.OnCheckClick Nothing
    Press "הצג"
    ExpectShown "הטקסט הזה מוסתר"
End Sub

Public Sub SaysWhenTheDocumentIsProtected()
    Dim doc As Document
    Set doc = Testing.OpenCopy("dirty.docx")
    doc.Protect wdAllowOnlyReading
    Main.OnCheckClick Nothing
    Press "מחק את כולן"
    Press "בטוח? לחץ שוב"
    ExpectShown "לא הצלחתי לשנות את המסמך"
    ExpectShown "הערות: 2" & vbLf
End Sub

Public Sub EveryButtonActsOnTheDocumentOfTheWindow()
    Dim first As Document, second As Document
    Set first = OpenAndCheck("dirty.docx")
    Set second = Testing.OpenCopy("dirty.docx")
    second.Activate
    Press "בדוק שוב"
    ExpectShown first.Name
    Press "מחק את כולן"
    Press "בטוח? לחץ שוב"
    Testing.Expect first.Comments.Count & second.Comments.Count, "02", "comments of both documents"
End Sub

Public Sub TheRibbonButtonMovesToTheDocumentInFront()
    Dim first As Document, second As Document
    Set first = OpenAndCheck("dirty.docx")
    Set second = OpenAndCheck("dirty.docx")
    ExpectShown second.Name
    Testing.Expect UserForms.Count, 1, "windows"
    Press "מחק את כולן"
    Press "בטוח? לחץ שוב"
    Testing.Expect first.Comments.Count & second.Comments.Count, "20", "comments of both documents"
End Sub

Public Sub ClosingTheDocumentClosesTheWindow()
    Dim first As Document, second As Document
    Set first = OpenAndCheck("dirty.docx")
    Set second = Testing.OpenCopy("clean.docx")
    second.Close wdDoNotSaveChanges
    Testing.Expect UserForms.Count, 1, "windows after closing another document"
    first.Close wdDoNotSaveChanges
    Testing.Expect UserForms.Count, 0, "windows after closing the document"
End Sub

Public Sub SaysWhenNoDocumentIsOpen()
    Testing.Expect Documents.Count, 0, "open documents"
    Main.OnCheckClick Nothing
    ExpectShown "אין מסמך פתוח"
    Testing.Expect InStr(Shown(), "הערות") + InStr(Shown(), "נבדק"), 0, "nothing looks checked"
End Sub

Public Sub SaysWhenTheDocumentIsInProtectedView()
    Dim behind As Document, isProtected As Boolean
    Set behind = Testing.OpenCopy("dirty.docx")
    Application.ProtectedViewWindows.Open(Testing.Fixtures & "/clean.docx").Activate
    isProtected = Not Application.ActiveProtectedViewWindow Is Nothing
    Main.OnCheckClick Nothing
    Application.ProtectedViewWindows(1).Close
    Testing.Expect isProtected, True, "the document is in Protected View"
    ExpectShown "תצוגה מוגנת"
    Testing.Expect InStr(Shown(), "הערות"), 0, "the document behind it is not checked"
End Sub

Public Sub ShowsAllNumbersAboveALongList()
    OpenAndCheck "dirty.docx"
    Testing.Expect InStr(Shown(), " | "), 0, "a short list needs no summary"
    OpenAndCheck "ten-comments.docx"
    ExpectShown "הערות: 10 | שינויים שלא אושרו: אין | טקסט שלא מולא: אין" & vbLf
    Press "מחק את כולן"
    Press "בטוח? לחץ שוב"
    Testing.Expect InStr(Shown(), " | "), 0, "the list is short again"
End Sub

' The link itself is not pressed here, because it opens the browser.
Public Sub ShowsWhoBuiltIt()
    Dim credit As String
    credit = "נבנה באהבה על ידי Soulitek.co.il" & vbLf
    Main.OnCheckClick Nothing
    ExpectShown credit
    OpenAndCheck "ten-comments.docx"
    ExpectShown credit
End Sub

Public Sub TheWindowFitsOnASmallScreen()
    Dim doc As Document
    Set doc = Testing.OpenCopy("dirty.docx")
    doc.ActiveWindow.WindowState = wdWindowStateNormal
    doc.ActiveWindow.Top = 0
    doc.ActiveWindow.Height = 504
    Main.OnCheckClick Nothing
    Testing.Expect CheckForm.Top >= doc.ActiveWindow.Top, True, "top " & CheckForm.Top
    Testing.Expect CheckForm.Top + CheckForm.Height <= doc.ActiveWindow.Top + doc.ActiveWindow.Height, True, _
        "bottom " & CheckForm.Top + CheckForm.Height & " in a Word window of " & doc.ActiveWindow.Height
End Sub

Public Sub TheTimeDoesNotDependOnTheName()
    OpenAndCheck "dirty.docx"
    ExpectShown "נבדק ב-" & Format$(Now, "hh:nn") & ". שינית משהו מאז? בדוק שוב." & vbLf
End Sub

Public Sub EveryPressOfTheRibbonButtonOpensANewWindow()
    ' A window stays attached to the Word window it was opened over, and one document can have two of those.
    OpenAndCheck "dirty.docx"
    CheckForm.Tag = "old"
    ActiveWindow.NewWindow
    Main.OnCheckClick Nothing
    Testing.Expect CheckForm.Tag, "", "mark of the old window"
    Testing.Expect UserForms.Count, 1, "windows"
End Sub

Public Sub ADocumentWithoutAWindowIsNotAnError()
    Dim hidden As Document
    Set hidden = Documents.Add(Visible:=False)
    On Error Resume Next
    Main.OnCheckClick Nothing
    Dim number As Long, text As String
    number = Err.Number
    text = Err.Description
    hidden.Close wdDoNotSaveChanges
    On Error GoTo 0
    Testing.Expect number, 0, "error " & text
End Sub

Public Sub SaysWhenNamesCannotBeCleared()
    Dim doc As Document
    Set doc = Testing.OpenCopy("dirty.docx")
    doc.Protect wdAllowOnlyReading
    Main.OnCheckClick Nothing
    Press "נקה פרטים"
    Press "בטוח? לחץ שוב"
    Testing.Expect InStr(Shown(), "לא הצלחתי לשנות את המסמך") > 0 Xor InStr(Shown(), "הפרטים יוסרו כשתשמור") > 0, True, "one clear answer: " & Shown()
    Testing.Expect InStr(Shown(), "הפרטים יוסרו כשתשמור") > 0, doc.RemovePersonalInformation, "the answer is true"
End Sub
