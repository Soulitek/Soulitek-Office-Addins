Option Explicit

' The results window. It belongs to one document, and every button acts only on that document.
' Rows are used again and never removed, because removing a control during its own click can crash Word.

Private Const VERSION As String = "1.0"
Private Const WEBSITE As String = "https://soulitek.co.il"
Private Const SIDE As Single = 12

Private WithEvents mWord As Word.Application
Private WithEvents mRecheck As MSForms.CommandButton
Private WithEvents mCredit As MSForms.Label
Private mDoc As Document
Private mStatus As MSForms.Label
Private mHint As MSForms.Label
Private mMessage As MSForms.Label
Private mSummary As MSForms.Label
Private mNotChecked As MSForms.Label
Private mResults As MSForms.Frame
Private mRows As Collection
Private mRowsUsed As Long
Private mNextTop As Single
Private mAsking As ResultRow

Public Sub StartCheck(doc As Document)
    Dim lowest As Single
    Set mDoc = doc
    Set mWord = doc.Application
    RunChecks
    Me.Left = doc.ActiveWindow.Left + 24
    ' Below the ribbon, but higher on a small screen, so that the bottom is not cut off.
    lowest = doc.ActiveWindow.Height - Me.Height - 8
    If lowest > 170 Then lowest = 170
    If lowest < 0 Then lowest = 0
    Me.Top = doc.ActiveWindow.Top + lowest
    Me.Show vbModeless
    Me.Repaint ' otherwise the rows appear one by one while Word is busy with a new document
End Sub

Public Sub ShowNoDocument()
    mRecheck.Visible = False
    mHint.Visible = False
    mResults.Visible = False
    mNotChecked.Visible = False
    Say "אין מסמך פתוח, או שהמסמך פתוח בתצוגה מוגנת. פתח מסמך, ובתצוגה מוגנת לחץ על 'הפוך עריכה לזמינה'. אחר כך לחץ שוב על הכפתור 'בדיקה לפני שליחה'."
    Me.Show vbModeless
End Sub

' Called by the row whose button was pressed.
Public Sub OnRowClick(row As ResultRow)
    Dim isAnswer As Boolean
    isAnswer = row Is mAsking
    StopAsking
    If Not row.Item Is Nothing Then
        ShowFinding row.Item
    ElseIf isAnswer Then
        RunFix row.Action
    Else
        Set mAsking = row
        row.Ask True
        If row.Action = "נקה פרטים" Then Say "שים לב: אחרי השמירה יימחקו גם שמות הכותבים מכל ההערות והשינויים, ואי אפשר לשחזר אותם. Word ימשיך למחוק שמות בכל שמירה של הקובץ הזה."
    End If
End Sub

Private Sub UserForm_Initialize()
    Dim title As MSForms.Label, inner As Single
    inner = Me.InsideWidth - 2 * SIDE
    Me.Caption = "בדיקה לפני שליחה"
    Me.BackColor = vbWhite
    Set mRows = New Collection
    Set title = AddLabel(SIDE, 10, inner, 22)
    title.Caption = "בדיקה לפני שליחה"
    title.Font.Size = 14
    title.Font.Bold = True
    Set mRecheck = Me.Controls.Add("Forms.CommandButton.1")
    mRecheck.Caption = "בדוק שוב"
    mRecheck.Font.Name = "Segoe UI"
    mRecheck.Font.Size = 10
    mRecheck.Move SIDE, 36, 76, 24
    Set mStatus = AddLabel(SIDE + 84, 34, inner - 84, 15)
    Set mHint = AddLabel(SIDE + 84, 50, inner - 84, 14)
    mHint.Font.Size = 9
    mHint.ForeColor = RGB(96, 96, 96)
    Set mMessage = AddLabel(SIDE, 70, inner, 44)
    mMessage.BackStyle = fmBackStyleOpaque
    mMessage.BackColor = RGB(255, 244, 206)
    Set mSummary = AddLabel(SIDE, 72, inner, 14)
    mSummary.Font.Size = 9
    Set mResults = Me.Controls.Add("Forms.Frame.1")
    mResults.Caption = ""
    mResults.BackColor = vbWhite
    mResults.SpecialEffect = fmSpecialEffectFlat
    mResults.KeepScrollBarsVisible = fmScrollBarsNone
    mResults.Left = SIDE
    mResults.Width = inner
    Set mNotChecked = AddLabel(SIDE, Me.InsideHeight - 36, inner, 14)
    mNotChecked.Caption = "לא נבדקו: תמונות, תרשימים וקבצים מוטמעים. גרסה " & VERSION
    mNotChecked.Font.Size = 9
    mNotChecked.ForeColor = RGB(96, 96, 96)
    Set mCredit = AddLabel(SIDE + inner - 150, Me.InsideHeight - 20, 150, 14)
    mCredit.Caption = "נבנה באהבה על ידי Soulitek.co.il"
    mCredit.Font.Size = 9
    mCredit.Font.Underline = True
    mCredit.ForeColor = RGB(0, 90, 180)
    mCredit.ControlTipText = WEBSITE
    Say ""
End Sub

Private Function AddLabel(x As Single, y As Single, w As Single, h As Single) As MSForms.Label
    Set AddLabel = Me.Controls.Add("Forms.Label.1")
    AddLabel.Move x, y, w, h
    AddLabel.Font.Name = "Segoe UI"
    AddLabel.Font.Size = 10
    AddLabel.TextAlign = fmTextAlignRight
    AddLabel.BackStyle = fmBackStyleTransparent
End Function

' Shows a message above the results. An empty text removes it.
Private Sub Say(text As String)
    mMessage.Caption = text
    mMessage.Visible = Len(text) > 0
    Arrange
End Sub

' Gives the results all the space that is left.
Private Sub Arrange()
    Dim top As Single, height As Single
    top = IIf(mMessage.Visible, 120, 72)
    height = Me.InsideHeight - 42 - top
    ' In a long list the next checks are below the edge, so all the numbers are also shown above it.
    mSummary.Visible = mNextTop > height
    If mSummary.Visible Then
        mSummary.Top = top
        top = top + 20
        height = height - 20
    End If
    mResults.Top = top
    mResults.Height = height
    mResults.ScrollHeight = mNextTop
    mResults.ScrollBars = IIf(mNextTop > height, fmScrollBarsVertical, fmScrollBarsNone)
End Sub

Private Sub RunChecks()
    Dim name As String, author As CheckResult, names As String, item As Finding, leaving As Boolean
    StopAsking
    On Error Resume Next ' a document that was closed has no name; its checks fail and say so
    name = mDoc.Name
    leaving = mDoc.RemovePersonalInformation
    On Error GoTo 0
    ' The mark in front keeps the line right to left when the file name is in English.
    mStatus.Caption = ChrW$(&H200F) & name
    mStatus.ControlTipText = name ' a long name does not fit
    mHint.Caption = "נבדק ב-" & Format$(Now, "hh:nn") & ". שינית משהו מאז? בדוק שוב."
    mRowsUsed = 0
    mNextTop = 4
    mSummary.Caption = ""
    mResults.ScrollTop = 0
    DrawCheck "הערות", Reader.ReadComments(mDoc), "מחק את כולן"
    DrawCheck "שינויים שלא אושרו", Reader.ReadChanges(mDoc), "אשר את כולם"
    DrawCheck "טקסט שלא מולא", Reader.ReadUnfilled(mDoc), ""
    Set author = Reader.ReadAuthor(mDoc)
    For Each item In author.Findings
        names = names & IIf(Len(names) > 0, ", ", "") & item.Text
    Next item
    DrawHeading "פרטי מחבר", author, names, IIf(leaving, "", "נקה פרטים")
    If leaving And author.Count > 0 Then DrawRow "הפרטים יוסרו כשתשמור את המסמך."
    HideUnusedRows
    Arrange
End Sub

Private Sub DrawCheck(name As String, result As CheckResult, fixName As String)
    Dim item As Finding
    DrawHeading name, result, CStr(result.Count), fixName
    If Len(mSummary.Caption) > 0 Then mSummary.Caption = mSummary.Caption & " | "
    mSummary.Caption = mSummary.Caption & name & ": " & IIf(result.Failed, "נכשל", IIf(result.Count = 0, "אין", result.Count))
    If result.Failed Then Exit Sub
    For Each item In result.Findings
        DrawRow item.Text, "הצג", item
    Next item
    If result.Count > result.Findings.Count Then DrawRow "ועוד " & result.Count - result.Findings.Count
    mNextTop = mNextTop + 6
End Sub

Private Sub DrawHeading(name As String, result As CheckResult, found As String, fixName As String)
    If result.Failed Then
        AddRow name & ": הבדיקה נכשלה. נסה שוב.", 4, True, "", Nothing
    ElseIf result.Count = 0 Then
        AddRow name & ": אין", 4, True, "", Nothing
    Else
        AddRow name & ": " & found, 4, True, fixName, Nothing
    End If
End Sub

Private Sub DrawRow(text As String, Optional buttonText As String, Optional item As Finding)
    AddRow text, 16, False, buttonText, item
End Sub

Private Sub AddRow(text As String, indent As Single, bold As Boolean, buttonText As String, item As Finding)
    Dim row As ResultRow
    mRowsUsed = mRowsUsed + 1
    If mRowsUsed > mRows.Count Then
        Set row = New ResultRow
        row.CreateIn mResults, mResults.InsideWidth - 14 ' room for the scroll bar
        mRows.Add row
    End If
    mNextTop = mRows(mRowsUsed).Draw(mNextTop, text, indent, bold, buttonText, item)
End Sub

Private Sub HideUnusedRows()
    Dim i As Long
    For i = mRowsUsed + 1 To mRows.Count
        mRows(i).Hide
    Next i
End Sub

Private Sub StopAsking()
    If Not mAsking Is Nothing Then mAsking.Ask False
    Set mAsking = Nothing
    Say ""
End Sub

Private Sub RunFix(fixName As String)
    On Error GoTo Failed
    Select Case fixName
        Case "מחק את כולן": Fixes.DeleteComments mDoc
        Case "אשר את כולם": Fixes.AcceptChanges mDoc
        Case "נקה פרטים": Fixes.ClearNames mDoc
    End Select
    RunChecks
    Exit Sub
Failed:
    RunChecks
    Say "לא הצלחתי לשנות את המסמך. ייתכן שהוא מוגן או פתוח לקריאה בלבד."
End Sub

Private Sub ShowFinding(item As Finding)
    Dim place As Range, view As View, wasSaved As Boolean
    Set place = Reader.PlaceOf(item)
    If place Is Nothing And Not item.Source Is Nothing Then
        RunChecks
        Say "המסמך השתנה, אז בדקתי אותו שוב. בחר מהרשימה המעודכנת."
        Exit Sub
    End If
    On Error GoTo NotShown
    mDoc.Activate
    Set view = mDoc.ActiveWindow.View
    wasSaved = mDoc.Saved
    If place.StoryType >= wdEvenPagesHeaderStory And place.StoryType <= wdFirstPageFooterStory Then
        ' A direct jump to a header changes the user's view to draft. Opening the header first keeps the view.
        ' A header that is switched off is not on any page, and only the draft view can show it.
        mDoc.Range(0, 0).Select
        If IsSwitchedOff(place) Then
            Say "הטקסט הזה נמצא בכותרת שלא מופיעה כרגע במסמך. Word פתח אותה בחלונית נפרדת."
        ElseIf view.Type = wdPrintView Then
            view.SeekView = wdSeekCurrentPageHeader
        End If
    End If
    place.Select
    If wasSaved Then mDoc.Saved = True ' a jump to a header marks the document as changed
    If place.Font.Hidden And Not view.ShowAll And Not view.ShowHiddenText Then
        Say "הטקסט הזה מוסתר. כדי לראות אותו, לחץ על הסימן " & ChrW$(182) & " בלשונית 'בית'."
    End If
    Exit Sub
NotShown:
    Say "לא הצלחתי להציג את המקום הזה במסמך."
End Sub

' A header for the first page or for even pages stays in the file when its option is turned off.
Private Function IsSwitchedOff(place As Range) As Boolean
    Select Case place.StoryType
        Case wdFirstPageHeaderStory, wdFirstPageFooterStory
            IsSwitchedOff = Not place.Sections(1).PageSetup.DifferentFirstPageHeaderFooter
        Case wdEvenPagesHeaderStory, wdEvenPagesFooterStory
            IsSwitchedOff = Not place.Sections(1).PageSetup.OddAndEvenPagesHeaderFooter
    End Select
End Function

Private Sub mRecheck_Click()
    RunChecks
End Sub

' The only place that opens anything outside Word, and only when the user presses it.
Private Sub mCredit_Click()
    On Error GoTo Failed
    ThisDocument.FollowHyperlink WEBSITE
    Exit Sub
Failed:
    Say "לא הצלחתי לפתוח את הדפדפן. הכתובת היא " & WEBSITE
End Sub

Private Sub mWord_DocumentBeforeClose(ByVal Doc As Document, Cancel As Boolean)
    If Doc Is mDoc Then Unload Me
End Sub
