Option Explicit

' One line in the window: text, and a button when there is something to do about it.

Private Const BUTTON_WIDTH As Single = 88
Private Const GAP As Single = 6

Public Action As String ' the button's caption when nothing is asked
Public Item As Finding

Private WithEvents mButton As MSForms.CommandButton
Private mLabel As MSForms.Label
Private mWidth As Single

Public Sub CreateIn(frame As MSForms.Frame, width As Single)
    mWidth = width
    Set mLabel = frame.Controls.Add("Forms.Label.1")
    mLabel.Font.Name = "Segoe UI"
    mLabel.Font.Size = 10
    mLabel.TextAlign = fmTextAlignRight
    mLabel.WordWrap = True
    Set mButton = frame.Controls.Add("Forms.CommandButton.1")
    mButton.Font.Name = "Segoe UI"
    mButton.Font.Size = 9
    mButton.Width = BUTTON_WIDTH
    mButton.Height = 21
    mButton.Left = GAP
End Sub

' Returns the top for the next row. indent is the space on the right side.
Public Function Draw(top As Single, text As String, indent As Single, bold As Boolean, buttonText As String, about As Finding) As Single
    Action = buttonText
    Set Item = about
    mLabel.Font.Bold = bold
    mLabel.Left = GAP + BUTTON_WIDTH + GAP
    mLabel.Top = top + 2
    FitText text, mWidth - mLabel.Left - indent
    mLabel.Visible = True
    mButton.Top = top
    mButton.Visible = Len(buttonText) > 0
    Ask False
    Draw = top + mLabel.Height + 7
    If mButton.Visible And Draw < top + mButton.Height + 3 Then Draw = top + mButton.Height + 3
End Function

Public Sub Hide()
    mLabel.Visible = False
    mButton.Visible = False
End Sub

Public Sub Ask(sure As Boolean)
    mButton.Caption = IIf(sure, "בטוח? לחץ שוב", Action)
    mButton.BackColor = IIf(sure, RGB(255, 200, 200), vbButtonFace)
End Sub

' Up to three lines, always with the beginning of the text.
Private Sub FitText(text As String, width As Single)
    Dim fits As Long, tooLong As Long, middle As Long
    Dim limit As Single
    limit = HeightOf("x" & vbLf & "x" & vbLf & "x", width) + 1
    If Len(text) < 1000 Then If HeightOf(text, width) <= limit Then Exit Sub
    tooLong = IIf(Len(text) < 1000, Len(text), 1000)
    Do While tooLong - fits > 1
        middle = (fits + tooLong) \ 2
        If HeightOf(RTrim$(Left$(text, middle)) & "...", width) <= limit Then fits = middle Else tooLong = middle
    Loop
    HeightOf RTrim$(Left$(text, fits)) & "...", width
End Sub

' Puts the text in the label and lets it grow.
Private Function HeightOf(text As String, width As Single) As Single
    mLabel.AutoSize = False
    mLabel.Width = width
    mLabel.Caption = text
    mLabel.AutoSize = True
    HeightOf = mLabel.Height
    mLabel.AutoSize = False
    mLabel.Width = width
End Function

Private Sub mButton_Click()
    CheckForm.OnRowClick Me
End Sub

' The second click of a double-click is not an answer to "are you sure?".
Private Sub mButton_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Cancel = True
End Sub
