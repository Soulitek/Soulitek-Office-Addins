Option Explicit

' Finds text that somebody forgot to fill in. Works on plain text, without Word.
' Not found on purpose: "[1]" (source number), "[...]" (shortened quote), "____" (signature line)
' and the words in brackets in official names of Israeli laws.

Private Const MAX_INSIDE As Long = 200
Private Const LINE_ENDS As String = vbCr & vbLf & vbVerticalTab & vbFormFeed
Private mPhrases As Variant

' Each item is Array(position, text). The first character is position 1.
Public Function FindUnfilled(text As String) As Collection
    Dim at As Long, size As Long
    Set FindUnfilled = New Collection
    at = 1
    Do While at <= Len(text)
        size = LengthAt(text, at)
        If size > 0 Then
            FindUnfilled.Add Array(at, Mid$(text, at, size))
            at = at + size
        Else
            at = at + 1
        End If
    Loop
End Function

' 0 when no unfilled text starts here.
Private Function LengthAt(text As String, at As Long) As Long
    Dim size As Long
    Select Case AscW(Mid$(text, at, 1))
        Case 91 ' [
            size = LengthBetween(text, at, "[", "]")
            If size > 0 Then If Not IsBlankToFill(Mid$(text, at + 1, size - 2)) Then size = 0
        Case 123 ' {
            size = LengthBetween(text, at, "{{", "}}")
        Case 60 ' <
            size = LengthBetween(text, at, "<<", ">>")
        Case 171
            size = LengthBetween(text, at, ChrW$(171), ChrW$(187))
        Case 63 ' ?
            size = RunLength(text, at)
            If size < 3 Then size = 0
        Case 88, 120 ' X x
            If StandsAlone(text, at, 0) Then
                size = RunLength(text, at)
                If size < 3 Or Not StandsAlone(text, at, size) Then size = 0
            End If
        Case 84 ' T
            If Mid$(text, at, 4) = "TODO" Then size = 4
            If Mid$(text, at, 3) = "TBD" Then size = 3
            If Not StandsAlone(text, at, size) Then size = 0
        Case 67, 76, 108, &H5D1, &H5DC ' C L l and the Hebrew letters bet, lamed
            size = PhraseLength(text, at)
    End Select
    LengthAt = size
End Function

Private Function LengthBetween(text As String, at As Long, opening As String, closing As String) As Long
    Dim inside As String, found As Long, i As Long
    If Mid$(text, at, Len(opening)) <> opening Then Exit Function
    inside = Mid$(text, at + Len(opening), MAX_INSIDE + Len(closing))
    found = InStr(inside, closing)
    If found < 2 Then Exit Function
    inside = Left$(inside, found - 1)
    If InStr(inside, Left$(opening, 1)) > 0 Or InStr(inside, Left$(closing, 1)) > 0 Then Exit Function
    For i = 1 To Len(LINE_ENDS)
        If InStr(inside, Mid$(LINE_ENDS, i, 1)) > 0 Then Exit Function
    Next i
    LengthBetween = Len(opening) + Len(inside) + Len(closing)
End Function

' True for text with a letter in it, or for blank marks only.
Private Function IsBlankToFill(inside As String) As Boolean
    Dim i As Long, marks As Long
    If inside = "נוסח חדש" Or inside = "נוסח משולב" Then Exit Function
    For i = 1 To Len(inside)
        If IsLetter(Mid$(inside, i, 1)) Then IsBlankToFill = True: Exit Function
        If InStr("●•_", Mid$(inside, i, 1)) > 0 Then marks = marks + 1
    Next i
    IsBlankToFill = (marks = Len(inside))
End Function

Private Function IsLetter(character As String) As Boolean
    Select Case AscW(character)
        Case &H5D0 To &H5EA, &H620 To &H64A: IsLetter = True ' Hebrew, Arabic
        Case Else: IsLetter = LCase$(character) <> UCase$(character)
    End Select
End Function

Private Function RunLength(text As String, at As Long) As Long
    RunLength = 1
    Do While Mid$(text, at + RunLength, 1) = Mid$(text, at, 1)
        RunLength = RunLength + 1
    Loop
End Function

' A Hebrew letter before the text is allowed, because it can be a prefix. Size 0 checks only the start.
Private Function StandsAlone(text As String, at As Long, size As Long) As Boolean
    If at > 1 Then If Mid$(text, at - 1, 1) Like "[A-Za-z0-9]" Then Exit Function
    StandsAlone = size = 0 Or Not Mid$(text, at + size, 1) Like "[A-Za-z0-9]"
End Function

' Sample text, and what Word shows in empty form fields.
Private Function PhraseLength(text As String, at As Long) As Long
    Dim phrase As Variant
    If IsEmpty(mPhrases) Then
        mPhrases = Array("לחץ או הקש כאן להזנת טקסט", "לחץ או הקש כאן להזנת תאריך", "בחר פריט.", _
            "Click or tap here to enter text", "Click or tap to enter a date", "Choose an item.", _
            "Lorem ipsum", "lorem ipsum", "Lorem Ipsum", "LOREM IPSUM")
    End If
    For Each phrase In mPhrases
        If Mid$(text, at, Len(phrase)) = phrase Then PhraseLength = Len(phrase): Exit Function
    Next phrase
End Function
