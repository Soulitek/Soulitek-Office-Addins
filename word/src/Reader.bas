Option Explicit

' Reads the document. Nothing here changes it.
' A check that gets an error is returned as Failed, so that it never looks like "nothing found".

Private Const GROUPED_SHAPES As Long = 6 ' msoGroup
Private Const DRAWING_CANVAS As Long = 20 ' msoCanvas

Public Function ReadComments(doc As Document) As CheckResult
    Dim item As Comment, text As String
    Set ReadComments = New CheckResult
    On Error GoTo Failed
    ReadComments.Count = doc.Comments.Count
    For Each item In doc.Comments
        If ReadComments.IsFull Then Exit For
        text = OneLine(item.Range.Text)
        ReadComments.Add IIf(Len(text) > 0, text, "הערה ללא טקסט"), item, RawTextOfComment(item)
    Next item
    Exit Function
Failed:
    ReadComments.Failed = True
End Function

Public Function ReadChanges(doc As Document) As CheckResult
    Dim area As Range, item As Revision, text As String
    Set ReadChanges = New CheckResult
    On Error GoTo Failed
    ' doc.Revisions knows only the body.
    For Each area In AreasOf(doc)
        ReadChanges.Count = ReadChanges.Count + area.Revisions.Count
        For Each item In area.Revisions
            If ReadChanges.IsFull Then Exit For
            text = OneLine(item.Range.Text)
            ReadChanges.Add KindOfChange(item.Type) & ": " & IIf(Len(text) > 0, text, "ללא טקסט"), item.Range, RawTextOfChange(item)
        Next item
    Next area
    Exit Function
Failed:
    ReadChanges.Failed = True
End Function

Public Function ReadUnfilled(doc As Document) As CheckResult
    Dim area As Range, matches As Collection, match As Variant, place As Range
    Dim known As Long, knownLength As Long, control As ContentControl
    Set ReadUnfilled = New CheckResult
    On Error GoTo Failed
    For Each area In AreasOf(doc)
        Set matches = Unfilled.FindUnfilled(TextOf(area))
        ReadUnfilled.Count = ReadUnfilled.Count + matches.Count
        known = area.Start
        knownLength = 0
        For Each match In matches
            If ReadUnfilled.IsFull Then Exit For
            Set place = PlaceInArea(area, known, knownLength, CLng(match(0)), CStr(match(1)))
            ReadUnfilled.Add CStr(match(1)), place, CStr(match(1))
            If Not place Is Nothing Then
                known = place.End
                knownLength = match(0) + Len(match(1)) - 1
            End If
        Next match
        For Each control In area.ContentControls
            If IsEmptyField(control) Then
                ReadUnfilled.Count = ReadUnfilled.Count + 1
                If Not ReadUnfilled.IsFull Then ReadUnfilled.Add OneLine(control.Range.Text), control.Range, TextOf(control.Range)
            End If
        Next control
    Next area
    Exit Function
Failed:
    ReadUnfilled.Failed = True
End Function

' A form field that still shows its prompt. A prompt that the text search finds, such as [name], is counted there.
Private Function IsEmptyField(control As ContentControl) As Boolean
    If control.Type = wdContentControlPicture Or Not control.ShowingPlaceholderText Then Exit Function
    If Len(OneLine(control.Range.Text)) = 0 Then Exit Function
    IsEmptyField = Unfilled.FindUnfilled(TextOf(control.Range)).Count = 0
End Function

Public Function ReadAuthor(doc As Document) As CheckResult
    Dim properties As Object, property As Variant, name As String, seen As String, wasSaved As Boolean
    Set ReadAuthor = New CheckResult
    On Error GoTo Failed
    wasSaved = doc.Saved
    ' Word counts all pages again each time this list is requested, so it is requested once.
    Set properties = doc.BuiltInDocumentProperties
    For Each property In Array(wdPropertyAuthor, wdPropertyLastAuthor, wdPropertyManager, wdPropertyCompany)
        name = OneLine(CStr(properties(property).Value))
        If Len(name) > 0 And InStr(seen, vbLf & name & vbLf) = 0 Then
            seen = seen & vbLf & name & vbLf
            ReadAuthor.Add name, Nothing, name
        End If
    Next property
    ReadAuthor.Count = ReadAuthor.Findings.Count
    ' Word marks the document as changed when these properties are only read.
    If wasSaved Then doc.Saved = True
    Exit Function
Failed:
    ReadAuthor.Failed = True
End Function

' Where the finding is now. Nothing when it was deleted or changed after the check.
Public Function PlaceOf(item As Finding) As Range
    Dim change As Revision
    On Error GoTo Gone ' Word raises an error for a deleted comment and for a closed document
    If item.Source Is Nothing Then Exit Function
    If TypeName(item.Source) = "Comment" Then
        If RawTextOfComment(item.Source) = item.RawText Then Set PlaceOf = item.Source.Scope
    ElseIf TextOf(item.Source) = item.RawText Then
        Set PlaceOf = item.Source.Duplicate
    Else
        ' A tracked change. It is found again by its place, because Word drops the Revision object after the check.
        For Each change In item.Source.Revisions
            If RawTextOfChange(change) = item.RawText Then Set PlaceOf = change.Range: Exit Function
        Next change
    End If
Gone:
End Function

Private Function RawTextOfComment(item As Object) As String
    RawTextOfComment = item.Author & vbLf & item.Range.Text
End Function

Private Function RawTextOfChange(item As Revision) As String
    RawTextOfChange = item.Type & vbLf & item.Date & vbLf & item.Range.Text
End Function

' Every part of the document that can hold text, except the comments.
Private Function AreasOf(doc As Document) As Collection
    Dim story As Range, area As Range
    Set AreasOf = New Collection
    For Each story In doc.StoryRanges
        Set area = story
        Do While Not area Is Nothing
            Select Case area.StoryType
                Case wdMainTextStory, wdFootnotesStory, wdEndnotesStory, wdTextFrameStory
                    AreasOf.Add area
                Case wdEvenPagesHeaderStory To wdFirstPageFooterStory ' all headers and footers
                    AreasOf.Add area
                    ' The text box story does not include boxes in headers and footers.
                    AddTextBoxes area.ShapeRange, AreasOf
            End Select
            Set area = area.NextStoryRange
        Loop
    Next story
End Function

Private Sub AddTextBoxes(shapes As Object, areas As Collection)
    Dim item As Object
    For Each item In shapes
        If item.Type = GROUPED_SHAPES Then
            AddTextBoxes item.GroupItems, areas
        ElseIf item.Type = DRAWING_CANVAS Then
            AddTextBoxes item.CanvasItems, areas
        ElseIf HasText(item) Then
            areas.Add item.TextFrame.TextRange
        End If
    Next item
End Sub

Private Function HasText(shape As Object) As Boolean
    On Error Resume Next ' pictures and lines have no text frame
    HasText = shape.TextFrame.HasText
End Function

' The same text in every view: with hidden text, and with field results and not field codes.
Private Function TextOf(place As Object) As String
    Dim copy As Range
    Set copy = place.Duplicate
    copy.TextRetrievalMode.IncludeHiddenText = True
    copy.TextRetrievalMode.IncludeFieldCodes = False
    TextOf = copy.Text
End Function

' Finds the document place of a match in the area's text.
' known is a document position before the match, and knownLength is the length of the text up to it.
' Nothing when the place cannot be found for certain.
Private Function PlaceInArea(area As Range, known As Long, knownLength As Long, at As Long, text As String) As Range
    Dim place As Range, first As Long
    Set place = area.Duplicate
    first = PositionOf(place, known, area.End, at - knownLength) - 1
    place.SetRange first, PositionOf(place, first, area.End, Len(text))
    If TextOf(place) = text Then Set PlaceInArea = place
End Function

' The first position where the text from start reaches this length. Positions and text do not match one to one:
' field codes take positions but have no text, and the end of a table cell is one position with two characters.
Private Function PositionOf(place As Range, start As Long, last As Long, length As Long) As Long
    Dim low As Long, high As Long, guess As Long, reached As Long, halve As Boolean
    low = start
    high = last
    guess = start + length
    Do While high - low > 1
        If guess <= low Then guess = low + 1
        If guess >= high Then guess = high - 1
        place.SetRange start, guess
        reached = Len(TextOf(place))
        If reached >= length Then high = guess Else low = guess
        If halve Then guess = (low + high) \ 2 Else guess = guess + length - reached
        halve = Not halve
    Loop
    PositionOf = high
End Function

Private Function KindOfChange(kind As WdRevisionType) As String
    Select Case kind
        Case wdRevisionInsert, wdRevisionCellInsertion: KindOfChange = "נוסף"
        Case wdRevisionDelete, wdRevisionCellDeletion: KindOfChange = "נמחק"
        Case wdRevisionMovedFrom: KindOfChange = "הועבר מכאן"
        Case wdRevisionMovedTo: KindOfChange = "הועבר לכאן"
        Case Else: KindOfChange = "שינוי עיצוב"
    End Select
End Function

Private Function OneLine(ByVal text As String) As String
    Dim code As Long
    For code = 0 To 31
        text = Replace(text, ChrW$(code), " ")
    Next code
    Do While InStr(text, "  ") > 0
        text = Replace(text, "  ", " ")
    Loop
    OneLine = Trim$(text)
End Function
