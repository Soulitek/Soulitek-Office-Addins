Option Explicit

Private Function Texts(result As CheckResult) As String
    Dim item As Finding
    If result.Failed Then Texts = "failed"
    For Each item In result.Findings
        Texts = Texts & IIf(Len(Texts) > 0, "|", "") & item.Text
    Next item
End Function

Private Sub ExpectDirty(doc As Document)
    Testing.Expect Texts(Reader.ReadComments(doc)), "לבדוק מול דנה לפני שליחה|טופל", "comments"
    Testing.Expect Texts(Reader.ReadChanges(doc)), "נוסף: עד 30 יום|נמחק: חינם|שינוי עיצוב: סעיף חשוב", "changes"
    Testing.Expect Texts(Reader.ReadUnfilled(doc)), "[שם הלקוח]|XXX", "unfilled"
    Testing.Expect Texts(Reader.ReadAuthor(doc)), "ישראל ישראלי", "author"
    ExpectPlaces Reader.ReadComments(doc), "comment"
    ExpectPlaces Reader.ReadChanges(doc), "change"
    ExpectPlaces Reader.ReadUnfilled(doc), "unfilled"
End Sub

Private Sub ExpectPlaces(result As CheckResult, what As String)
    Dim item As Finding
    For Each item In result.Findings
        Testing.Expect Reader.PlaceOf(item) Is Nothing, False, "no place for " & what & " " & item.Text
    Next item
End Sub

Public Sub ReadsADocumentWithEveryProblem()
    ExpectDirty Testing.OpenCopy("dirty.docx")
End Sub

Public Sub TheViewDoesNotHideProblems()
    Dim doc As Document
    Set doc = Testing.OpenCopy("dirty.docx")
    doc.ActiveWindow.View.RevisionsFilter.Markup = wdRevisionsMarkupNone
    ExpectDirty doc
    Testing.Expect doc.ActiveWindow.View.RevisionsFilter.Markup, wdRevisionsMarkupNone, "view stays the same"
End Sub

Public Sub ACleanDocumentStaysClean()
    Dim doc As Document
    Set doc = Testing.OpenCopy("clean.docx")
    Testing.Expect Reader.ReadComments(doc).Count + Reader.ReadChanges(doc).Count _
        + Reader.ReadUnfilled(doc).Count + Reader.ReadAuthor(doc).Count, 0, "findings"
    Testing.Expect Texts(Reader.ReadUnfilled(doc)), "", "not failed"
    Testing.Expect doc.Saved, True, "not marked as changed"
    Testing.Expect InStr(doc.WordOpenXML, "headerReference"), 0, "no header was added"
End Sub

Public Sub FindsUnfilledTextInEveryPart()
    Dim doc As Document, part As Variant, result As CheckResult, item As Finding, all As String
    Set doc = Testing.DocumentWithEveryPart()
    Set result = Reader.ReadUnfilled(doc)
    all = Texts(result)
    For Each part In Array("body", "footnote", "endnote", "header", "box in header", "footer", "first page", "box", "grouped a", "grouped b")
        Testing.Expect InStr(all, "[" & part & "]") > 0, True, part & " in " & all
    Next part
    Testing.Expect result.Count, 10, "count of " & all
    For Each item In result.Findings
        Testing.Expect Reader.PlaceOf(item).Text, item.Text, "place"
    Next item
End Sub

Public Sub FindsChangesInEveryPart()
    Dim doc As Document, all As String
    Set doc = Testing.DocumentWithEveryPart()
    doc.TrackRevisions = True
    doc.Content.InsertAfter "in body"
    doc.StoryRanges(wdPrimaryHeaderStory).InsertAfter "in header"
    doc.StoryRanges(wdTextFrameStory).InsertAfter "in box"
    doc.StoryRanges(wdFootnotesStory).InsertAfter "in footnote"
    doc.StoryRanges(wdPrimaryHeaderStory).ShapeRange(1).TextFrame.TextRange.InsertAfter "in header box"
    all = Texts(Reader.ReadChanges(doc))
    Testing.Expect Reader.ReadChanges(doc).Count, 5, "count of " & all
    ExpectPlaces Reader.ReadChanges(doc), "change"
    Testing.Expect InStr(all, "in header box") > 0 And InStr(all, "in footnote") > 0, True, all
End Sub

Public Sub AHeaderOfTwoSectionsIsReportedOnce()
    Dim doc As Document
    Set doc = Testing.NewDocument("one")
    doc.Range(3, 3).InsertBreak wdSectionBreakNextPage
    doc.Sections(1).Headers(wdHeaderFooterPrimary).Range.Text = "XXX"
    Testing.Expect Texts(Reader.ReadUnfilled(doc)), "XXX", "one header"
End Sub

Public Sub FindsHiddenTextAndEmptyFields()
    Dim doc As Document, result As CheckResult, i As Long
    Set doc = Testing.NewDocument("start  [hidden] XXX")
    doc.Range(7, 15).Font.Hidden = True
    doc.Fields.Add doc.Range(6, 6), wdFieldEmpty, "QUOTE ""abc""", False
    doc.Content.InsertParagraphAfter
    doc.Tables.Add doc.Paragraphs.Last.Range, 2, 3
    doc.Tables(1).Cell(2, 3).Range.Text = "TBD"
    doc.Content.InsertAfter "x"
    With doc.ContentControls.Add(wdContentControlText, doc.Paragraphs.Last.Range)
        .Range.Text = ""
        .SetPlaceholderText , , "Choose an item."
    End With
    doc.ActiveWindow.View.ShowAll = False
    doc.ActiveWindow.View.ShowHiddenText = False
    Set result = Reader.ReadUnfilled(doc)
    Testing.Expect Texts(result), "[hidden]|XXX|TBD|Choose an item.", "texts"
    For i = 2 To 4
        Testing.Expect Reader.PlaceOf(result.Findings(i)).Text, result.Findings(i).Text, "place"
    Next i
    Testing.Expect Reader.PlaceOf(result.Findings(1)).End - Reader.PlaceOf(result.Findings(1)).Start, 8, "hidden place"
End Sub

Public Sub ShowsTwentyAndCountsAll()
    Dim doc As Document, result As CheckResult, i As Long
    Set doc = Testing.NewDocument("text")
    For i = 1 To 25
        doc.Comments.Add doc.Content, "comment " & i
    Next i
    Set result = Reader.ReadComments(doc)
    Testing.Expect result.Count, 25, "count"
    Testing.Expect result.Findings.Count, 20, "shown"
    doc.Content.Text = Replace(String$(25, "-"), "-", "XXX ")
    Testing.Expect Reader.ReadUnfilled(doc).Count, 25, "unfilled count"
    Testing.Expect Reader.ReadUnfilled(doc).Findings.Count, 20, "unfilled shown"
End Sub

Public Sub ReadsRepliesAndEmptyComments()
    Dim doc As Document
    Set doc = Testing.NewDocument("text")
    doc.Comments.Add(doc.Content, "first" & vbCr & "second").Replies.Add doc.Content, "reply"
    doc.Comments.Add doc.Content, ""
    Testing.Expect Texts(Reader.ReadComments(doc)), "first second|reply|הערה ללא טקסט", "comments"
End Sub

Public Sub ReadsChangesInTables()
    Dim doc As Document, result As CheckResult
    Set doc = Testing.NewDocument("")
    doc.Tables.Add doc.Content, 2, 2
    doc.Tables(1).Cell(2, 1).Range.Text = "old"
    doc.TrackRevisions = True
    doc.Tables(1).Rows(2).Delete
    doc.Tables(1).Rows.Add
    doc.Tables(1).Borders.Enable = True
    doc.Content.InsertParagraphAfter
    Set result = Reader.ReadChanges(doc)
    Testing.Expect result.Failed, False, "failed"
    Testing.Expect result.Count > 1, True, "count " & result.Count & ": " & Texts(result)
End Sub

Public Sub AClosedDocumentIsAFailedCheck()
    Dim doc As Document
    Set doc = Testing.NewDocument("XXX")
    doc.Close wdDoNotSaveChanges
    Testing.Expect Reader.ReadComments(doc).Failed, True, "comments"
    Testing.Expect Reader.ReadChanges(doc).Failed, True, "changes"
    Testing.Expect Reader.ReadUnfilled(doc).Failed, True, "unfilled"
    Testing.Expect Reader.ReadAuthor(doc).Failed, True, "author"
End Sub

Public Sub ThePlaceMovesWithTheText()
    Dim doc As Document, comment As Finding, change As Finding, text As Finding
    Set doc = Testing.OpenCopy("dirty.docx")
    Set comment = Reader.ReadComments(doc).Findings(1)
    Set change = Reader.ReadChanges(doc).Findings(1)
    Set text = Reader.ReadUnfilled(doc).Findings(1)
    doc.Range(0, 0).InsertBefore "a new line" & vbCr
    Testing.Expect Reader.PlaceOf(comment).Text, "המחיר כולל התקנה.", "comment"
    Testing.Expect Reader.PlaceOf(change).Text, "עד 30 יום", "change"
    Testing.Expect Reader.PlaceOf(text).Text, "[שם הלקוח]", "unfilled"
End Sub

Public Sub APlaceThatChangedIsGone()
    Dim doc As Document, comment As Finding, change As Finding, text As Finding
    Set doc = Testing.OpenCopy("dirty.docx")
    Set comment = Reader.ReadComments(doc).Findings(1)
    Set change = Reader.ReadChanges(doc).Findings(1)
    Set text = Reader.ReadUnfilled(doc).Findings(1)
    doc.Comments(1).Delete
    doc.Revisions(1).Accept
    doc.Paragraphs(1).Range.Words(3).Text = "other"
    Testing.Expect Reader.PlaceOf(comment) Is Nothing, True, "deleted comment"
    Testing.Expect Reader.PlaceOf(change) Is Nothing, True, "accepted change"
    Testing.Expect Reader.PlaceOf(text) Is Nothing, True, "edited text"
End Sub

Public Sub TheSameTextTwiceHasTwoPlaces()
    Dim doc As Document, result As CheckResult
    Set doc = Testing.NewDocument("XXXL XXX until XXX")
    Set result = Reader.ReadUnfilled(doc)
    Testing.Expect result.Count, 2, "count"
    Testing.Expect Reader.PlaceOf(result.Findings(1)).Start, 5, "first"
    Testing.Expect Reader.PlaceOf(result.Findings(2)).Start, 15, "second"
End Sub

Public Sub AllNamesAreShownOnce()
    Dim doc As Document
    Set doc = Testing.OpenCopy("dirty.docx")
    doc.BuiltInDocumentProperties(wdPropertyManager) = "דנה"
    doc.BuiltInDocumentProperties(wdPropertyCompany) = "חברה"
    Testing.Expect Texts(Reader.ReadAuthor(doc)), "ישראל ישראלי|דנה|חברה", "names"
End Sub

Public Sub IsFastOnALongDocument()
    Dim doc As Document, text As String, started As Single, i As Long
    text = "סעיף רגיל בהסכם עם כמה מילים כדי שהשורה תהיה ארוכה מספיק, ועוד קצת טקסט בסוף השורה הזאת כאן." & vbCr
    For i = 1 To 11
        text = text & text
    Next i
    Set doc = Testing.NewDocument(text & Replace(String$(20, "-"), "-", "סכום XXX" & vbCr))
    started = Timer
    Testing.Expect Reader.ReadComments(doc).Count + Reader.ReadChanges(doc).Count + Reader.ReadUnfilled(doc).Count, 20, "findings"
    Testing.Expect Reader.ReadAuthor(doc).Failed, False, "author failed"
    If Timer - started > 3 Then Testing.Expect Format$(Timer - started, "0.0"), "3", "seconds for " & doc.Paragraphs.Count & " paragraphs"
End Sub

' sections(n) is the header of that section; "" leaves it empty, and no header is linked to the one before.
Private Function DocumentWithHeaders(ParamArray sections() As Variant) As Document
    Dim doc As Document, i As Long
    Set doc = Testing.NewDocument("text")
    For i = 1 To UBound(sections)
        doc.Range(doc.Content.End - 1, doc.Content.End - 1).InsertBreak wdSectionBreakNextPage
    Next i
    For i = 1 To UBound(sections)
        doc.Sections(i + 1).Headers(wdHeaderFooterPrimary).LinkToPrevious = False
    Next i
    For i = 0 To UBound(sections)
        If Len(sections(i)) > 0 Then doc.Sections(i + 1).Headers(wdHeaderFooterPrimary).Range.Text = sections(i)
    Next i
    Set DocumentWithHeaders = Testing.SaveAndReopen(doc)
End Function

Public Sub ReadsHeadersAfterAnEmptyOne()
    Testing.Expect Texts(Reader.ReadUnfilled(DocumentWithHeaders("", "XXX"))), "XXX", "first section has no header"
    Testing.Expect Texts(Reader.ReadUnfilled(DocumentWithHeaders("TBD", "", "XXX"))), "TBD|XXX", "middle section has no header"
End Sub

Public Sub ReadsAFooterOfTheSecondSectionOnly()
    Dim doc As Document
    Set doc = Testing.NewDocument("text")
    doc.Range(4, 4).InsertBreak wdSectionBreakNextPage
    doc.Sections(2).PageSetup.DifferentFirstPageHeaderFooter = True
    doc.Sections(2).Footers(wdHeaderFooterFirstPage).LinkToPrevious = False
    doc.Sections(2).Footers(wdHeaderFooterFirstPage).Range.Text = "XXX"
    Set doc = Testing.SaveAndReopen(doc)
    Testing.Expect Texts(Reader.ReadUnfilled(doc)), "XXX", "first page footer"
    ExpectPlaces Reader.ReadUnfilled(doc), "footer"
    Testing.Expect doc.Saved, True, "not marked as changed"
End Sub

Public Sub FindsEmptyFieldsWithAnyPrompt()
    Dim doc As Document, prompt As Variant, result As CheckResult
    Set doc = Testing.NewDocument("start" & vbCr)
    For Each prompt In Array("הזן שם לקוח", "Click here to enter text.", "[תאריך]", "Choose an item.")
        doc.Content.InsertParagraphAfter
        doc.ContentControls.Add(wdContentControlText, doc.Paragraphs.Last.Range).SetPlaceholderText , , CStr(prompt)
    Next prompt
    doc.Content.InsertParagraphAfter
    doc.ContentControls.Add(wdContentControlText, doc.Paragraphs.Last.Range).Range.Text = "filled"
    doc.Sections(1).Headers(wdHeaderFooterPrimary).Range.ContentControls.Add(wdContentControlText).SetPlaceholderText , , "header prompt"
    doc.Shapes.AddTextbox(1, 100, 300, 150, 40).TextFrame.TextRange.ContentControls.Add(wdContentControlText).SetPlaceholderText , , "box prompt"
    Set result = Reader.ReadUnfilled(doc)
    For Each prompt In Array("הזן שם לקוח", "Click here to enter text.", "[תאריך]", "Choose an item.", "header prompt", "box prompt")
        Testing.Expect InStr("|" & Texts(result) & "|", "|" & prompt & "|") > 0, True, prompt & " in " & Texts(result)
    Next prompt
    Testing.Expect result.Count, 6, "each field once: " & Texts(result)
    ExpectPlaces result, "field"
End Sub

Public Sub ReadsGroupsAndCanvasesInHeaders()
    Dim doc As Document, header As Object
    Set doc = Testing.NewDocument("text")
    Set header = doc.Sections(1).Headers(wdHeaderFooterPrimary)
    header.Shapes.AddTextbox(1, 100, 10, 80, 30).TextFrame.TextRange.Text = "[group a]"
    header.Shapes.AddTextbox(1, 200, 10, 80, 30).TextFrame.TextRange.Text = "[group b]"
    header.Shapes.Range(Array(1, 2)).Group
    header.Shapes.AddCanvas(50, 50, 200, 60).CanvasItems.AddTextbox(1, 5, 5, 100, 30).TextFrame.TextRange.Text = "[canvas in header]"
    doc.Shapes.AddCanvas(50, 200, 200, 60).CanvasItems.AddTextbox(1, 5, 5, 100, 30).TextFrame.TextRange.Text = "[canvas in body]"
    Testing.Expect Reader.ReadUnfilled(doc).Count, 4, Texts(Reader.ReadUnfilled(doc))
End Sub
