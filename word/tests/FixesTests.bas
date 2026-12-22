Option Explicit

Public Sub DeletesAllCommentsInOneStep()
    Dim doc As Document
    Set doc = Testing.OpenCopy("dirty.docx")
    Fixes.DeleteComments doc
    Testing.Expect Reader.ReadComments(doc).Count, 0, "comments"
    Testing.Expect Reader.ReadChanges(doc).Count, 3, "changes are not touched"
    doc.Undo 1
    Testing.Expect Reader.ReadComments(doc).Count, 2, "comments after one undo"
End Sub

Public Sub AcceptsChangesInEveryPartInOneStep()
    Dim doc As Document
    Set doc = Testing.DocumentWithEveryPart()
    doc.TrackRevisions = True
    doc.Content.InsertAfter "in body"
    doc.StoryRanges(wdPrimaryHeaderStory).InsertAfter "in header"
    doc.StoryRanges(wdTextFrameStory).InsertAfter "in box"
    doc.StoryRanges(wdFootnotesStory).InsertAfter "in footnote"
    doc.StoryRanges(wdPrimaryHeaderStory).ShapeRange(1).TextFrame.TextRange.InsertAfter "in header box"
    Fixes.AcceptChanges doc
    Testing.Expect Reader.ReadChanges(doc).Count, 0, "changes"
    Testing.Expect InStr(doc.Content.Text, "in body") > 0, True, "the new text stays"
    doc.Undo 1
    Testing.Expect Reader.ReadChanges(doc).Count, 5, "changes after one undo"
End Sub

Public Sub ClearsNamesWhenTheFileIsSaved()
    Dim doc As Document, path As String
    Set doc = Testing.OpenCopy("dirty.docx")
    doc.BuiltInDocumentProperties(wdPropertyManager) = "דנה"
    doc.BuiltInDocumentProperties(wdPropertyCompany) = "חברה"
    Fixes.ClearNames doc
    doc.Save
    path = doc.FullName
    doc.Close
    Set doc = Documents.Open(path, AddToRecentFiles:=False)
    Dim names As Long
    names = Reader.ReadAuthor(doc).Count
    doc.Close wdDoNotSaveChanges
    Testing.Expect names, 0, "names in the saved file"
End Sub

Public Sub AProtectedDocumentIsNotChanged()
    Dim doc As Document, errors As Long
    Set doc = Testing.OpenCopy("dirty.docx")
    doc.Protect wdAllowOnlyReading
    On Error Resume Next
    Fixes.DeleteComments doc
    If Err.Number <> 0 Then errors = errors + 1
    Err.Clear
    Fixes.AcceptChanges doc
    If Err.Number <> 0 Then errors = errors + 1
    On Error GoTo 0
    Testing.Expect errors, 2, "errors"
    Testing.Expect Reader.ReadComments(doc).Count, 2, "comments"
    Testing.Expect Reader.ReadChanges(doc).Count, 3, "changes"
End Sub

Public Sub AnotherOpenDocumentIsNotTouched()
    Dim first As Document, second As Document
    Set first = Testing.OpenCopy("dirty.docx")
    Set second = Testing.OpenCopy("dirty.docx")
    second.Activate
    Fixes.DeleteComments first
    Fixes.AcceptChanges first
    Fixes.ClearNames first
    Testing.Expect Reader.ReadComments(second).Count + Reader.ReadChanges(second).Count, 5, "second document"
    Testing.Expect second.RemovePersonalInformation, False, "names setting of the second document"
End Sub
