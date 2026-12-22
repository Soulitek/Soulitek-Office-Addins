Option Explicit

' Helpers for the tests. They close only the documents that the tests opened.

Public Fixtures As String
Private mOpened As New Collection

Public Sub Expect(actual As Variant, wanted As Variant, what As String)
    If CStr(actual) = CStr(wanted) Then Exit Sub
    Err.Raise vbObjectError + 1, , what & ": got '" & actual & "', wanted '" & wanted & "'"
End Sub

Public Function OpenCopy(fileName As String) As Document
    Dim target As String
    target = TempName(mOpened.Count & "-" & fileName)
    FileCopy Fixtures & "/" & fileName, target
    Set OpenCopy = Documents.Open(target, AddToRecentFiles:=False)
    mOpened.Add OpenCopy
End Function

Public Function NewDocument(Optional text As String) As Document
    Set NewDocument = Documents.Add
    NewDocument.Content.text = text
    mOpened.Add NewDocument
End Function

Public Function TempName(fileName As String) As String
    ' The name of this macro file is different in every run, so runs do not share files.
    TempName = Environ$("TEMP") & "/cbs-" & ThisDocument.Name & "-" & fileName
End Function

Public Sub CleanUp()
    Dim item As Document
    On Error Resume Next
    Unload CheckForm
    For Each item In mOpened
        item.Close wdDoNotSaveChanges
    Next item
    Set mOpened = New Collection
    Kill TempName("*")
    On Error GoTo 0
End Sub

' A document with "[...]" in every part that can hold text.
Public Function DocumentWithEveryPart() As Document
    Dim doc As Document, header As Object
    Set doc = NewDocument("[body] ")
    doc.Footnotes.Add doc.Range(0, 0), , "[footnote]"
    doc.Endnotes.Add doc.Range(0, 0), , "[endnote]"
    Set header = doc.Sections(1).Headers(wdHeaderFooterPrimary)
    header.Range.Text = "[header]"
    AddBox header.Shapes, "[box in header]", 100
    doc.Sections(1).Footers(wdHeaderFooterPrimary).Range.Text = "[footer]"
    doc.Sections(1).PageSetup.DifferentFirstPageHeaderFooter = True
    doc.Sections(1).Headers(wdHeaderFooterFirstPage).Range.Text = "[first page]"
    doc.Sections(1).PageSetup.DifferentFirstPageHeaderFooter = False
    AddBox doc.Shapes, "[box]", 100
    AddBox doc.Shapes, "[grouped a]", 220
    AddBox doc.Shapes, "[grouped b]", 340
    doc.Shapes.Range(Array(2, 3)).Group
    Set DocumentWithEveryPart = doc
End Function

Private Sub AddBox(shapes As Object, text As String, top As Single)
    shapes.AddTextbox(1, 100, top, 150, 40).TextFrame.TextRange.Text = text
End Sub

Public Function SaveAndReopen(doc As Document) As Document
    Dim path As String
    path = TempName("saved-" & mOpened.Count & ".docx")
    doc.SaveAs2 path, wdFormatXMLDocument, AddToRecentFiles:=False
    doc.Close wdDoNotSaveChanges
    Set SaveAndReopen = Documents.Open(path, AddToRecentFiles:=False)
    mOpened.Add SaveAndReopen
End Function
