Option Explicit

' The only code that changes the document. Raises an error when Word does not make the change.

Public Sub DeleteComments(doc As Document)
    If doc.Comments.Count > 0 Then doc.DeleteAllComments
End Sub

Public Sub AcceptChanges(doc As Document)
    doc.AcceptAllRevisions
End Sub

' The names leave the file when it is saved. Word then keeps removing names at every save of this file.
Public Sub ClearNames(doc As Document)
    doc.RemoveDocumentInformation wdRDIRemovePersonalInformation
End Sub
