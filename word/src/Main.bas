Option Explicit

' The ribbon button. Checks the document in front.
Public Sub OnCheckClick(control As Object)
    Dim doc As Document
    ' In Protected View, ActiveDocument can be another document that is open behind it.
    If Application.ActiveProtectedViewWindow Is Nothing Then
        On Error Resume Next ' ActiveDocument is an error when no document is open, or only hidden ones
        Set doc = ActiveDocument
        On Error GoTo 0
    End If
    ' The results window stays attached to the Word window it was opened over, so every press opens a new one.
    If UserForms.Count > 0 Then Unload CheckForm
    If doc Is Nothing Then CheckForm.ShowNoDocument Else CheckForm.StartCheck doc
End Sub
