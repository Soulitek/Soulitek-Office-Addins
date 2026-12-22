Option Explicit

' The answer of one check. Findings holds only the first ones, Count is always the full number.

Private Const MAX_SHOWN As Long = 20

Public Failed As Boolean
Public Count As Long
Public Findings As Collection

Private Sub Class_Initialize()
    Set Findings = New Collection
End Sub

Public Property Get IsFull() As Boolean
    IsFull = Findings.Count >= MAX_SHOWN
End Property

Public Sub Add(text As String, source As Object, rawText As String)
    Dim item As New Finding
    item.Text = text
    Set item.Source = source
    item.RawText = rawText
    Findings.Add item
End Sub
