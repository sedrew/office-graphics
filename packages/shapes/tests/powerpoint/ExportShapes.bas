Attribute VB_Name = "ExportShapes"
Option Explicit

' Writes every shape of the deck as a PNG from PowerPoint's own renderer
' (`Shape.Export`, filter 2) to HOME/og-fills/s<slide>-<shape>.png and logs
' failures to HOME/og-fills.log (errors never raise a dialog).
Public Sub ExportShapes()
    Dim i As Integer, k As Integer, fn As Integer, dir As String
    On Error Resume Next
    dir = Environ("HOME") & "/og-fills"
    MkDir dir
    Err.Clear
    fn = FreeFile
    Open Environ("HOME") & "/og-fills.log" For Output As #fn
    For i = 1 To ActivePresentation.Slides.Count
        For k = 1 To ActivePresentation.Slides(i).Shapes.Count
            ActivePresentation.Slides(i).Shapes(k).Export dir & "/s" & i & "-" & k & ".png", 2
            If Err.Number <> 0 Then Print #fn, i & vbTab & k & vbTab & Err.Number & vbTab & Err.Description
            Err.Clear
        Next k
    Next i
    Close #fn
End Sub
