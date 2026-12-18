Attribute VB_Name = "DumpShapes"
Option Explicit

' Extracts what PowerPoint computed for every auto-shape in the active deck:
'
'   shapes-dump.tsv        name <TAB> key <TAB> value
'                          type (AutoShapeType), adj.count + adj1..adjN (the
'                          effective Adjustments, PowerPoint units)
'   shapes-freeform.pptm   a copy with every auto-shape converted to a freeform —
'                          its a:custGeom is PowerPoint's own outline of the preset
'
' Both land in HOME (macOS: PowerPoint's sandbox container), else next to the deck.
' The deck itself is left modified — close it without saving.

Private fn As Integer

Private Sub P(ByVal nm As String, ByVal key As String, ByVal v As Variant)
    Dim s As String
    If IsNumeric(v) And VarType(v) <> vbString And VarType(v) <> vbBoolean Then
        s = Trim(Str(CDbl(v)))
    Else
        s = CStr(v)
    End If
    Print #fn, nm & vbTab & key & vbTab & s
End Sub

Private Function OutPath(ByVal file As String) As String
    Dim dir As String
    dir = Environ("HOME")
    If dir = "" Then dir = ActivePresentation.Path
#If Mac Then
    OutPath = dir & "/" & file
#Else
    OutPath = dir & "\" & file
#End If
End Function

' Editing the node list turns an auto-shape into a freeform with the same
' outline: insert a node, delete it again.
Private Sub ToFreeform(ByVal shp As Object)
    shp.Nodes.Insert 1, 0, 0, shp.Left, shp.Top
    shp.Nodes.Delete 2
End Sub

Private Sub DumpShape(ByVal shp As Object)
    Dim i As Long
    P shp.Name, "type", shp.AutoShapeType
    P shp.Name, "adj.count", shp.Adjustments.Count
    For i = 1 To shp.Adjustments.Count
        P shp.Name, "adj" & i, shp.Adjustments.Item(i)
    Next i
    On Error Resume Next
    ToFreeform shp
    If Err.Number <> 0 Then P shp.Name, "error", Err.Number & " " & Err.Description
    On Error GoTo 0
End Sub

Public Sub DumpShapes()
    Dim sld As Object, i As Long
    fn = FreeFile
    Open OutPath("shapes-dump.tsv") For Output As #fn
    P "", "app.version", Application.Version
    For Each sld In ActivePresentation.Slides
        For i = 1 To sld.Shapes.Count
            ' msoAutoShape, msoCallout
            If sld.Shapes(i).Type = 1 Or sld.Shapes(i).Type = 2 Then DumpShape sld.Shapes(i)
        Next i
    Next sld
    P "", "done", 1
    Close #fn
    ActivePresentation.SaveCopyAs OutPath("shapes-freeform.pptm")
End Sub
