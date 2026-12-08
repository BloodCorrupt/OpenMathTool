VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "AppEvents"
Option Explicit

Public WithEvents App As Word.Application

Private Sub App_WindowBeforeDoubleClick(ByVal Sel As Selection, Cancel As Boolean)
    On Error GoTo ErrHandler
    If Sel Is Nothing Then Exit Sub
    If Sel.InlineShapes.Count = 0 Then Exit Sub

    Dim shp As InlineShape
    Set shp = Sel.InlineShapes(1)
    If shp.Type <> wdInlineShapeEmbeddedOLEObject Then Exit Sub

    Dim progId As String
    progId = ""
    On Error Resume Next
    progId = shp.OLEFormat.ProgID
    On Error GoTo ErrHandler

    If Not OpenMathToolCommands.IsMathTypeOleProgId(progId) Then Exit Sub

    If OpenMathToolCommands.IsPreferOpenMathToolOnDoubleClick() Or Not OpenMathToolCommands.IsMathTypeInstalled() Then
        ' Override enabled or MathType is not installed: open in Open Math Tool
        Cancel = True
        OpenMathToolCommands.OnEditSelected Nothing
    Else
        ' MathType is installed and override is unchecked: let Word open MathType natively
        Cancel = False
    End If
    Exit Sub

ErrHandler:
    Cancel = False
End Sub
