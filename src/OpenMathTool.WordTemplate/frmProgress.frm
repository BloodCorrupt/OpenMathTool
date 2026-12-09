VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmProgress 
   Caption         =   "Open Math Tool"
   ClientHeight    =   1776
   ClientLeft      =   36
   ClientTop       =   384
   ClientWidth     =   4968
   OleObjectBlob   =   "frmProgress.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmProgress"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public CancelRequested As Boolean

Public Sub InitProgress(ByVal totalCount As Long)
    Me.Caption = "Open Math Tool - Converting"
    CancelRequested = False
    lblFill.Width = 0
    lblStatus.Caption = "Converting 0 of " & totalCount & " equations..."
End Sub

Public Sub UpdateProgress(ByVal currentCount As Long, ByVal totalCount As Long)
    If totalCount <= 0 Then Exit Sub
    Dim ratio As Double
    ratio = CDbl(currentCount) / CDbl(totalCount)
    If ratio < 0 Then ratio = 0
    If ratio > 1 Then ratio = 1
    lblFill.Width = Int(222 * ratio)
    lblStatus.Caption = "Converting " & currentCount & " of " & totalCount & " equations..."
End Sub

Private Sub btnCancel_Click()
    CancelRequested = True
    lblStatus.Caption = "Cancelling..."
    btnCancel.Enabled = False
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        Cancel = True
        CancelRequested = True
        lblStatus.Caption = "Cancelling..."
        btnCancel.Enabled = False
    End If
End Sub
