VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmGOST_UI 
   Caption         =   "UserForm1"
   ClientHeight    =   6810
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "frmGOST_UI.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmGOST_UI"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub UserForm_Initialize()
    With cmbTemplate
        .Clear
        .AddItem "GOST_7_32"
        .AddItem "GOST_19_106"
        .ListIndex = 0
    End With

    lblResult.Caption = "Ready"
End Sub

Private Sub btnCheck_Click()
    Dim bulletCount As Long
    Dim numberedCount As Long
    Dim dashCount As Long
    Dim msg As String
    Dim templateName As String

    If cmbTemplate.ListIndex = -1 Then
        MsgBox "Please select a template.", vbExclamation, "Check"
        Exit Sub
    End If

    templateName = cmbTemplate.Value
    bulletCount = CountBulletLists()
    numberedCount = CountNumberedLists()
    dashCount = CountDashLists()

    msg = "Check result" & vbCrLf & vbCrLf & _
          "Selected template: " & templateName & vbCrLf & _
          "Bullet list paragraphs found: " & bulletCount & vbCrLf & _
          "Numbered list paragraphs found: " & numberedCount & vbCrLf & _
          "Dash list paragraphs found: " & dashCount & vbCrLf & vbCrLf

    If bulletCount = 0 And numberedCount = 0 And dashCount = 0 Then
        msg = msg & "No lists were found in the document."
    Else
        msg = msg & "Apply will format bullet lists and then fix punctuation in list items."
    End If

    lblResult.Caption = msg
    MsgBox msg, vbInformation, "Check"
End Sub

Private Sub btnApply_Click()
    Dim templateName As String

    If cmbTemplate.ListIndex = -1 Then
        MsgBox "Please select a template.", vbExclamation, "Apply"
        Exit Sub
    End If

    templateName = cmbTemplate.Value

    ApplyTemplate templateName
    ApplyPunctuationRules

    lblResult.Caption = "Done. Template and punctuation rules were applied."
    MsgBox "Done.", vbInformation, "Apply"
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

