VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} FormatterForm 
   Caption         =   "List Auto Formatter"
   ClientHeight    =   7530
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   3690
   OleObjectBlob   =   "FormatterForm.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "FormatterForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub UserForm_Initialize()
    cmbTemplate.Clear
    cmbTemplate.AddItem "GOST_7_32"
    cmbTemplate.AddItem "GOST_19_106"
    cmbTemplate.ListIndex = 0

    chkApplyTemplate.value = True
    chkApplyPunctuation.value = True

    txtReport.Text = "System is ready." & vbCrLf & _
                     "Select a template and choose an action."

    lblStatus.Caption = "Status: Ready"
End Sub

Private Sub btnCheck_Click()
    On Error GoTo ErrHandler

    Dim doc As Document
    Dim para As Paragraph
    Dim listParaCount As Long
    Dim listBlockCount As Long
    Dim inListBlock As Boolean
    Dim reportText As String

    Set doc = ActiveDocument
    listParaCount = 0
    listBlockCount = 0
    inListBlock = False

    For Each para In doc.Paragraphs
        If IsWordListParagraph_UI(para) Then
            listParaCount = listParaCount + 1
            If Not inListBlock Then
                listBlockCount = listBlockCount + 1
                inListBlock = True
            End If
        Else
            inListBlock = False
        End If
    Next para

    reportText = ""
    reportText = reportText & "CHECK RESULT" & vbCrLf
    reportText = reportText & String(30, "-") & vbCrLf
    reportText = reportText & "Document: " & ActiveDocument.Name & vbCrLf
    reportText = reportText & "Lists found: " & listBlockCount & vbCrLf
    reportText = reportText & "List items found: " & listParaCount & vbCrLf
    reportText = reportText & "Selected template: " & cmbTemplate.value & vbCrLf
    reportText = reportText & "Apply template: " & YesNoText(chkApplyTemplate.value) & vbCrLf
    reportText = reportText & "Fix punctuation: " & YesNoText(chkApplyPunctuation.value) & vbCrLf

    If listBlockCount = 0 Then
        reportText = reportText & vbCrLf & "No Word lists found."
        lblStatus.Caption = "Status: No lists found"
    Else
        reportText = reportText & vbCrLf & "Document is ready for processing."
        lblStatus.Caption = "Status: Check completed"
    End If

    txtReport.Text = reportText
    Exit Sub

ErrHandler:
    MsgBox "Error during check: " & Err.Description, vbExclamation, "Error"
    lblStatus.Caption = "Status: Check error"
End Sub

Private Sub btnApply_Click()
    On Error GoTo ErrHandler

    Dim doc As Document
    Dim para As Paragraph
    Dim listParaCount As Long
    Dim listBlockCount As Long
    Dim inListBlock As Boolean
    Dim reportText As String
    Dim selectedTemplate As String

    selectedTemplate = cmbTemplate.value

    If selectedTemplate = "" Then
        MsgBox "Please select a formatting template.", vbExclamation, "Template Required"
        Exit Sub
    End If

    Set doc = ActiveDocument
    listParaCount = 0
    listBlockCount = 0
    inListBlock = False

    For Each para In doc.Paragraphs
        If IsWordListParagraph_UI(para) Then
            listParaCount = listParaCount + 1
            If Not inListBlock Then
                listBlockCount = listBlockCount + 1
                inListBlock = True
            End If
        Else
            inListBlock = False
        End If
    Next para

    If listBlockCount = 0 Then
        txtReport.Text = "No Word lists found. No processing was performed."
        lblStatus.Caption = "Status: Nothing to process"
        MsgBox "No Word lists found.", vbInformation, "Information"
        Exit Sub
    End If

    If chkApplyTemplate.value Then
        ApplyTemplate cmbTemplate.value
    End If

    If chkApplyPunctuation.value Then
        ApplyPunctuationRules
    End If

    reportText = ""
    reportText = reportText & "PROCESSING RESULT" & vbCrLf
    reportText = reportText & String(30, "-") & vbCrLf
    reportText = reportText & "Document: " & ActiveDocument.Name & vbCrLf
    reportText = reportText & "Lists processed: " & listBlockCount & vbCrLf
    reportText = reportText & "Items processed: " & listParaCount & vbCrLf
    reportText = reportText & "Template: " & selectedTemplate & vbCrLf
    reportText = reportText & "Formatting template: " & YesNoText(chkApplyTemplate.value) & vbCrLf
    reportText = reportText & "Punctuation: " & YesNoText(chkApplyPunctuation.value) & vbCrLf
    reportText = reportText & vbCrLf & "Processing completed successfully."

    txtReport.Text = reportText
    lblStatus.Caption = "Status: Processing completed"
    Exit Sub

ErrHandler:
    MsgBox "Error during processing: " & Err.Description, vbExclamation, "Error"
    lblStatus.Caption = "Status: Processing error"
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

Private Function IsWordListParagraph_UI(ByVal para As Paragraph) As Boolean
    On Error Resume Next
    IsWordListParagraph_UI = (para.Range.ListFormat.ListType <> wdListNoNumbering)
    On Error GoTo 0
End Function

Private Function YesNoText(ByVal value As Boolean) As String
    If value Then
        YesNoText = "Yes"
    Else
        YesNoText = "No"
    End If
End Function

