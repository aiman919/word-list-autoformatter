Option Explicit

Private Type TemplateSettings
    LeftIndentCm As Single
    HangingIndentCm As Single
    FontSize As Single
    FontName As String
    LineSpacingRule As WdLineSpacing
    SpaceBeforePt As Single
    SpaceAfterPt As Single
End Type

Public Sub ApplyTemplate(ByVal templateName As String)
    Dim doc As Document
    Dim para As Paragraph
    Dim settings As TemplateSettings
    Dim count As Long

    Set doc = ActiveDocument

    If Not TryGetTemplateSettings(templateName, settings) Then
        MsgBox "Unknown template: " & templateName, vbExclamation, "ApplyTemplate"
        Exit Sub
    End If

    count = 0

    For Each para In doc.Paragraphs
        If IsWordListParagraph(para) Then
            ApplySettingsToParagraph para, settings
            count = count + 1
        End If
    Next para

    MsgBox "Template '" & templateName & "' applied successfully." & vbCrLf & _
           "Formatted list paragraphs: " & count, vbInformation, "ApplyTemplate"
End Sub

Public Sub ApplyGOST_7_32()
    ApplyTemplate "GOST_7_32"
End Sub

Public Sub ApplyGOST_19_106()
    ApplyTemplate "GOST_19_106"
End Sub

Private Function TryGetTemplateSettings(ByVal templateName As String, ByRef settings As TemplateSettings) As Boolean
    Select Case UCase$(templateName)
        Case "GOST_7_32"
            settings.LeftIndentCm = 1.25
            settings.HangingIndentCm = 0.5
            settings.FontSize = 14
            settings.FontName = "Times New Roman"
            settings.LineSpacingRule = wdLineSpace1pt5
            settings.SpaceBeforePt = 0
            settings.SpaceAfterPt = 0
            TryGetTemplateSettings = True

        Case "GOST_19_106"
            settings.LeftIndentCm = 1
            settings.HangingIndentCm = 0.5
            settings.FontSize = 12
            settings.FontName = "Times New Roman"
            settings.LineSpacingRule = wdLineSpaceSingle
            settings.SpaceBeforePt = 0
            settings.SpaceAfterPt = 0
            TryGetTemplateSettings = True

        Case Else
            TryGetTemplateSettings = False
    End Select
End Function

Private Sub ApplySettingsToParagraph(ByVal para As Paragraph, ByRef settings As TemplateSettings)
    Dim pf As ParagraphFormat
    Dim levelNumber As Long
    Dim levelOffsetPt As Single

    levelNumber = 1
    On Error Resume Next
    levelNumber = para.Range.ListFormat.ListLevelNumber
    On Error GoTo 0
    If levelNumber < 1 Then levelNumber = 1

    levelOffsetPt = CentimetersToPoints(0.75) * (levelNumber - 1)

    Set pf = para.Range.ParagraphFormat
    With pf
        .LeftIndent = CentimetersToPoints(settings.LeftIndentCm) + levelOffsetPt
        .FirstLineIndent = -CentimetersToPoints(settings.HangingIndentCm)
        .SpaceBefore = settings.SpaceBeforePt
        .SpaceAfter = settings.SpaceAfterPt
        .LineSpacingRule = settings.LineSpacingRule
    End With

    With para.Range.Font
        .Name = settings.FontName
        .Size = settings.FontSize
    End With
End Sub

Private Function IsWordListParagraph(ByVal para As Paragraph) As Boolean
    IsWordListParagraph = (para.Range.ListFormat.ListType <> wdListNoNumbering)
End Function