Attribute VB_Name = "modApplyTemplate"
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
    Dim paraIndex As Long
    Dim settings As TemplateSettings
    Dim count As Long
    Dim totalParas As Long

    Set doc = ActiveDocument

    If Not TryGetTemplateSettings(templateName, settings) Then
        MsgBox "Unknown template: " & templateName, vbExclamation, "ApplyTemplate"
        Exit Sub
    End If

    count = 0
    totalParas = doc.Paragraphs.count
    paraIndex = 1

    Do While paraIndex <= totalParas
        If IsBulletListParagraph(doc.Paragraphs(paraIndex)) Then
            ApplyBulletListBlock doc, paraIndex, settings, count

        ElseIf IsNumberedListParagraph(doc.Paragraphs(paraIndex)) Then
            ApplyNumberedListBlock doc, paraIndex, settings, count

        Else
            paraIndex = paraIndex + 1
        End If
    Loop

    MsgBox "Template '" & templateName & "' applied successfully." & vbCrLf & _
           "Formatted list paragraphs: " & count, vbInformation, "ApplyTemplate"
End Sub

Public Sub ApplyGOST_7_32()
    ApplyTemplate "GOST_7_32"
End Sub

Public Sub ApplyGOST_19_106()
    ApplyTemplate "GOST_19_106"
End Sub

Private Sub ApplyBulletListBlock(ByVal doc As Document, ByRef startIndex As Long, ByRef settings As TemplateSettings, ByRef count As Long)
    Dim endIndex As Long
    Dim j As Long

    endIndex = FindBulletListBlockEnd(doc, startIndex)

    For j = startIndex To endIndex
        ApplySettingsToBulletParagraph doc.Paragraphs(j), settings
        count = count + 1
    Next j

    startIndex = endIndex + 1
End Sub

Private Sub ApplyNumberedListBlock(ByVal doc As Document, ByRef startIndex As Long, ByRef settings As TemplateSettings, ByRef count As Long)
    Dim endIndex As Long
    Dim j As Long
    Dim itemIndex As Long

    endIndex = FindNumberedListBlockEnd(doc, startIndex)
    itemIndex = 1

    For j = startIndex To endIndex
        ApplySettingsToNumberedParagraph doc.Paragraphs(j), settings, CStr(itemIndex)
        count = count + 1
        itemIndex = itemIndex + 1
    Next j

    startIndex = endIndex + 1
End Sub

Private Function FindBulletListBlockEnd(ByVal doc As Document, ByVal startIndex As Long) As Long
    Dim i As Long

    FindBulletListBlockEnd = startIndex

    For i = startIndex + 1 To doc.Paragraphs.count
        If Not IsBulletListParagraph(doc.Paragraphs(i)) Then Exit For
        FindBulletListBlockEnd = i
    Next i
End Function

Private Function FindNumberedListBlockEnd(ByVal doc As Document, ByVal startIndex As Long) As Long
    Dim i As Long

    FindNumberedListBlockEnd = startIndex

    For i = startIndex + 1 To doc.Paragraphs.count
        If Not IsNumberedListParagraph(doc.Paragraphs(i)) Then Exit For
        FindNumberedListBlockEnd = i
    Next i
End Function

Private Sub ApplySettingsToBulletParagraph(ByVal para As Paragraph, ByRef settings As TemplateSettings)
    Dim pf As ParagraphFormat
    Dim levelNumber As Long
    Dim levelOffsetPt As Single
    Dim rng As Range
    Dim txt As String

    levelNumber = 1
    On Error Resume Next
    levelNumber = para.Range.ListFormat.ListLevelNumber
    On Error GoTo 0
    If levelNumber < 1 Then levelNumber = 1

    levelOffsetPt = Application.CentimetersToPoints(0.75) * (levelNumber - 1)

    On Error Resume Next
    para.Range.ListFormat.RemoveNumbers NumberType:=wdNumberParagraph
    On Error GoTo 0

    Set rng = para.Range.Duplicate
    rng.End = rng.End - 1
    txt = Trim$(rng.Text)

    txt = RemoveLeadingListMarker(txt)

    rng.Text = "- " & txt

    Set pf = para.Range.ParagraphFormat
    With pf
        .LeftIndent = Application.CentimetersToPoints(settings.LeftIndentCm) + levelOffsetPt
        .FirstLineIndent = -Application.CentimetersToPoints(settings.HangingIndentCm)
        .spaceBefore = settings.SpaceBeforePt
        .spaceAfter = settings.SpaceAfterPt
        .LineSpacingRule = settings.LineSpacingRule
    End With

    With para.Range.Font
        .Name = settings.FontName
        .Size = settings.FontSize
    End With
End Sub

Private Sub ApplySettingsToNumberedParagraph(ByVal para As Paragraph, ByRef settings As TemplateSettings, ByVal itemNumber As String)
    Dim pf As ParagraphFormat
    Dim levelNumber As Long
    Dim levelOffsetPt As Single
    Dim rng As Range
    Dim txt As String

    levelNumber = 1

    On Error Resume Next
    levelNumber = para.Range.ListFormat.ListLevelNumber
    On Error GoTo 0

    If levelNumber < 1 Then levelNumber = 1

    levelOffsetPt = Application.CentimetersToPoints(0.75) * (levelNumber - 1)

    Set rng = para.Range.Duplicate
    rng.End = rng.End - 1
    txt = Trim$(rng.Text)

    txt = RemoveLeadingNumberMarker(txt)

    On Error Resume Next
    para.Range.ListFormat.RemoveNumbers NumberType:=wdNumberParagraph
    On Error GoTo 0

    rng.Text = itemNumber & ") " & txt

    Set pf = para.Range.ParagraphFormat
    With pf
        .LeftIndent = Application.CentimetersToPoints(settings.LeftIndentCm) + levelOffsetPt
        .FirstLineIndent = -Application.CentimetersToPoints(settings.HangingIndentCm)
        .spaceBefore = settings.SpaceBeforePt
        .spaceAfter = settings.SpaceAfterPt
        .LineSpacingRule = settings.LineSpacingRule
    End With

    With para.Range.Font
        .Name = settings.FontName
        .Size = settings.FontSize
    End With
End Sub

Private Function RemoveLeadingListMarker(ByVal s As String) As String
    s = Trim$(s)

    Do While Len(s) > 0
        If Left$(s, 1) = "•" Or Left$(s, 1) = "-" Or Left$(s, 1) = "–" Or Left$(s, 1) = "—" Then
            s = Trim$(Mid$(s, 2))
        Else
            Exit Do
        End If
    Loop

    RemoveLeadingListMarker = s
End Function

Private Function RemoveLeadingNumberMarker(ByVal s As String) As String
    Dim i As Long
    Dim ch As String

    s = Trim$(s)
    i = 1

    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[0-9]" Or ch = "." Then
            i = i + 1
        Else
            Exit Do
        End If
    Loop

    If i <= Len(s) Then
        If Mid$(s, i, 1) = "." Or Mid$(s, i, 1) = ")" Then
            i = i + 1
        End If
    End If

    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If ch = " " Or ch = vbTab Then
            i = i + 1
        Else
            Exit Do
        End If
    Loop

    RemoveLeadingNumberMarker = Mid$(s, i)
End Function

Private Function IsBulletListParagraph(ByVal para As Paragraph) As Boolean
    On Error Resume Next
    IsBulletListParagraph = (para.Range.ListFormat.ListType = wdListBullet)
    On Error GoTo 0
End Function

Private Function IsNumberedListParagraph(ByVal para As Paragraph) As Boolean
    On Error Resume Next
    IsNumberedListParagraph = _
        (para.Range.ListFormat.ListType = wdListSimpleNumbering) Or _
        (para.Range.ListFormat.ListType = wdListOutlineNumbering) Or _
        (para.Range.ListFormat.ListType = wdListMixedNumbering)
    On Error GoTo 0
End Function

Private Function IsWordListParagraph(ByVal para As Paragraph) As Boolean
    IsWordListParagraph = (para.Range.ListFormat.ListType <> wdListNoNumbering)
End Function

Private Function TryGetTemplateSettings(ByVal templateName As String, ByRef settings As TemplateSettings) As Boolean
    Select Case UCase$(templateName)
        Case "GOST_7_32"
            With settings
                .LeftIndentCm = 1.25
                .HangingIndentCm = 0.63
                .FontSize = 14
                .FontName = "Times New Roman"
                .LineSpacingRule = wdLineSpaceSingle
                .SpaceBeforePt = 0
                .SpaceAfterPt = 0
            End With
            TryGetTemplateSettings = True

        Case "GOST_19_106"
            With settings
                .LeftIndentCm = 1.25
                .HangingIndentCm = 0.63
                .FontSize = 14
                .FontName = "Times New Roman"
                .LineSpacingRule = wdLineSpaceSingle
                .SpaceBeforePt = 0
                .SpaceAfterPt = 0
            End With
            TryGetTemplateSettings = True

        Case Else
            TryGetTemplateSettings = False
    End Select
End Function

