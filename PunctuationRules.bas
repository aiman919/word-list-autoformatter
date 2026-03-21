Attribute VB_Name = "PunctuationRules"
Option Explicit

Public Sub ApplyPunctuationRules()
    Dim doc As Document
    Dim i As Long
    Dim fixCount As Long
    Dim listCount As Long
    Dim totalParas As Long

    Set doc = ActiveDocument
    totalParas = doc.Paragraphs.count
    fixCount = 0
    listCount = 0

    i = 1
    Do While i <= totalParas
        If IsCustomListParagraph(doc.Paragraphs(i)) Then
            listCount = listCount + 1
            ProcessListBlock doc, i, fixCount
        Else
            i = i + 1
        End If
    Loop

    If listCount = 0 Then
        MsgBox "No supported lists found.", vbInformation, "PunctuationRules"
        Exit Sub
    End If

    MsgBox "Punctuation rules applied successfully." & vbCrLf & _
           "Lists processed: " & listCount & vbCrLf & _
           "Items fixed: " & fixCount, vbInformation, "PunctuationRules"
End Sub

Private Sub ProcessListBlock(ByVal doc As Document, ByRef startIndex As Long, ByRef fixCount As Long)
    Dim endIndex As Long
    Dim j As Long
    Dim needChar As String

    endIndex = FindListBlockEnd(doc, startIndex)

    For j = startIndex To endIndex
        If j = endIndex Then
            needChar = "."
        Else
            needChar = ";"
        End If

        RemoveLeadingSpacesAndTabs doc.Paragraphs(j)

        If NormalizeParagraphEnding(doc.Paragraphs(j), needChar) Then
            fixCount = fixCount + 1
        End If
    Next j

    startIndex = endIndex + 1
End Sub

Private Function FindListBlockEnd(ByVal doc As Document, ByVal startIndex As Long) As Long
    Dim i As Long

    FindListBlockEnd = startIndex

    For i = startIndex + 1 To doc.Paragraphs.count
        If Not IsCustomListParagraph(doc.Paragraphs(i)) Then Exit For
        FindListBlockEnd = i
    Next i
End Function

Private Function NormalizeParagraphEnding(ByVal para As Paragraph, ByVal needChar As String) As Boolean
    Dim rng As Range
    Dim textWithoutMark As String
    Dim trimmedText As String
    Dim cleanText As String
    Dim prefix As String
    Dim bodyText As String
    Dim i As Long

    Set rng = para.Range.Duplicate
    rng.End = rng.End - 1

    textWithoutMark = rng.Text
    trimmedText = Trim$(Replace(textWithoutMark, vbCr, ""))

    If Len(trimmedText) = 0 Then
        NormalizeParagraphEnding = False
        Exit Function
    End If

    If Left$(trimmedText, 2) = "- " Then
        prefix = "- "
        bodyText = Mid$(trimmedText, 3)

    Else
        i = 1
        Do While i <= Len(trimmedText) And Mid$(trimmedText, i, 1) Like "[0-9]"
            i = i + 1
        Loop

        If i > 1 And i <= Len(trimmedText) Then
            If Mid$(trimmedText, i, 1) = ")" Then
                prefix = Left$(trimmedText, i) & " "
                bodyText = Mid$(trimmedText, i + 2)
            Else
                NormalizeParagraphEnding = False
                Exit Function
            End If
        Else
            NormalizeParagraphEnding = False
            Exit Function
        End If
    End If

    cleanText = RemoveTrailingSpacesAndPunctuation(bodyText)

    If prefix & cleanText & needChar = trimmedText Then
        NormalizeParagraphEnding = False
        Exit Function
    End If

    rng.Text = prefix & cleanText & needChar
    NormalizeParagraphEnding = True
End Function

Private Function RemoveTrailingSpacesAndPunctuation(ByVal s As String) As String
    Dim i As Long
    Dim ch As String

    i = Len(s)

    Do While i > 0
        ch = Mid$(s, i, 1)

        If ch = " " Or ch = vbTab Or ch = "." Or ch = ";" Or ch = "," Or _
           ch = ":" Or ch = "!" Or ch = "?" Then
            i = i - 1
        Else
            Exit Do
        End If
    Loop

    If i > 0 Then
        RemoveTrailingSpacesAndPunctuation = Left$(s, i)
    Else
        RemoveTrailingSpacesAndPunctuation = ""
    End If
End Function

Private Sub RemoveLeadingSpacesAndTabs(ByVal para As Paragraph)
    Dim rng As Range
    Dim txt As String
    Dim i As Long

    Set rng = para.Range.Duplicate
    rng.End = rng.End - 1

    txt = rng.Text

    i = 1
    Do While i <= Len(txt)
        If Mid$(txt, i, 1) = " " Or Mid$(txt, i, 1) = vbTab Then
            i = i + 1
        Else
            Exit Do
        End If
    Loop

    If i > 1 Then
        rng.Text = Mid$(txt, i)
    End If
End Sub

Private Function IsCustomListParagraph(ByVal para As Paragraph) As Boolean
    IsCustomListParagraph = IsDashListParagraph(para) Or IsNumberedBracketListParagraph(para)
End Function

Private Function IsDashListParagraph(ByVal para As Paragraph) As Boolean
    Dim txt As String

    txt = para.Range.Duplicate.Text
    txt = Replace(txt, vbCr, "")
    txt = LTrim$(txt)

    IsDashListParagraph = (Left$(txt, 2) = "- ")
End Function

Private Function IsNumberedBracketListParagraph(ByVal para As Paragraph) As Boolean
    Dim txt As String
    Dim i As Long

    txt = para.Range.Duplicate.Text
    txt = Replace(txt, vbCr, "")
    txt = LTrim$(txt)

    i = 1
    Do While i <= Len(txt) And Mid$(txt, i, 1) Like "[0-9]"
        i = i + 1
    Loop

    If i > 1 And i <= Len(txt) Then
        If Mid$(txt, i, 1) = ")" Then
            If i < Len(txt) And Mid$(txt, i + 1, 1) = " " Then
                IsNumberedBracketListParagraph = True
                Exit Function
            End If
        End If
    End If

    IsNumberedBracketListParagraph = False
End Function

