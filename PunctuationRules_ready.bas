Option Explicit

Public Sub ApplyPunctuationRules()
    Dim doc As Document
    Dim i As Long
    Dim fixCount As Long
    Dim listCount As Long
    Dim totalParas As Long

    Set doc = ActiveDocument
    totalParas = doc.Paragraphs.Count
    fixCount = 0
    listCount = 0

    i = 1
    Do While i <= totalParas
        If IsWordListParagraph(doc.Paragraphs(i)) Then
            listCount = listCount + 1
            ProcessListBlock doc, i, fixCount
        Else
            i = i + 1
        End If
    Loop

    If listCount = 0 Then
        MsgBox "No Word lists found.", vbInformation, "PunctuationRules"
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

    For i = startIndex + 1 To doc.Paragraphs.Count
        If Not IsWordListParagraph(doc.Paragraphs(i)) Then Exit For
        FindListBlockEnd = i
    Next i
End Function

Private Function NormalizeParagraphEnding(ByVal para As Paragraph, ByVal needChar As String) As Boolean
    Dim rng As Range
    Dim textWithoutMark As String
    Dim trimmedText As String
    Dim punctLen As Long
    Dim endRng As Range
    Dim cleanText As String

    Set rng = para.Range.Duplicate
    rng.End = rng.End - 1

    textWithoutMark = rng.Text
    trimmedText = Trim$(Replace(textWithoutMark, vbCr, ""))

    If Len(trimmedText) = 0 Then
        NormalizeParagraphEnding = False
        Exit Function
    End If

    cleanText = RemoveTrailingSpacesAndPunctuation(textWithoutMark)

    If cleanText & needChar = textWithoutMark Then
        NormalizeParagraphEnding = False
        Exit Function
    End If

    rng.Text = cleanText & needChar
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

Private Function GetTrailingPunctuationLength(ByVal s As String) As Long
    Dim i As Long
    Dim ch As String

    i = Len(s)
    Do While i > 0
        ch = Mid$(s, i, 1)
        If ch = "." Or ch = ";" Or ch = "," Or ch = ":" Or ch = "!" Or ch = "?" Then
            GetTrailingPunctuationLength = GetTrailingPunctuationLength + 1
            i = i - 1
        ElseIf ch = " " Or ch = vbTab Then
            i = i - 1
        Else
            Exit Do
        End If
    Loop
End Function

Private Function IsWordListParagraph(ByVal para As Paragraph) As Boolean
    IsWordListParagraph = (para.Range.ListFormat.ListType <> wdListNoNumbering)
End Function

Private Function GetListLevel(ByVal para As Paragraph) As Long
    On Error Resume Next
    GetListLevel = para.Range.ListFormat.ListLevelNumber
    If Err.Number <> 0 Then
        GetListLevel = 1
        Err.Clear
    End If
    On Error GoTo 0
End Function