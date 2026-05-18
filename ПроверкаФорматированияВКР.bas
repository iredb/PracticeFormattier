Option Explicit

Const MaxPreviewLength As Long = 80
Const ReferencesHeadingText As String = "СПИСОК ЛИТЕРАТУРЫ"
Const PageNumberArabic As Long = 0
Dim stopCheckingAfterReferences As Boolean

' ==========================================================
' ENTRY POINT
' ==========================================================

Public Sub ValidateReportFormatting()

    Dim sourceDocument As Document
    Dim validationOutput As String
    Dim reportDocument As Document
    Dim reportRange As Range

    Set sourceDocument = ActiveDocument
    sourceDocument.Repaginate
    validationOutput = ""

    On Error GoTo ValidationErrorHandler

    Call CheckPageSetupParameters(sourceDocument, validationOutput)
    Call CheckPageNumbering(sourceDocument, validationOutput)
    Call CheckParagraphFormattingRules(sourceDocument, validationOutput)
    Call CheckForbiddenBoldUsage(sourceDocument, validationOutput)
    Call CheckReferencesHeadingStyle(sourceDocument, validationOutput)
    Call CheckFiguresAndTables(sourceDocument, validationOutput)

    Set reportDocument = Documents.Add
    Set reportRange = reportDocument.Range

    reportRange.text = _
        "Report Formatting Validation" & vbCrLf & _
        String(50, "-") & vbCrLf & vbCrLf & _
        "Source document: " & sourceDocument.Name & vbCrLf & _
        "Validation date: " & Format(Now, "dd.mm.yyyy HH:MM") & vbCrLf

    If validationOutput = "" Then

        reportRange.InsertAfter vbCrLf & "No issues found." & vbCrLf

    Else
        Dim issueLines() As String
        Dim issueIndex As Long
        Dim nonEmptyIssueCount As Long
        Dim enumerationNumber As Long

        issueLines = Split(validationOutput, vbCrLf)

        For issueIndex = LBound(issueLines) To UBound(issueLines)
            If Trim$(issueLines(issueIndex)) <> "" Then _
                nonEmptyIssueCount = nonEmptyIssueCount + 1
        Next issueIndex

        reportRange.InsertAfter _
            "Total violations: " & nonEmptyIssueCount & vbCrLf & vbCrLf

        For issueIndex = LBound(issueLines) To UBound(issueLines)
            If Trim$(issueLines(issueIndex)) <> "" Then
                enumerationNumber = enumerationNumber + 1
                reportRange.Collapse wdCollapseEnd
                reportRange.InsertAfter _
                    CStr(enumerationNumber) & ". " & issueLines(issueIndex) & vbCrLf
            End If
        Next issueIndex
    End If

    reportDocument.Activate
    Exit Sub

ValidationErrorHandler:
    MsgBox "Error occurred: " & Err.description, vbCritical, "Validation Error"
End Sub

' ==========================================================
' UTILITIES
' ==========================================================

Private Function ParagraphContainsPageBreak(ByVal paragraphRange As Range) As Boolean
    ParagraphContainsPageBreak = InStr(paragraphRange.Text, Chr(12)) > 0
End Function

Private Function ParagraphContainsFormula(ByVal paragraphRange As Range) As Boolean
    ParagraphContainsFormula = (paragraphRange.OMaths.Count > 0)
End Function

Private Function IsObjectCaption(ByVal paragraphObject As Paragraph) As Boolean
    On Error Resume Next
    IsObjectCaption = (paragraphObject.Style.BuiltIn = wdStyleCaption)
    On Error GoTo 0
End Function

Private Function IsFigureCaption(ByVal paragraphObject As Paragraph) As Boolean

    On Error Resume Next

    If paragraphObject.Previous Is Nothing Then
        IsFigureCaption = False
        Exit Function
    End If

    If paragraphObject.Previous.Range.InlineShapes.Count > 0 Then
        IsFigureCaption = True
        Exit Function
    End If

    IsFigureCaption = False

    On Error GoTo 0
End Function

Private Sub AppendIssue(ByRef validationOutput As String, ByVal message As String)
    If validationOutput <> "" Then validationOutput = validationOutput & vbCrLf
    validationOutput = validationOutput & message
End Sub

Private Function NormalizeParagraphText(ByVal paragraphText As String) As String

    paragraphText = Replace$(paragraphText, vbCr, " ")
    paragraphText = Replace$(paragraphText, vbLf, " ")
    paragraphText = Replace$(paragraphText, vbTab, " ")
    paragraphText = Trim$(paragraphText)

    If Len(paragraphText) > MaxPreviewLength Then
        paragraphText = Left$(paragraphText, MaxPreviewLength) & "..."
    End If

    NormalizeParagraphText = paragraphText
End Function

Private Sub AddParagraphIssue(ByRef validationOutput As String, _
                              ByVal pageNumber As Long, _
                              ByVal paragraphIndex As Long, _
                              ByVal paragraphText As String, _
                              ByVal message As String)

    Dim preview As String
    preview = NormalizeParagraphText(paragraphText)

    Call AppendIssue(validationOutput, _
        "Page " & pageNumber & _
        ", paragraph " & paragraphIndex & _
        ": " & message & _
        " Text: """ & preview & """")
End Sub

' ==========================================================
' VIOLATION MARKING INSIDE DOCUMENT
' ==========================================================

Private Sub AppendViolationLabel(ByRef violationLabels As String, ByVal labelText As String)
    violationLabels = violationLabels & "[" & labelText & "]"
End Sub

Private Sub FlagParagraphViolation(ByVal paragraphRange As Range, ByVal violationLabels As String)

    If violationLabels = "" Then Exit Sub

    Dim highlightRange As Range
    Dim insertRange As Range

    Set highlightRange = paragraphRange
    highlightRange.HighlightColorIndex = wdYellow

    Set insertRange = paragraphRange
    insertRange.MoveEnd wdCharacter, -1
    insertRange.Collapse wdCollapseEnd

    insertRange.InsertAfter " " & violationLabels
End Sub

' ==========================================================
' PAGE SETUP CHECK
' ==========================================================

Private Sub CheckPageSetupParameters(ByVal targetDocument As Document, _
                                     ByRef validationOutput As String)

    Dim pageSetupObject As PageSetup
    Const tolerance As Single = 1 ' пунктов

    Set pageSetupObject = targetDocument.PageSetup

    If pageSetupObject.PaperSize <> wdPaperA4 Then
        Call AppendIssue(validationOutput, "Paper size must be A4.")
    End If

    If pageSetupObject.Orientation <> wdOrientPortrait Then
        Call AppendIssue(validationOutput, "Page orientation must be portrait.")
    End If

    Dim leftMarginPoints As Single: leftMarginPoints = CentimetersToPoints(3.0)   ' 30 мм = 3 см
    Dim rightMarginPoints As Single: rightMarginPoints = CentimetersToPoints(1.0) ' 10 мм = 1 см
    Dim topMarginPoints As Single: topMarginPoints = CentimetersToPoints(1.5)    ' 15 мм = 1.5 см
    Dim bottomMarginPoints As Single: bottomMarginPoints = CentimetersToPoints(2.0) ' 20 мм = 2 см

    If Abs(pageSetupObject.LeftMargin - leftMarginPoints) > tolerance Then
        Call AppendIssue(validationOutput, "Left margin must be 30 mm.")
    End If
    If Abs(pageSetupObject.RightMargin - rightMarginPoints) > tolerance Then
        Call AppendIssue(validationOutput, "Right margin must be 10 mm.")
    End If
    If Abs(pageSetupObject.TopMargin - topMarginPoints) > tolerance Then
        Call AppendIssue(validationOutput, "Top margin must be 15 mm.")
    End If
    If Abs(pageSetupObject.BottomMargin - bottomMarginPoints) > tolerance Then
        Call AppendIssue(validationOutput, "Bottom margin must be 20 mm.")
    End If
End Sub

' ==========================================================
' PAGE NUMBERING CHECK
' ==========================================================

Private Sub CheckPageNumbering(ByVal targetDocument As Document, _
                               ByRef validationOutput As String)

    Dim documentSection As Section
    Dim firstSection As Section
    Dim pageNumbersExist As Boolean
    Dim pageNumbersCollection As PageNumbers

    Set firstSection = targetDocument.Sections(1)

    For Each documentSection In targetDocument.Sections
        If documentSection.Footers(wdHeaderFooterPrimary).PageNumbers.Count > 0 _
           Or documentSection.Headers(wdHeaderFooterPrimary).PageNumbers.Count > 0 Then
            pageNumbersExist = True
            Exit For
        End If
    Next documentSection

    If Not pageNumbersExist Then
        Call AppendIssue(validationOutput, "Page numbering not found.")
        Exit Sub
    End If

    If Not firstSection.PageSetup.DifferentFirstPageHeaderFooter Then
        Call AppendIssue(validationOutput, _
            "First page must not show page number (DifferentFirstPageHeaderFooter).")
    End If

    Set pageNumbersCollection = firstSection.Footers(wdHeaderFooterPrimary).PageNumbers
    If Not pageNumbersCollection Is Nothing Then   ' <--- главное исправление
        If pageNumbersCollection.Count > 0 Then
            If pageNumbersCollection.NumberStyle <> PageNumberArabic Then
                Call AppendIssue(validationOutput, "Page numbers must be Arabic numerals.")
            End If
        End If
    End If
End Sub

' ==========================================================
' PARAGRAPH FORMAT CHECK
' ==========================================================

Private Sub CheckParagraphFormattingRules(ByVal targetDocument As Document, _
                                          ByRef validationOutput As String)

    Dim mainTextStoryRange As Range
    Dim currentParagraph As Paragraph
    Dim paragraphRange As Range
    Dim paragraphIndex As Long
    Dim pageNumber As Long
    Dim paragraphText As String
    Dim styleName As String
    Dim sampleCharacterRange As Range
    Dim fontSizeValue As Single
    Dim violationLabelsString As String
    Dim isHeadingParagraph As Boolean
    Dim isCaptionParagraph As Boolean
    Dim requiredFirstLineIndentPoints As Single

    Const FIRST_LINE_INDENT_CENTIMETERS As Double = 1.25
    requiredFirstLineIndentPoints = CentimetersToPoints(FIRST_LINE_INDENT_CENTIMETERS)

    Set mainTextStoryRange = targetDocument.StoryRanges(wdMainTextStory)
    paragraphIndex = 0

    For Each currentParagraph In mainTextStoryRange.Paragraphs
        If stopCheckingAfterReferences Then Exit Sub
        paragraphIndex = paragraphIndex + 1
        Set paragraphRange = currentParagraph.Range
        violationLabelsString = ""

        If ParagraphContainsPageBreak(paragraphRange) Then GoTo NextParagraph
        If IsObjectCaption(currentParagraph) Then GoTo NextParagraph
        If paragraphRange.InlineShapes.Count > 0 Then GoTo NextParagraph
        If ParagraphContainsFormula(paragraphRange) Then GoTo NextParagraph
        If IsFigureCaption(currentParagraph) Then GoTo NextParagraph
        If paragraphRange.Information(wdWithInTable) <> 0 Then GoTo NextParagraph

        paragraphText = Trim(Replace(paragraphRange.Text, Chr(160), " "))
        If paragraphText = "" Then GoTo NextParagraph

        pageNumber = paragraphRange.Information(wdActiveEndAdjustedPageNumber)
        If pageNumber = 1 Then GoTo NextParagraph

        styleName = LCase(currentParagraph.Style.NameLocal)
        isHeadingParagraph = (InStr(styleName, "heading") > 0)
        isCaptionParagraph = (LCase(currentParagraph.Style.NameLocal) = "caption")

        If paragraphRange.Words.Count > 0 Then
            Set sampleCharacterRange = paragraphRange.Words(1)
        Else
            Set sampleCharacterRange = paragraphRange
        End If

        If InStr(LCase(sampleCharacterRange.Font.Name), "times new roman") = 0 Then
            Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                   paragraphText, "Font must be Times New Roman.")
            AppendViolationLabel violationLabelsString, "WrongFont"
        End If

        fontSizeValue = sampleCharacterRange.Font.Size
        If isCaptionParagraph Then
            If fontSizeValue < 11.5 Or fontSizeValue > 12.5 Then
                Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                       paragraphText, "Caption font size must be 12 pt.")
                AppendViolationLabel violationLabelsString, "CaptionFontSize"
            End If
        Else
            If fontSizeValue < 13.5 Or fontSizeValue > 14.5 Then
                Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                       paragraphText, "Font size must be 14 pt.")
                AppendViolationLabel violationLabelsString, "WrongFontSize"
            End If
        End If

        If currentParagraph.LineSpacingRule <> wdLineSpace1pt5 Then
            Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                   paragraphText, "Line spacing must be 1.5.")
            AppendViolationLabel violationLabelsString, "WrongSpacing"
        End If

        If currentParagraph.LeftIndent > 1 Or currentParagraph.RightIndent > 1 Then
            Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                   paragraphText, "Left/right indent must be 0 cm.")
            AppendViolationLabel violationLabelsString, "IndentLeftRight"
        End If

        If Not isHeadingParagraph And Not isCaptionParagraph Then
            If Abs(currentParagraph.FirstLineIndent - requiredFirstLineIndentPoints) > 3 Then
                Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                       paragraphText, "First-line indent must be 1.25 cm.")
                AppendViolationLabel violationLabelsString, "WrongFirstIndent"
            End If
        End If

        If isHeadingParagraph Then
            If currentParagraph.Alignment <> wdAlignParagraphCenter Then
                Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                       paragraphText, "Heading must be centered.")
                AppendViolationLabel violationLabelsString, "HeadingNotCentered"
            End If
            If Right(Trim(paragraphText), 1) = "." Then
                Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                       paragraphText, "Heading must not end with a dot.")
                AppendViolationLabel violationLabelsString, "HeadingEndsWithDot"
            End If
            If paragraphText <> UCase(paragraphText) Then
                Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                       paragraphText, "Heading must be in uppercase.")
                AppendViolationLabel violationLabelsString, "HeadingNotUppercase"
            End If
            If paragraphRange.Font.Underline <> wdUnderlineNone Then
                Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                       paragraphText, "Heading must not be underlined.")
                AppendViolationLabel violationLabelsString, "HeadingUnderline"
            End If
            If InStr(paragraphText, "-") > 0 Then
                Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                       paragraphText, "Heading should not contain hyphens (word breaks).")
                AppendViolationLabel violationLabelsString, "HeadingContainsHyphen"
            End If
        Else
            If currentParagraph.Alignment <> wdAlignParagraphJustify Then
                Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                       paragraphText, "Paragraph must be justified.")
                AppendViolationLabel violationLabelsString, "NotJustified"
            End If
        End If

        Call FlagParagraphViolation(paragraphRange, violationLabelsString)
NextParagraph:
    Next currentParagraph
End Sub

' ==========================================================
' BOLD CHECK
' ==========================================================

Private Sub CheckForbiddenBoldUsage(ByVal targetDocument As Document, _
                                    ByRef validationOutput As String)

    Dim documentStory As Range
    Dim paragraphObject As paragraph
    Dim paragraphRange As Range
    Dim paragraphIndex As Long

    Set documentStory = targetDocument.StoryRanges(wdMainTextStory)

    For Each paragraphObject In documentStory.Paragraphs
        If stopCheckingAfterReferences Then Exit Sub
        paragraphIndex = paragraphIndex + 1
        Set paragraphRange = paragraphObject.Range

        Dim paragraphText As String
        Dim pageNumber As Long
        Dim styleName As String
        Dim violationLabels As String
        Dim charIndex As Long

        violationLabels = ""
        paragraphText = Trim$(paragraphRange.text)
        If IsObjectCaption(paragraphObject) Then GoTo NextParagraph
        If IsFigureCaption(paragraphObject) Then GoTo NextParagraph
        If LCase(paragraphObject.Style.NameLocal) = "caption" Then GoTo NextParagraph
        If ParagraphContainsFormula(paragraphRange) Then GoTo NextParagraph
        If IsObjectCaption(paragraphObject) Then GoTo NextParagraph

        If paragraphText = "" Then GoTo NextParagraph

        pageNumber = paragraphRange.Information(wdActiveEndAdjustedPageNumber)
        If pageNumber = 1 Then GoTo NextParagraph

        styleName = LCase$(paragraphObject.Style.NameLocal)
        If InStr(LCase$(styleName), "heading") > 0 Or InStr(styleName, "heading") > 0 Then _
            GoTo NextParagraph

        For charIndex = 1 To paragraphRange.Characters.count
            If paragraphRange.Characters(charIndex).Font.Bold = True Then

                Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                       paragraphText, "Bold text is forbidden outside headings.")
                Call AppendViolationLabel(violationLabels, "ForbiddenBold")

                Exit For
            End If
        Next charIndex

        Call FlagParagraphViolation(paragraphRange, violationLabels)

NextParagraph:
    Next paragraphObject
End Sub

' ==========================================================
' FIGURES AND TABLES CHECK
' ==========================================================

Private Sub CheckFiguresAndTables(ByVal targetDocument As Document, _
                                  ByRef validationOutput As String)

    Dim rngStory As Range
    Dim shp As InlineShape
    Dim tbl As Table
    Dim paraNext As Paragraph
    Dim paraPrev As Paragraph
    Dim pageNum As Long
    Dim captionText As String
    Dim violationLabels As String
    If stopCheckingAfterReferences Then Exit Sub
    ' Проверка рисунков
    For Each rngStory In targetDocument.StoryRanges
        For Each shp In rngStory.InlineShapes
            If shp.Type = wdInlineShapePicture Then
                Set paraNext = shp.Range.Next(wdParagraph, 1)
                If Not paraNext Is Nothing Then
                    captionText = Trim(paraNext.Range.Text)
                    pageNum = paraNext.Range.Information(wdActiveEndAdjustedPageNumber)
                    violationLabels = ""
                    
                    If InStr(1, LCase(captionText), "рисунок", vbTextCompare) = 0 And _
                       LCase(paraNext.Style.NameLocal) <> "caption" Then
                        Call AddParagraphIssue(validationOutput, pageNum, 0, _
                                               captionText, "Figure must have a caption with 'Рисунок X'.")
                        AppendViolationLabel violationLabels, "MissingFigureCaption"
                    Else
                        ' Проверка шрифта подписи 12 pt
                        If paraNext.Range.Font.Size < 11.5 Or paraNext.Range.Font.Size > 12.5 Then
                            Call AddParagraphIssue(validationOutput, pageNum, 0, _
                                                   captionText, "Figure caption font must be 12 pt.")
                            AppendViolationLabel violationLabels, "FigureCaptionFont"
                        End If
                    End If
                    If violationLabels <> "" Then
                        Call FlagParagraphViolation(paraNext.Range, violationLabels)
                    End If
                End If
            End If
        Next shp
    Next rngStory

    ' Проверка таблиц
    Dim tblIndex As Long
    For Each rngStory In targetDocument.StoryRanges
        For Each tbl In rngStory.Tables
            Set paraPrev = tbl.Range.Previous(wdParagraph, 1)
            If Not paraPrev Is Nothing Then
                captionText = Trim(paraPrev.Range.Text)
                pageNum = paraPrev.Range.Information(wdActiveEndAdjustedPageNumber)
                violationLabels = ""
                
                If InStr(1, LCase(captionText), "таблица", vbTextCompare) = 0 Then
                    Call AddParagraphIssue(validationOutput, pageNum, 0, _
                                           captionText, "Table must have a caption with 'Таблица X' above it.")
                    AppendViolationLabel violationLabels, "MissingTableCaption"
                    Call FlagParagraphViolation(paraPrev.Range, violationLabels)
                End If
            End If
        Next tbl
    Next rngStory
End Sub

' ==========================================================
' REFERENCES HEADING CHECK
' ==========================================================

Private Sub CheckReferencesHeadingStyle(ByVal targetDocument As Document, _
                                        ByRef validationOutput As String)

    Dim documentStory As Range
    Dim paragraphObject As Paragraph
    Dim paragraphRange As Range
    Dim paragraphIndex As Long
    Dim headingFound As Boolean

    Set documentStory = targetDocument.StoryRanges(wdMainTextStory)

    For Each paragraphObject In documentStory.Paragraphs
        paragraphIndex = paragraphIndex + 1
        Set paragraphRange = paragraphObject.Range

        Dim paragraphText As String
        Dim styleName As String
        Dim pageNumber As Long
        Dim violationLabels As String

        violationLabels = ""
        paragraphText = Trim$(paragraphRange.Text)
        paragraphText = Replace$(paragraphText, Chr(160), " ")
        paragraphText = Trim$(paragraphText)

        If InStr(1, paragraphText, ReferencesHeadingText, vbTextCompare) > 0 Then

            styleName = LCase(paragraphObject.Style.NameLocal)
            pageNumber = paragraphRange.Information(wdActiveEndAdjustedPageNumber)

            If InStr(styleName, "heading") = 0 Then
                Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                       paragraphText, "Heading 'References' must use a heading style.")
                Call AppendViolationLabel(violationLabels, "WrongHeadingStyle")
            End If

            Call FlagParagraphViolation(paragraphRange, violationLabels)
            headingFound = True
            
            stopCheckingAfterReferences = True
            
            Exit For
        End If
    Next paragraphObject

    If Not headingFound Then
        Call AppendIssue(validationOutput, "References heading not found.")
    End If
End Sub


