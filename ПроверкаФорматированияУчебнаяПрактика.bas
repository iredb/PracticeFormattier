Option Explicit

Const MaxPreviewLength As Long = 80
Const EnDashMarker As String = "– "
Const ReferencesHeadingText As String = "СПИСОК ЛИТЕРАТУРЫ"
Const PageNumberArabic As Long = 0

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

    Call CheckDocumentLength(sourceDocument, validationOutput)
    Call CheckPageSetupParameters(sourceDocument, validationOutput)
    Call CheckPageNumbering(sourceDocument, validationOutput)
    Call CheckParagraphFormattingRules(sourceDocument, validationOutput)
    Call CheckDashStyleLists(sourceDocument, validationOutput)
    Call CheckForbiddenBoldUsage(sourceDocument, validationOutput)
    Call CheckReferencesHeadingStyle(sourceDocument, validationOutput)

    Set reportDocument = Documents.Add
    Set reportRange = reportDocument.Range

    reportRange.text = _
        "Report Formatting Validation" & vbCrLf & _
        String(50, "-") & vbCrLf & vbCrLf & _
        "Source document: " & sourceDocument.Name & vbCrLf & _
        "Validation date: " & Format(Now, "dd.mm.yyyy HH:nn") & vbCrLf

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
' DOCUMENT LENGTH CHECK
' ==========================================================

Private Sub CheckDocumentLength(ByVal targetDocument As Document, _
                                ByRef validationOutput As String)

    Dim totalPageCount As Long
    totalPageCount = targetDocument.ComputeStatistics(wdStatisticPages)

    If totalPageCount < 10 Or totalPageCount > 15 Then
        Call AppendIssue(validationOutput, _
            "Document length must be from 10 to 15 pages. Current: " & totalPageCount & ".")
    End If
End Sub


' ==========================================================
' PAGE SETUP CHECK
' ==========================================================

Private Sub CheckPageSetupParameters(ByVal targetDocument As Document, _
                                     ByRef validationOutput As String)

    Dim pageSetupObject As pageSetup
    Dim requiredMargin As Single
    Const marginTolerance As Single = 1

    Set pageSetupObject = targetDocument.pageSetup
    requiredMargin = CentimetersToPoints(2)

    If pageSetupObject.PaperSize <> wdPaperA4 Then
        Call AppendIssue(validationOutput, "Paper size must be A4.")
    End If

    If pageSetupObject.Orientation <> wdOrientPortrait Then
        Call AppendIssue(validationOutput, "Page orientation must be portrait.")
    End If

    If Abs(pageSetupObject.TopMargin - requiredMargin) > marginTolerance _
        Or Abs(pageSetupObject.BottomMargin - requiredMargin) > marginTolerance _
        Or Abs(pageSetupObject.LeftMargin - requiredMargin) > marginTolerance _
        Or Abs(pageSetupObject.RightMargin - requiredMargin) > marginTolerance Then

        Call AppendIssue(validationOutput, _
            "Margins must be exactly 20 mm on all sides.")
    End If
End Sub

' ==========================================================
' PAGE NUMBERING CHECK
' ==========================================================

Private Sub CheckPageNumbering(ByVal targetDocument As Document, _
                               ByRef validationOutput As String)

    Dim documentSection As section
    Dim firstSection As section
    Dim pageNumbersExist As Boolean
    Dim pageNumbersCollection As PageNumbers

    Set firstSection = targetDocument.Sections(1)

    For Each documentSection In targetDocument.Sections
        If documentSection.Footers(wdHeaderFooterPrimary).PageNumbers.count > 0 _
           Or documentSection.Headers(wdHeaderFooterPrimary).PageNumbers.count > 0 Then

            pageNumbersExist = True
            Exit For
        End If
    Next documentSection

    If Not pageNumbersExist Then
        Call AppendIssue(validationOutput, "Page numbering not found.")
        Exit Sub
    End If

    If Not firstSection.pageSetup.DifferentFirstPageHeaderFooter Then
        Call AppendIssue(validationOutput, _
            "First page must not show page number (DifferentFirstPageHeaderFooter).")
    End If

    Set pageNumbersCollection = firstSection.Footers(wdHeaderFooterPrimary).PageNumbers

    If pageNumbersCollection.count > 0 Then
        If pageNumbersCollection.NumberStyle <> PageNumberArabic Then
            Call AppendIssue(validationOutput, "Page numbers must be Arabic numerals.")
        End If
    End If
End Sub

' ==========================================================
' PARAGRAPH FORMAT CHECK
' ==========================================================

Private Sub CheckParagraphFormattingRules(ByVal targetDocument As Document, _
                                          ByRef validationOutput As String)

    Dim documentStory As Range
    Dim paragraphObject As paragraph
    Dim paragraphRange As Range
    Dim paragraphIndex As Long

    Set documentStory = targetDocument.StoryRanges(wdMainTextStory)

    For Each paragraphObject In documentStory.Paragraphs

        paragraphIndex = paragraphIndex + 1
        Set paragraphRange = paragraphObject.Range

        Dim pageNumber As Long
        Dim paragraphText As String
        Dim styleName As String
        Dim sampleTextRange As Range
        Dim fontName As String
        Dim fontSize As Single
        Dim alignment As Long
        Dim spacingRule As Long
        Dim firstLineIndent As Single
        Dim isHeading As Boolean
        Dim violationLabels As String

        violationLabels = ""
        paragraphText = paragraphRange.text

        If ParagraphContainsPageBreak(paragraphRange) Then GoTo NextParagraph
        If IsObjectCaption(paragraphObject) Then GoTo NextParagraph
        If paragraphRange.InlineShapes.Count > 0 Then GoTo NextParagraph
        If ParagraphContainsFormula(paragraphRange) Then GoTo NextParagraph
        If IsFigureCaption(paragraphObject) Then GoTo NextParagraph

        If Trim$(Replace(paragraphText, Chr(160), "")) = "" Then GoTo NextParagraph

        pageNumber = paragraphRange.Information(wdActiveEndAdjustedPageNumber)
        If pageNumber = 1 Then GoTo NextParagraph

        ' If paragraphRange.Information(wdWithInTable) <> 0 Then GoTo NextParagraph

        styleName = LCase$(paragraphObject.Style.NameLocal)
        isHeading = (InStr(LCase$(styleName), "heading") > 0) _
                    Or (InStr(styleName, "heading") > 0)

        If paragraphRange.Words.count > 0 Then
            Set sampleTextRange = paragraphRange.Words(1)
        Else
            Set sampleTextRange = paragraphRange
        End If

        fontName = sampleTextRange.Font.Name
        fontSize = sampleTextRange.Font.size

        alignment = paragraphObject.alignment
        spacingRule = paragraphObject.LineSpacingRule
        firstLineIndent = paragraphObject.firstLineIndent

        ' FONT NAME
        If InStr(LCase$(fontName), "times new roman") = 0 Then
            Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                   paragraphText, "Font must be Times New Roman.")
            Call AppendViolationLabel(violationLabels, "WrongFont")
        End If

        ' FONT SIZE
        If fontSize < 12 Or fontSize > 14 Then
            Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                   paragraphText, "Font size must be from 12 to 14.")
            Call AppendViolationLabel(violationLabels, "WrongSize")
        End If

        ' LINE SPACING
        If spacingRule <> wdLineSpace1pt5 Then
            Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                   paragraphText, "Line spacing must be 1.5.")
            Call AppendViolationLabel(violationLabels, "WrongSpacing")
        End If

        If isHeading Then
            If pageNumber = 2 Then
                GoTo SkipJustificationCheck
            End If
        End If

        ' JUSTIFICATION
        If Not (isHeading And pageNumber = 2) Then
            If alignment <> wdAlignParagraphJustify Then
                Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                       paragraphText, "Paragraph must be justified.")
                Call AppendViolationLabel(violationLabels, "NotJustified")
            End If
        End If

        SkipJustificationCheck:

        ' FIRST LINE INDENT
        If Not isHeading Then
            If firstLineIndent <= 0 Then
                Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                       paragraphText, "First-line indent is missing.")
                Call AppendViolationLabel(violationLabels, "NoIndent")
            End If
        End If

        ' APPLY MARKING
        Call FlagParagraphViolation(paragraphRange, violationLabels)

NextParagraph:
    Next paragraphObject
End Sub

' ==========================================================
' LIST CHECK
' ==========================================================

Private Sub CheckDashStyleLists(ByVal targetDocument As Document, _
                                ByRef validationOutput As String)

    Dim documentStory As Range
    Dim paragraphObject As paragraph
    Dim paragraphRange As Range
    Dim paragraphIndex As Long
    Dim previousWasList As Boolean

    previousWasList = False
    Set documentStory = targetDocument.StoryRanges(wdMainTextStory)

    For Each paragraphObject In documentStory.Paragraphs

        paragraphIndex = paragraphIndex + 1
        Set paragraphRange = paragraphObject.Range

        Dim paragraphText As String
        Dim pageNumber As Long
        Dim violationLabels As String
        Dim isList As Boolean
        Dim listType As Long
        listType = paragraphObject.Range.ListFormat.ListType

        violationLabels = ""
        paragraphText = Trim$(Replace$(paragraphRange.Text, Chr(160), " "))
        pageNumber = paragraphRange.Information(wdActiveEndAdjustedPageNumber)
        
        If listType <> wdListNoNumbering Then

            If listType = wdListSimpleNumbering _
                Or listType = wdListOutlineNumbering Then

                previousWasList = True
                GoTo NextParagraph

            Else
                Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                    paragraphText, _
                    "Only numbered Word lists are allowed. Use en-dash text list instead.")

                Call AppendViolationLabel(violationLabels, "ForbiddenWordList")
                Call FlagParagraphViolation(paragraphRange, violationLabels)

                previousWasList = True
                GoTo NextParagraph
            End If

        End If

        Dim firstChar As String
        firstChar = Left$(paragraphText, 1)

        If pageNumber = 1 Then GoTo NextParagraph

        If paragraphText = "" Then
            If previousWasList Then
                Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                       paragraphText, "Empty line inside list.")
                Call AppendViolationLabel(violationLabels, "EmptyInsideList")
                Call FlagParagraphViolation(paragraphRange, violationLabels)
            End If
            previousWasList = False
            GoTo NextParagraph
        End If

        isList = (firstChar = ChrW(8211))

        If isList Then

            Dim contentAfterDash As String
            contentAfterDash = Mid$(paragraphText, Len(EnDashMarker) + 1)

            If contentAfterDash = "" Then
                Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                       paragraphText, "List item has no content.")
                Call AppendViolationLabel(violationLabels, "EmptyListItem")
            End If

            previousWasList = True

        Else

            If firstChar = "-" _
                Or firstChar = "*" _
                Or firstChar = "." _
                Or firstChar = ChrW(149) _
                Or firstChar = ChrW(8226) Then 

                Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                       paragraphText, "Invalid list marker. Only en-dash is allowed.")
                Call AppendViolationLabel(violationLabels, "InvalidMarker")
            End If

            previousWasList = False
        End If

        Call FlagParagraphViolation(paragraphRange, violationLabels)

NextParagraph:
    Next paragraphObject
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

        paragraphIndex = paragraphIndex + 1
        Set paragraphRange = paragraphObject.Range

        Dim paragraphText As String
        Dim pageNumber As Long
        Dim styleName As String
        Dim violationLabels As String
        Dim charIndex As Long

        violationLabels = ""
        paragraphText = Trim$(paragraphRange.text)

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
' REFERENCES HEADING CHECK
' ==========================================================

Private Sub CheckReferencesHeadingStyle(ByVal targetDocument As Document, _
                                        ByRef validationOutput As String)

    Dim documentStory As Range
    Dim paragraphObject As paragraph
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
        paragraphText = Trim$(paragraphRange.text)
        paragraphText = Replace$(paragraphText, Chr(160), " ")
        paragraphText = Trim$(paragraphText)


                If InStr(1, LCase$(paragraphText), LCase$(ReferencesHeadingText), vbTextCompare) > 0 Then

            styleName = LCase$(paragraphObject.Style.NameLocal)
            pageNumber = paragraphRange.Information(wdActiveEndAdjustedPageNumber)

            If InStr(LCase$(styleName), "heading") = 0 _
               And InStr(styleName, "heading") = 0 Then

                Call AddParagraphIssue(validationOutput, pageNumber, paragraphIndex, _
                                       paragraphText, _
                                       "Heading 'References' must use a heading style.")

                Call AppendViolationLabel(violationLabels, "WrongHeadingStyle")
            End If

            Call FlagParagraphViolation(paragraphRange, violationLabels)

            headingFound = True
            Exit For
        End If
    Next paragraphObject

    If Not headingFound Then
        Call AppendIssue(validationOutput, _
            "References not found.")
    End If
End Sub


