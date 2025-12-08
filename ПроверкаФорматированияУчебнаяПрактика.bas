Attribute VB_Name = "NewMacros"
Option Explicit

Const wdPageNumberArabic As Long = 0
Const MAX_PREVIEW_LEN As Long = 80


Public Sub ПроверкаСоответствияОтчетаПрактике()
    Dim doc As Document
    Dim issues As String

    Set doc = ActiveDocument
    issues = ""

    doc.Repaginate

    On Error GoTo ErrHandler

    CheckDocumentLength doc, issues
    CheckPageSetup doc, issues
    CheckPageNumbers doc, issues
    CheckParagraphFormatting doc, issues

    Dim report As Document
    Dim rng As Range
    Dim lines() As String
    Dim i As Long

    Set report = Documents.Add
    Set rng = report.Range

    rng.text = "Отчет проверки оформления отчета по практике" & vbCrLf & _
               String(50, "-") & vbCrLf & vbCrLf & _
               "Исходный документ: " & doc.Name & vbCrLf & _
               "Дата проверки: " & Format(Now, "dd.mm.yyyy HH:nn") & vbCrLf

    If issues = "" Then
        rng.InsertAfter vbCrLf & "Нарушений не найдено. Кажется, всё ок :)" & vbCrLf
    Else
        lines = Split(issues, vbCrLf)

        Dim count As Long
        For i = LBound(lines) To UBound(lines)
            If Trim$(lines(i)) <> "" Then count = count + 1
        Next i

        rng.InsertAfter "Общее количество нарушений: " & count & vbCrLf & vbCrLf

        Dim num As Long
        For i = LBound(lines) To UBound(lines)
            If Trim$(lines(i)) <> "" Then
                num = num + 1
                rng.Collapse wdCollapseEnd
                rng.InsertAfter CStr(num) & ". " & lines(i) & vbCrLf
            End If
        Next i
    End If

    report.Activate
    Exit Sub

ErrHandler:
    MsgBox "Во время проверки произошла ошибка: " & Err.description, _
           vbCritical, "Ошибка макроса"
End Sub

Private Sub AddIssue(ByRef issues As String, ByVal text As String)
    If issues <> "" Then issues = issues & vbCrLf
    issues = issues & text
End Sub

Private Function NormalizeParagraphText(ByVal fullText As String) As String
    Dim txt As String
    txt = Replace$(fullText, vbCr, " ")
    txt = Replace$(txt, vbLf, " ")
    txt = Replace$(txt, vbTab, " ")
    txt = Trim$(txt)

    txt = Replace(txt, "[Неверный шрифт]", "")
    txt = Replace(txt, "[Неверный размер шрифта]", "")
    txt = Replace(txt, "[Неверный межстрочный интервал]", "")
    txt = Replace(txt, "[Неверное выравнивание]", "")
    txt = Replace(txt, "[Нет красной строки]", "")

    txt = Trim$(txt)

    If Len(txt) > MAX_PREVIEW_LEN Then
        txt = Left$(txt, MAX_PREVIEW_LEN) & "..."
    End If

    NormalizeParagraphText = txt
End Function

Private Sub AddParagraphIssue(ByRef issues As String, _
                              ByVal pageNum As Long, _
                              ByVal paraIndex As Long, _
                              ByVal fullText As String, _
                              ByVal violation As String)

    Dim txt As String
    txt = NormalizeParagraphText(fullText)

    Dim msg As String
    msg = "Стр. " & pageNum & ", абзац " & paraIndex & ": " & violation & _
          " Текст: """ & txt & """"

    AddIssue issues, msg
End Sub

Private Sub AppendParaNote(ByRef note As String, ByVal shortLabel As String)
    note = note & "[" & shortLabel & "]"
End Sub

Private Sub CheckDocumentLength(ByVal doc As Document, ByRef issues As String)
    Dim pages As Long
    pages = doc.ComputeStatistics(wdStatisticPages)

    If pages < 10 Or pages > 15 Then
        AddIssue issues, "Документ: объем отчета должен быть 10–15 страниц. Сейчас: " & pages & "."
    End If
End Sub

Private Sub CheckPageSetup(ByVal doc As Document, ByRef issues As String)
    Dim ps As PageSetup
    Set ps = doc.PageSetup

    If ps.PaperSize <> wdPaperA4 Then
        AddIssue issues, "Документ: формат бумаги должен быть A4."
    End If

    If ps.Orientation <> wdOrientPortrait Then
        AddIssue issues, "Документ: ориентация страницы должна быть книжной."
    End If

    Dim expectedMargin As Single
    expectedMargin = CentimetersToPoints(2)  ' 20 мм

    Const TOL As Single = 1 ' допуск в пунктах

    If Abs(ps.TopMargin - expectedMargin) > TOL _
       Or Abs(ps.BottomMargin - expectedMargin) > TOL _
       Or Abs(ps.LeftMargin - expectedMargin) > TOL _
       Or Abs(ps.RightMargin - expectedMargin) > TOL Then
        AddIssue issues, "Документ: поля должны быть по 20 мм (2 см) со всех сторон."
    End If
End Sub

Private Sub CheckPageNumbers(ByVal doc As Document, ByRef issues As String)
    Dim sec As Section
    Dim hasNumbers As Boolean
    Dim firstSection As Section

    If doc.Sections.count = 0 Then Exit Sub

    Set firstSection = doc.Sections(1)

    For Each sec In doc.Sections
        If sec.Footers(wdHeaderFooterPrimary).PageNumbers.count > 0 _
           Or sec.Headers(wdHeaderFooterPrimary).PageNumbers.count > 0 Then
            hasNumbers = True
            Exit For
        End If
    Next sec

    If Not hasNumbers Then
        AddIssue issues, "Документ: отсутствует нумерация страниц."
        Exit Sub
    End If

    If Not firstSection.PageSetup.DifferentFirstPageHeaderFooter Then
        AddIssue issues, "Документ: для первой страницы не включен параметр 'Особый колонтитул для первой страницы' (нужно, чтобы титульный лист был без номера)."
    End If

    Dim pn As PageNumbers
    Set pn = firstSection.Footers(wdHeaderFooterPrimary).PageNumbers
    If pn.count > 0 Then
        If pn.NumberStyle <> wdPageNumberArabic Then
            AddIssue issues, "Документ: номера страниц должны быть арабскими цифрами."
        End If
    End If
End Sub

Private Sub CheckParagraphFormatting(ByVal doc As Document, ByRef issues As String)
    Dim mainRange As Range
    Dim para As Paragraph
    Dim r As Range
    Dim pageNum As Long
    Dim paraIndex As Long

    Dim sample As Range
    Dim fontName As String
    Dim size As Single
    Dim align As WdParagraphAlignment
    Dim lsRule As WdLineSpacing
    Dim firstIndent As Single
    Dim fullText As String
    Dim styleName As String
    Dim isHeadingOrToc As Boolean
    Dim isList As Boolean
    Dim isCaption As Boolean

    Dim paraNotes As String

    Set mainRange = doc.StoryRanges(wdMainTextStory)

    paraIndex = 0

    For Each para In mainRange.Paragraphs
        Set r = para.Range

        If Trim$(r.text) = "" Then GoTo NextPara

        paraIndex = paraIndex + 1
        fullText = r.text
        paraNotes = ""

        pageNum = r.Information(wdActiveEndAdjustedPageNumber)
        If pageNum = 1 Then GoTo NextPara

        If r.Information(wdWithInTable) <> 0 Then GoTo NextPara

        styleName = LCase$(para.Style.NameLocal)

        isHeadingOrToc = (InStr(styleName, "заголовок") > 0) _
                         Or (InStr(styleName, "heading") > 0) _
                         Or (InStr(styleName, "toc") > 0)

        isCaption = (InStr(styleName, "подпись") > 0) _
                    Or (InStr(styleName, "caption") > 0)

        isList = (para.Range.ListFormat.ListType <> wdListNoNumbering)

        If para.Range.Words.count > 0 Then
            Set sample = para.Range.Words(1)
        Else
            Set sample = para.Range
        End If

        fontName = sample.Font.Name
        size = sample.Font.size
        align = para.Alignment
        lsRule = para.LineSpacingRule
        firstIndent = para.FirstLineIndent

        ' --- ШРИФТ ---
        If fontName <> "" Then
            If InStr(1, LCase$(fontName), "times new roman", vbTextCompare) = 0 Then
                AppendParaNote paraNotes, "Неверный шрифт"
                AddParagraphIssue issues, pageNum, paraIndex, fullText, _
                    "шрифт должен быть Times New Roman (сейчас '" & fontName & "')."
            End If
        End If

        ' --- РАЗМЕР ШРИФТА 12–14 pt ---
        If size >= 1 And size < 1000 Then
            If size < 12 Or size > 14 Then
                AppendParaNote paraNotes, "Неверный размер шрифта"
                AddParagraphIssue issues, pageNum, paraIndex, fullText, _
                    "размер шрифта должен быть 12–14 pt (сейчас " & size & ")."
            End If
        End If

        ' --- МЕЖСТРОЧНЫЙ ИНТЕРВАЛ 1,5 ---
        If lsRule <> wdLineSpace1pt5 Then
            AppendParaNote paraNotes, "Неверный межстрочный интервал"
            AddParagraphIssue issues, pageNum, paraIndex, fullText, _
                "межстрочный интервал должен быть 1,5."
        End If

        ' --- ВЫРАВНИВАНИЕ ПО ШИРИНЕ ---
        If align <> wdAlignParagraphJustify Then
            AppendParaNote paraNotes, "Неверное выравнивание"
            AddParagraphIssue issues, pageNum, paraIndex, fullText, _
                "текст должен быть выровнен по ширине."
        End If

        ' --- КРАСНАЯ СТРОКА ---
        If Not isHeadingOrToc And Not isList And Not isCaption Then
            If firstIndent <= 0 Then
                AppendParaNote paraNotes, "Нет красной строки"
                AddParagraphIssue issues, pageNum, paraIndex, fullText, _
                    "отсутствует абзацный отступ (красная строка)."
            End If
        End If

                ' --- ПРИМЕНЯЕМ ПОДСВЕТКУ/КОММЕНТАРИИ В ТЕКСТЕ ---
        If paraNotes <> "" Then
            Dim rHighlight As Range
            Dim rInsert As Range

            Set rHighlight = para.Range
            rHighlight.HighlightColorIndex = wdYellow

            Set rInsert = para.Range
            rInsert.MoveEnd wdCharacter, -1
            rInsert.Collapse wdCollapseEnd
            rInsert.InsertAfter " " & paraNotes
        End If


NextPara:
    Next para
End Sub


