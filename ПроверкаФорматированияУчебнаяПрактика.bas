Attribute VB_Name = "NewMacros"
Option Explicit

' Константа стиля нумерации страниц "арабские цифры"
Const wdPageNumberArabic As Long = 0
' Максимальная длина фрагмента текста абзаца в отчёте
Const MAX_PREVIEW_LEN As Long = 80

' ===================== ТОЧКА ВХОДА =====================

Public Sub ПроверкаСоответствияОтчетаПрактике()
    Dim doc As Document
    Dim issues As String          ' все найденные нарушения в виде текста

    Set doc = ActiveDocument
    issues = ""

    ' Пересчитать разбиение на страницы
    doc.Repaginate

    On Error GoTo ErrHandler

    ' --- Проверки ---
    CheckDocumentLength doc, issues
    CheckPageSetup doc, issues
    CheckPageNumbers doc, issues
    CheckParagraphFormatting doc, issues

    ' --- Формирование отчёта ---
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
        ' разбиваем накопленную строку на отдельные нарушения
        lines = Split(issues, vbCrLf)

        ' считаем только непустые строки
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


' ===================== ВСПОМОГАТЕЛЬНОЕ =====================

' Добавление строки в общий текст нарушений
Private Sub AddIssue(ByRef issues As String, ByVal text As String)
    If issues <> "" Then issues = issues & vbCrLf
    issues = issues & text
End Sub

' Нормализация текста абзаца для отчёта
Private Function NormalizeParagraphText(ByVal fullText As String) As String
    Dim txt As String
    txt = Replace$(fullText, vbCr, " ")
    txt = Replace$(txt, vbLf, " ")
    txt = Replace$(txt, vbTab, " ")
    txt = Trim$(txt)

    If Len(txt) > MAX_PREVIEW_LEN Then
        txt = Left$(txt, MAX_PREVIEW_LEN) & "..."
    End If

    NormalizeParagraphText = txt
End Function

' Формирование сообщения о нарушении в абзаце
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


' ===================== 1. ОБЪЕМ ДОКУМЕНТА =====================

Private Sub CheckDocumentLength(ByVal doc As Document, ByRef issues As String)
    Dim pages As Long
    pages = doc.ComputeStatistics(wdStatisticPages)

    If pages < 10 Or pages > 15 Then
        AddIssue issues, "Документ: объем отчета должен быть 10–15 страниц. Сейчас: " & pages & "."
    End If
End Sub


' ===================== 2. ПАРАМЕТРЫ СТРАНИЦЫ =====================

Private Sub CheckPageSetup(ByVal doc As Document, ByRef issues As String)
    Dim ps As PageSetup
    Set ps = doc.PageSetup

    ' Формат A4
    If ps.PaperSize <> wdPaperA4 Then
        AddIssue issues, "Документ: формат бумаги должен быть A4."
    End If

    ' Ориентация книжная
    If ps.Orientation <> wdOrientPortrait Then
        AddIssue issues, "Документ: ориентация страницы должна быть книжной."
    End If

    ' Поля 20 мм (2 см) с небольшим допуском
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


' ===================== 3. НУМЕРАЦИЯ СТРАНИЦ =====================

Private Sub CheckPageNumbers(ByVal doc As Document, ByRef issues As String)
    Dim sec As Section
    Dim hasNumbers As Boolean
    Dim firstSection As Section

    If doc.Sections.count = 0 Then Exit Sub

    Set firstSection = doc.Sections(1)

    ' Есть ли вообще номера страниц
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

    ' Особый колонтитул для первой страницы (чтобы титул был без номера)
    If Not firstSection.PageSetup.DifferentFirstPageHeaderFooter Then
        AddIssue issues, "Документ: для первой страницы не включен параметр 'Особый колонтитул для первой страницы' (нужно, чтобы титульный лист был без номера)."
    End If

    ' Стиль нумерации (арабские цифры)
    Dim pn As PageNumbers
    Set pn = firstSection.Footers(wdHeaderFooterPrimary).PageNumbers
    If pn.count > 0 Then
        If pn.NumberStyle <> wdPageNumberArabic Then
            AddIssue issues, "Документ: номера страниц должны быть арабскими цифрами."
        End If
    End If
End Sub


' ===================== 4. АБЗАЦЫ: ШРИФТ / ИНТЕРВАЛ / ВЫРАВНИВАНИЕ / ОТСТУП =====================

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

    ' Берём только основной текст документа (без колонтитулов, сносок и т.п.)
    Set mainRange = doc.StoryRanges(wdMainTextStory)

    paraIndex = 0

    For Each para In mainRange.Paragraphs
        Set r = para.Range

        ' Пропускаем пустые параграфы
        If Trim$(r.text) = "" Then GoTo NextPara

        paraIndex = paraIndex + 1
        fullText = r.text

        ' Номер страницы (для фильтрации титула и для отчёта)
        pageNum = r.Information(wdActiveEndAdjustedPageNumber)
        If pageNum = 1 Then GoTo NextPara   ' титульник не проверяем

        ' Пропускаем абзацы внутри таблиц
        If r.Information(wdWithInTable) <> 0 Then GoTo NextPara

        ' Берём формат по первому слову абзаца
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

        ' Шрифт Times New Roman
        If fontName <> "" Then
            If InStr(1, LCase$(fontName), "times new roman", vbTextCompare) = 0 Then
                AddParagraphIssue issues, pageNum, paraIndex, fullText, _
                    "шрифт должен быть Times New Roman (сейчас '" & fontName & "')."
            End If
        End If

        ' Размер 12–14 pt
        If size >= 1 And size < 1000 Then
            If size < 12 Or size > 14 Then
                AddParagraphIssue issues, pageNum, paraIndex, fullText, _
                    "размер шрифта должен быть 12–14 pt (сейчас " & size & ")."
            End If
        End If

        ' Межстрочный интервал 1,5
        If lsRule <> wdLineSpace1pt5 Then
            AddParagraphIssue issues, pageNum, paraIndex, fullText, _
                "межстрочный интервал должен быть 1,5."
        End If

        ' Выравнивание по ширине
        If align <> wdAlignParagraphJustify Then
            AddParagraphIssue issues, pageNum, paraIndex, fullText, _
                "текст должен быть выровнен по ширине."
        End If

        ' Красная строка
        If firstIndent <= 0 Then
            AddParagraphIssue issues, pageNum, paraIndex, fullText, _
                "отсутствует абзацный отступ (красная строка)."
        End If

NextPara:
    Next para
End Sub


