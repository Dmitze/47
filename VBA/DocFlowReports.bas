Attribute VB_Name = "DocFlowReports"
Option Explicit

Private Const SHEET_ACTS As String = "дАкти"
Private Const SHEET_INVOICES As String = "Накладні"
Private Const SHEET_DESTROYED As String = "Знищене"

' =============================================================================
' ПУБЛІЧНІ МАКРОСИ ДЛЯ КНОПОК
' =============================================================================

Public Sub UpdateAllDocSheets()
    BuildDocFlowSheets "ALL"
End Sub

Public Sub UpdateDActs()
    BuildDocFlowSheets SHEET_ACTS
End Sub

Public Sub UpdateNakladni()
    BuildDocFlowSheets SHEET_INVOICES
End Sub

Public Sub UpdateZnyshchene()
    BuildDocFlowSheets SHEET_DESTROYED
End Sub

Public Sub SelectScansFolder()
    Dim fd As FileDialog
    Dim chosenPath As String
    Dim initialPath As String

    initialPath = DfGetSavedScanFolder()
    If Len(initialPath) = 0 Then initialPath = ThisWorkbook.Path

    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    With fd
        .Title = "Оберіть кореневу папку зі сканами документів"
        .AllowMultiSelect = False
        If Len(initialPath) > 0 Then
            .InitialFileName = initialPath & Application.PathSeparator
        End If
        If .show <> -1 Then Exit Sub
        chosenPath = .SelectedItems(1)
    End With

    DfSetSavedScanFolder chosenPath
    BuildDocFlowSheets "ALL"
    MsgBox "Папку зі сканами підключено:" & vbCrLf & chosenPath & vbCrLf & vbCrLf & _
           "Посилання на документи оновлено на всіх трьох аркушах.", vbInformation, "Документообіг"
End Sub

' =============================================================================
' ОСНОВНИЙ ДВИГУН ФОРМУВАННЯ АРКУШІВ "дАкти", "Накладні", "Знищене"
' =============================================================================
Private Sub BuildDocFlowSheets(ByVal targetMode As String)

    Dim wb As Workbook
    Dim wsBase As Worksheet
    Dim tbAllData As ListObject

    Dim wsActs As Worksheet
    Dim wsInv As Worksheet
    Dim wsDes As Worksheet

    Dim data As Variant
    Dim nRows As Long, i As Long

    Dim colName As Long, colFrom As Long, colTo As Long
    Dim colIn As Long, colOut As Long
    Dim colDocDate As Long, colDocType As Long, colDocNum As Long, colOp As Long

    Dim dictInternal As Object
    Dim dictActs As Object, dictInv As Object, dictDes As Object
    Dim dictManualLinks As Object
    Dim scanFiles As Collection

    Dim uFrom As String, uTo As String, itemName As String
    Dim docType As String, docNum As String, opType As String
    Dim vIn As Double, vOut As Double, qty As Double
    Dim rowDate As Date, hasDate As Boolean
    Dim statusText As String, unitDisplay As String, targetSheet As String
    Dim scanRoot As String

    Set wb = ThisWorkbook
    Set wsBase = wb.Worksheets("База")
    Set tbAllData = wsBase.ListObjects("AllData")

    If tbAllData.DataBodyRange Is Nothing Then
        MsgBox "У таблиці AllData немає даних.", vbExclamation, "Документообіг"
        Exit Sub
    End If

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' Гарантуємо наявність усіх 3 аркушів та синхронізуємо шлях до папки сканів
    Set wsActs = DfEnsureSheet(wb, SHEET_ACTS, wsBase)
    Set wsInv = DfEnsureSheet(wb, SHEET_INVOICES, wsActs)
    Set wsDes = DfEnsureSheet(wb, SHEET_DESTROYED, wsInv)

    scanRoot = DfGetSavedScanFolder()
    If Len(scanRoot) > 0 Then DfSetSavedScanFolder scanRoot

    ' Зберігаємо існуючі ручні гіперпосилання перед очищенням
    Set dictManualLinks = CreateObject("Scripting.Dictionary")
    dictManualLinks.CompareMode = vbTextCompare
    DfCollectExistingLinks wsActs, dictManualLinks
    DfCollectExistingLinks wsInv, dictManualLinks
    DfCollectExistingLinks wsDes, dictManualLinks

    ' Індексуємо всі файли сканів у папці та підпапках
    Set scanFiles = New Collection
    If Len(scanRoot) > 0 Then
        If DfFolderExists(scanRoot) Then
            DfIndexScanFolder scanRoot, scanFiles
        End If
    End If

    With tbAllData
        colName = .ListColumns("Найменування").Index
        colFrom = .ListColumns("Звідки").Index
        colTo = .ListColumns("Куди").Index
        colIn = .ListColumns("Надійшло").Index
        colOut = .ListColumns("Вибуло").Index
        colDocDate = .ListColumns("Дата документа").Index
        colDocType = .ListColumns("Тип документа").Index
        colDocNum = .ListColumns("№ документа").Index
        colOp = .ListColumns("Запасне поле2").Index
    End With

    data = tbAllData.DataBodyRange.Value2
    nRows = UBound(data, 1)

    ' Прохід 1: визначаємо внутрішні підрозділи для точного розпізнавання повернень
    Set dictInternal = CreateObject("Scripting.Dictionary")
    dictInternal.CompareMode = vbTextCompare

    For i = 1 To nRows
        uFrom = DfClean(data(i, colFrom))
        uTo = DfClean(data(i, colTo))
        vOut = DfSafeNum(data(i, colOut))

        If DfIsSklad(uFrom) And vOut > 0 And Len(uTo) > 0 Then
            If Not DfIsSklad(uTo) And Not DfIsWriteOff(uTo) Then
                dictInternal(uTo) = True
            End If
        ElseIf DfIsWriteOff(uTo) And vOut > 0 And Len(uFrom) > 0 Then
            If Not DfIsSklad(uFrom) Then
                dictInternal(uFrom) = True
            End If
        End If
    Next i

    ' Прохід 2: розподіл записів за трьома словниками (дАкти, Накладні, Знищене)
    Set dictActs = CreateObject("Scripting.Dictionary")
    dictActs.CompareMode = vbTextCompare
    Set dictInv = CreateObject("Scripting.Dictionary")
    dictInv.CompareMode = vbTextCompare
    Set dictDes = CreateObject("Scripting.Dictionary")
    dictDes.CompareMode = vbTextCompare

    For i = 1 To nRows
        itemName = DfClean(data(i, colName))
        If Len(itemName) = 0 Then GoTo NextRow

        uFrom = DfClean(data(i, colFrom))
        uTo = DfClean(data(i, colTo))
        vIn = DfSafeNum(data(i, colIn))
        vOut = DfSafeNum(data(i, colOut))
        docType = DfClean(data(i, colDocType))
        docNum = DfClean(data(i, colDocNum))
        opType = LCase$(DfClean(data(i, colOp)))
        hasDate = DfTryDate(data(i, colDocDate), rowDate)

        If DfIsWriteOff(uTo) Then
            ' 1. ЗНИЩЕНЕ / СПИСАНЕ
            If vOut > 0 Then qty = vOut Else qty = vIn
            If qty <= 0 Then GoTo NextRow
            statusText = "Знищено"
            unitDisplay = IIf(Len(uFrom) > 0, uFrom, "Склад")
            targetSheet = SHEET_DESTROYED

        ElseIf DfIsSklad(uFrom) And Not DfIsSklad(uTo) Then
            ' 2. ВИДАЧА ЗІ СКЛАДУ НА ПІДРОЗДІЛ
            If vOut > 0 Then qty = vOut Else qty = vIn
            If qty <= 0 Then GoTo NextRow
            statusText = "Видано"
            unitDisplay = uTo
            targetSheet = IIf(InStr(1, LCase$(docType), "акт", vbTextCompare) > 0, SHEET_ACTS, SHEET_INVOICES)

        ElseIf DfIsSklad(uTo) And Not DfIsSklad(uFrom) Then
            ' 3. ПОВЕРНЕННЯ НА СКЛАД АБО ОТРИМАННЯ ЗЗОВНІ
            If vIn > 0 Then qty = vIn Else qty = vOut
            If qty <= 0 Then GoTo NextRow

            If DfIsReturnToSklad(uFrom, LCase$(docType), opType, dictInternal) Then
                statusText = "Повернено"
                unitDisplay = uFrom
                targetSheet = IIf(InStr(1, LCase$(docType), "акт", vbTextCompare) > 0, SHEET_ACTS, SHEET_INVOICES)
            Else
                statusText = "Отримано"
                unitDisplay = IIf(Len(uFrom) > 0, uTo & " (від " & uFrom & ")", uTo)
                If InStr(1, LCase$(docType), "накладн", vbTextCompare) > 0 Then
                    targetSheet = SHEET_INVOICES
                Else
                    targetSheet = SHEET_ACTS
                End If
            End If

        ElseIf Len(uFrom) > 0 And Len(uTo) > 0 And StrComp(uFrom, uTo, vbTextCompare) <> 0 Then
            ' 4. ПЕРЕДАЧА МІЖ ПІДРОЗДІЛАМИ АБО ПРЯМЕ НАДХОДЖЕННЯ
            If vOut > 0 Then qty = vOut Else qty = vIn
            If qty <= 0 Then GoTo NextRow

            If Not dictInternal.exists(uFrom) And opType = "надходження" Then
                statusText = "Отримано"
                unitDisplay = uTo & " (від " & uFrom & ")"
                targetSheet = IIf(InStr(1, LCase$(docType), "накладн", vbTextCompare) > 0, SHEET_INVOICES, SHEET_ACTS)
            Else
                statusText = "Переміщення"
                unitDisplay = uFrom & " -> " & uTo
                targetSheet = IIf(InStr(1, LCase$(docType), "акт", vbTextCompare) > 0, SHEET_ACTS, SHEET_INVOICES)
            End If
        Else
            GoTo NextRow
        End If

        Select Case targetSheet
            Case SHEET_ACTS
                DfAddRecord dictActs, itemName, statusText, hasDate, rowDate, qty, unitDisplay, docType, docNum
            Case SHEET_INVOICES
                DfAddRecord dictInv, itemName, statusText, hasDate, rowDate, qty, unitDisplay, docType, docNum
            Case SHEET_DESTROYED
                DfAddRecord dictDes, itemName, statusText, hasDate, rowDate, qty, unitDisplay, docType, docNum
        End Select

NextRow:
    Next i

    ' Виводимо дані на вибрані аркуші
    If targetMode = "ALL" Or targetMode = SHEET_ACTS Then
        DfRenderSheet wsActs, dictActs, scanFiles, dictManualLinks, scanRoot
    End If
    If targetMode = "ALL" Or targetMode = SHEET_INVOICES Then
        DfRenderSheet wsInv, dictInv, scanFiles, dictManualLinks, scanRoot
    End If
    If targetMode = "ALL" Or targetMode = SHEET_DESTROYED Then
        DfRenderSheet wsDes, dictDes, scanFiles, dictManualLinks, scanRoot
    End If

CleanExit:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Помилка формування документообігу (" & Err.Number & "): " & Err.Description, vbCritical, "Документообіг"

End Sub

' =============================================================================
' ВИВЕДЕННЯ ТАБЛИЦІ ТА ГІПЕРПОСИЛАНЬ НА ОДИН АРКУШ
' =============================================================================
Private Sub DfRenderSheet( _
    ByVal ws As Worksheet, _
    ByVal dictRecs As Object, _
    ByVal scanFiles As Collection, _
    ByVal dictManualLinks As Object, _
    ByVal scanRoot As String)

    Dim n As Long, i As Long, j As Long
    Dim keys As Variant, tmp As Variant
    Dim rec As Variant, out() As Variant
    Dim lastRow As Long, r As Long
    Dim linkPath As String, docKey As String, fileExt As String
    Dim statusVal As String
    Dim docType As String, docNum As String
    Dim totalQty As Double

    If ws.AutoFilterMode Then ws.AutoFilterMode = False

    ' Шапка керування папкою сканів у рядках 1-2
    DfSetupScanHeader ws, scanRoot

    ' Очищаємо таблицю з рядка 4
    ws.Range("A4:I" & ws.Rows.count).Clear

    With ws
        .Cells(4, 1).value = "№"
        .Cells(4, 2).value = "Найменування"
        .Cells(4, 3).value = "Статус"
        .Cells(4, 4).value = "Дата"
        .Cells(4, 5).value = "Кількість"
        .Cells(4, 6).value = "Підрозділ"
        .Cells(4, 7).value = "Тип документа"
        .Cells(4, 8).value = "№ документа"
        .Cells(4, 9).value = "Посилання на документ"
    End With

    n = dictRecs.count
    If n = 0 Then
        DfFormatSheet ws, 4, False
        Exit Sub
    End If

    keys = dictRecs.keys

    ' Сортування за датою документа, номером документа та найменуванням
    For i = LBound(keys) To UBound(keys) - 1
        For j = i + 1 To UBound(keys)
            If DfSortKey(dictRecs(keys(i))) > DfSortKey(dictRecs(keys(j))) Then
                tmp = keys(i)
                keys(i) = keys(j)
                keys(j) = tmp
            End If
        Next j
    Next i

    ReDim out(1 To n, 1 To 9)
    totalQty = 0

    For i = 0 To n - 1
        rec = dictRecs(keys(i))
        ' rec: 0=Name, 1=Status, 2=HasDate, 3=DateVal, 4=Qty, 5=Unit, 6=DocType, 7=DocNum
        out(i + 1, 1) = i + 1
        out(i + 1, 2) = rec(0)
        out(i + 1, 3) = rec(1)
        If rec(2) = True Then out(i + 1, 4) = rec(3)
        out(i + 1, 5) = Round(CDbl(rec(4)), 6)
        out(i + 1, 6) = rec(5)
        out(i + 1, 7) = rec(6)
        out(i + 1, 8) = CStr(rec(7))
        out(i + 1, 9) = ""

        totalQty = totalQty + Round(CDbl(rec(4)), 6)
    Next i

    ws.Range("A5").Resize(n, 9).value = out
    lastRow = 4 + n

    ' Текстовий формат для № документа і формат дати
    ws.Range("D5:D" & lastRow).NumberFormat = "dd.mm.yyyy"
    ws.Range("H5:H" & lastRow).NumberFormat = "@"

    ' Рядок підсумків
    With ws
        .Cells(lastRow + 1, 2).value = "ВСЬОГО:"
        .Cells(lastRow + 1, 5).value = Round(totalQty, 6)
    End With

    DfFormatSheet ws, lastRow, True

    ' Підсвітка статусів та простановка гіперпосилань на скани
    For r = 5 To lastRow
        statusVal = CStr(ws.Cells(r, 3).value)
        Select Case statusVal
            Case "Отримано"
                ws.Cells(r, 3).Interior.Color = RGB(226, 239, 218)
                ws.Cells(r, 3).Font.Color = RGB(56, 118, 29)
                ws.Cells(r, 3).Font.Bold = True
            Case "Видано"
                ws.Cells(r, 3).Interior.Color = RGB(221, 235, 247)
                ws.Cells(r, 3).Font.Color = RGB(31, 78, 120)
                ws.Cells(r, 3).Font.Bold = True
            Case "Повернено"
                ws.Cells(r, 3).Interior.Color = RGB(252, 228, 214)
                ws.Cells(r, 3).Font.Color = RGB(197, 90, 17)
                ws.Cells(r, 3).Font.Bold = True
            Case "Знищено"
                ws.Cells(r, 3).Interior.Color = RGB(255, 230, 230)
                ws.Cells(r, 3).Font.Color = RGB(192, 0, 0)
                ws.Cells(r, 3).Font.Bold = True
        End Select

        docType = CStr(ws.Cells(r, 7).value)
        docNum = CStr(ws.Cells(r, 8).value)
        docKey = LCase$(docType & "||" & docNum)

        linkPath = DfMatchScanFile(docNum, docType, ws.Cells(r, 4).value, scanFiles)
        If Len(linkPath) = 0 And dictManualLinks.exists(docKey) Then
            linkPath = CStr(dictManualLinks(docKey))
        End If

        If Len(linkPath) > 0 Then
            fileExt = UCase$(DfGetFileExt(linkPath))
            If Len(fileExt) = 0 Then fileExt = "ФАЙЛ"
            ws.Hyperlinks.Add _
                Anchor:=ws.Cells(r, 9), _
                Address:=linkPath, _
                ScreenTip:="Відкрити файл: " & linkPath, _
                TextToDisplay:="Відкрити скан (" & fileExt & ")"
            ws.Cells(r, 9).Font.name = "Calibri"
            ws.Cells(r, 9).Font.Size = 10
            ws.Cells(r, 9).HorizontalAlignment = xlCenter
        Else
            ws.Cells(r, 9).value = "Скан не знайдено"
            ws.Cells(r, 9).Font.Color = RGB(150, 150, 150)
            ws.Cells(r, 9).Font.Italic = True
            ws.Cells(r, 9).HorizontalAlignment = xlCenter
        End If
    Next r

    ws.Range("A4:I" & lastRow).AutoFilter

End Sub

' =============================================================================
' ОФОРМЛЕННЯ АРКУША
' =============================================================================
Private Sub DfSetupScanHeader(ByVal ws As Worksheet, ByVal scanRoot As String)
    ws.Range("A1").value = "Папка зі сканами:"
    With ws.Range("A1")
        .Font.name = "Calibri"
        .Font.Size = 11
        .Font.Bold = True
        .Interior.Color = RGB(217, 225, 242)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With

    On Error Resume Next
    If Not ws.Range("B1:F1").MergeCells Then
        ws.Range("B1:F1").Merge
    End If
    On Error GoTo 0

    If Len(scanRoot) > 0 Then
        ws.Range("B1").value = scanRoot
        ws.Range("B1").Font.Color = RGB(0, 0, 0)
        ws.Range("B1").Font.Italic = False
    Else
        ws.Range("B1").value = "(Не вказано — натисніть кнопку ""Обрати папку сканів"")"
        ws.Range("B1").Font.Color = RGB(130, 130, 130)
        ws.Range("B1").Font.Italic = True
    End If

    With ws.Range("B1:F1")
        .Font.name = "Calibri"
        .Font.Size = 10
        .Interior.Color = RGB(255, 251, 230)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With

    With ws.Range("A1:F1").Borders
        .LineStyle = xlContinuous
        .Color = RGB(142, 169, 219)
        .Weight = xlThin
    End With

    ws.Rows(1).RowHeight = 24
    ws.Rows(2).RowHeight = 10
End Sub

Private Sub DfFormatSheet(ByVal ws As Worksheet, ByVal lastDataRow As Long, ByVal hasTotal As Boolean)
    Dim totalRow As Long, r As Long
    Dim rngHeader As Range, rngAll As Range

    totalRow = IIf(hasTotal, lastDataRow + 1, lastDataRow)
    Set rngHeader = ws.Range("A4:I4")
    Set rngAll = ws.Range("A4:I" & totalRow)

    With rngHeader
        .Interior.Color = RGB(31, 78, 120)
        .Font.name = "Calibri"
        .Font.Size = 11
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .RowHeight = 30
    End With

    If lastDataRow >= 5 Then
        With ws.Range("A5:I" & lastDataRow)
            .Font.name = "Calibri"
            .Font.Size = 10
            .VerticalAlignment = xlCenter
        End With

        For r = 5 To lastDataRow
            If r Mod 2 = 0 Then
                ws.Range("A" & r & ":I" & r).Interior.Color = RGB(242, 246, 250)
            End If
        Next r

        ws.Range("A5:A" & lastDataRow).HorizontalAlignment = xlCenter
        ws.Range("B5:B" & lastDataRow).HorizontalAlignment = xlLeft
        ws.Range("C5:D" & lastDataRow).HorizontalAlignment = xlCenter
        ws.Range("E5:E" & totalRow).HorizontalAlignment = xlCenter
        ws.Range("E5:E" & totalRow).NumberFormat = "#,##0.###"
        ws.Range("F5:G" & lastDataRow).HorizontalAlignment = xlLeft
        ws.Range("H5:I" & lastDataRow).HorizontalAlignment = xlCenter
    End If

    If hasTotal Then
        With ws.Range("A" & totalRow & ":I" & totalRow)
            .Interior.Color = RGB(217, 225, 242)
            .Font.name = "Calibri"
            .Font.Size = 11
            .Font.Bold = True
            .RowHeight = 24
            .VerticalAlignment = xlCenter
        End With
        ws.Cells(totalRow, 2).HorizontalAlignment = xlLeft
    End If

    With rngAll.Borders
        .LineStyle = xlContinuous
        .Color = RGB(191, 191, 191)
        .Weight = xlThin
    End With
    rngHeader.Borders(xlEdgeBottom).Weight = xlMedium
    rngHeader.Borders(xlEdgeBottom).Color = RGB(31, 78, 120)

    ws.Columns(1).ColumnWidth = 6
    ws.Columns(2).ColumnWidth = 42
    ws.Columns(3).ColumnWidth = 14
    ws.Columns(4).ColumnWidth = 13
    ws.Columns(5).ColumnWidth = 12
    ws.Columns(6).ColumnWidth = 24
    ws.Columns(7).ColumnWidth = 24
    ws.Columns(8).ColumnWidth = 18
    ws.Columns(9).ColumnWidth = 24
End Sub

' =============================================================================
' РОБОТА З ПАПКОЮ СКАНІВ ТА ГІПЕРПОСИЛАННЯМИ (РЕКУРСИВНИЙ ПОШУК)
' =============================================================================
Private Sub DfIndexScanFolder(ByVal rootFolder As String, ByRef filesCol As Collection)
    Dim queue As New Collection
    Dim curDir As String, itemName As String, fullPath As String
    Dim ext As String

    If Right$(rootFolder, 1) = Application.PathSeparator Then
        rootFolder = Left$(rootFolder, Len(rootFolder) - 1)
    End If
    queue.Add rootFolder

    Do While queue.count > 0
        curDir = CStr(queue(1))
        queue.Remove 1

        On Error Resume Next
        itemName = Dir(curDir & Application.PathSeparator & "*", vbNormal Or vbDirectory)
        On Error GoTo 0

        Do While Len(itemName) > 0
            If itemName <> "." And itemName <> ".." Then
                fullPath = curDir & Application.PathSeparator & itemName
                If DfIsDirectory(fullPath) Then
                    queue.Add fullPath
                Else
                    ext = LCase$(DfGetFileExt(itemName))
                    If ext = "pdf" Or ext = "jpg" Or ext = "jpeg" Or ext = "png" Or _
                       ext = "tif" Or ext = "tiff" Or ext = "bmp" Or _
                       ext = "doc" Or ext = "docx" Or ext = "xls" Or ext = "xlsx" Then
                        ' Зберігаємо масив: (повний_шлях, ім'я_без_розширення, нормалізоване_ім'я)
                        Dim baseName As String
                        baseName = DfGetBaseName(itemName)
                        filesCol.Add Array(fullPath, baseName, DfNormDocToken(baseName))
                    End If
                End If
            End If
            On Error Resume Next
            itemName = Dir()
            On Error GoTo 0
        Loop
    Loop
End Sub

Private Function DfMatchScanFile( _
    ByVal docNum As String, _
    ByVal docType As String, _
    ByVal docDateVal As Variant, _
    ByVal scanFiles As Collection) As String

    Dim normNum As String
    Dim bestPath As String, bestScore As Long, score As Long
    Dim entry As Variant, normFile As String, rawBase As String
    Dim docYear As String, docDateStr As String
    Dim i As Long

    normNum = DfNormDocToken(docNum)
    If Len(normNum) = 0 Or scanFiles Is Nothing Then Exit Function
    If scanFiles.count = 0 Then Exit Function

    If IsDate(docDateVal) Then
        docYear = CStr(Year(CDate(docDateVal)))
        docDateStr = Format$(CDate(docDateVal), "dd.mm.yyyy")
    End If

    bestScore = 0
    For i = 1 To scanFiles.count
        entry = scanFiles(i)
        rawBase = CStr(entry(1))
        normFile = CStr(entry(2))

        score = 0
        If StrComp(normFile, normNum, vbTextCompare) = 0 Then
            score = 100
        ElseIf DfContainsWholeToken(normFile, normNum) Then
            score = 70
        End If

        If score > 0 Then
            If Len(docYear) > 0 And InStr(1, rawBase, docYear, vbTextCompare) > 0 Then score = score + 15
            If Len(docDateStr) > 0 And InStr(1, rawBase, docDateStr, vbTextCompare) > 0 Then score = score + 20
            If InStr(1, LCase$(docType), "акт", vbTextCompare) > 0 And InStr(1, LCase$(rawBase), "акт", vbTextCompare) > 0 Then score = score + 10
            If InStr(1, LCase$(docType), "накладн", vbTextCompare) > 0 And InStr(1, LCase$(rawBase), "накл", vbTextCompare) > 0 Then score = score + 10

            If score > bestScore Then
                bestScore = score
                bestPath = CStr(entry(0))
            End If
        End If
    Next i

    DfMatchScanFile = bestPath
End Function

Private Function DfContainsWholeToken(ByVal hay As String, ByVal needle As String) As Boolean
    Dim pos As Long, endPos As Long
    Dim chBefore As String, chAfter As String

    pos = InStr(1, hay, needle, vbTextCompare)
    Do While pos > 0
        endPos = pos + Len(needle)
        chBefore = IIf(pos > 1, Mid$(hay, pos - 1, 1), "")
        chAfter = IIf(endPos <= Len(hay), Mid$(hay, endPos, 1), "")

        If Not DfIsAlphaNum(chBefore) And Not DfIsAlphaNum(chAfter) Then
            DfContainsWholeToken = True
            Exit Function
        End If
        pos = InStr(pos + 1, hay, needle, vbTextCompare)
    Loop
End Function

Private Function DfIsAlphaNum(ByVal ch As String) As Boolean
    Dim code As Long
    If Len(ch) = 0 Then Exit Function
    code = AscW(ch)
    If code < 0 Then code = code + 65536
    If (code >= 48 And code <= 57) Or _
       (code >= 65 And code <= 90) Or _
       (code >= 97 And code <= 122) Or _
       (code >= 1024 And code <= 1279) Then
        DfIsAlphaNum = True
    End If
End Function

Private Function DfNormDocToken(ByVal s As String) As String
    Dim t As String
    t = LCase$(Trim$(Replace(s, ChrW(160), " ")))
    t = Replace(t, "/", "-")
    t = Replace(t, "\", "-")
    t = Replace(t, ":", "-")
    t = Replace(t, "*", "-")
    t = Replace(t, "?", "-")
    t = Replace(t, """", "")
    t = Replace(t, "<", "-")
    t = Replace(t, ">", "-")
    t = Replace(t, "|", "-")
    t = Replace(t, "№", " ")
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    DfNormDocToken = Trim$(t)
End Function

Private Sub DfCollectExistingLinks(ByVal ws As Worksheet, ByRef dictLinks As Object)
    Dim hl As Hyperlink
    Dim r As Long, docKey As String
    On Error Resume Next
    For Each hl In ws.Hyperlinks
        r = hl.Range.Row
        If r >= 5 And hl.Range.Column = 9 Then
            docKey = LCase$(CStr(ws.Cells(r, 7).value) & "||" & CStr(ws.Cells(r, 8).value))
            If Len(docKey) > 2 And Len(hl.Address) > 0 Then
                If Not dictLinks.exists(docKey) Then
                    dictLinks.Add docKey, hl.Address
                End If
            End If
        End If
    Next hl
    On Error GoTo 0
End Sub

Private Function DfGetSavedScanFolder() As String
    Dim names As Variant, nm As Variant, v As String
    Dim ws As Worksheet
    names = Array(SHEET_ACTS, SHEET_INVOICES, SHEET_DESTROYED)
    For Each nm In names
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(nm))
        On Error GoTo 0
        If Not ws Is Nothing Then
            v = Trim$(CStr(ws.Range("B1").value))
            If Len(v) > 0 And Left$(v, 1) <> "(" Then
                DfGetSavedScanFolder = v
                Exit Function
            End If
        End If
        Set ws = Nothing
    Next nm
End Function

Private Sub DfSetSavedScanFolder(ByVal folderPath As String)
    Dim names As Variant, nm As Variant
    Dim ws As Worksheet
    names = Array(SHEET_ACTS, SHEET_INVOICES, SHEET_DESTROYED)
    For Each nm In names
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(nm))
        On Error GoTo 0
        If Not ws Is Nothing Then
            DfSetupScanHeader ws, folderPath
        End If
        Set ws = Nothing
    Next nm
End Sub

' =============================================================================
' ДОПОМІЖНІ ФУНКЦІЇ БАЛАНСУ ТА ФАЙЛОВОЇ СИСТЕМИ
' =============================================================================
Private Sub DfAddRecord( _
    ByRef dict As Object, _
    ByVal itemName As String, _
    ByVal statusText As String, _
    ByVal hasDate As Boolean, _
    ByVal rowDate As Date, _
    ByVal qty As Double, _
    ByVal unitDisplay As String, _
    ByVal docType As String, _
    ByVal docNum As String)

    Dim key As String
    Dim dStr As String
    Dim rec As Variant

    dStr = IIf(hasDate, CStr(CLng(rowDate)), "0")
    key = dStr & "||" & docType & "||" & docNum & "||" & statusText & "||" & unitDisplay & "||" & itemName

    If Not dict.exists(key) Then
        dict.Add key, Array(itemName, statusText, hasDate, rowDate, qty, unitDisplay, docType, docNum)
    Else
        rec = dict(key)
        rec(4) = CDbl(rec(4)) + qty
        dict(key) = rec
    End If
End Sub

Private Function DfSortKey(ByVal rec As Variant) As String
    Dim dPart As String
    If rec(2) = True Then
        dPart = Format$(CDate(rec(3)), "yyyy-mm-dd")
    Else
        dPart = "9999-99-99"
    End If
    DfSortKey = dPart & "|" & LCase$(CStr(rec(7))) & "|" & LCase$(CStr(rec(0)))
End Function

Private Function DfEnsureSheet(ByVal wb As Workbook, ByVal sheetName As String, ByVal afterWs As Worksheet) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=afterWs)
        ws.name = sheetName
    End If
    Set DfEnsureSheet = ws
End Function

Private Function DfIsSklad(ByVal u As String) As Boolean
    DfIsSklad = (Left$(LCase$(Trim$(u)), 5) = "склад")
End Function

Private Function DfIsWriteOff(ByVal u As String) As Boolean
    Dim t As String
    t = LCase$(Trim$(u))
    DfIsWriteOff = (InStr(1, t, "списан", vbTextCompare) > 0 Or _
                    InStr(1, t, "знищен", vbTextCompare) > 0 Or _
                    InStr(1, t, "втрат", vbTextCompare) > 0 Or _
                    InStr(1, t, "утиліз", vbTextCompare) > 0)
End Function

Private Function DfIsReturnToSklad(ByVal uFrom As String, ByVal docType As String, ByVal opType As String, ByVal dictInternal As Object) As Boolean
    If Len(uFrom) = 0 Then Exit Function
    If DfIsSklad(uFrom) Then Exit Function
    If StrComp(uFrom, "А4219", vbTextCompare) = 0 Then Exit Function
    If InStr(1, docType, "акт приймання-передач", vbTextCompare) > 0 Then Exit Function
    If dictInternal.exists(uFrom) Or opType = "внутрішнє переміщення" Then
        DfIsReturnToSklad = True
    End If
End Function

Private Function DfClean(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    s = Trim$(Replace(CStr(v), ChrW(160), " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    DfClean = s
End Function

Private Function DfSafeNum(ByVal v As Variant) As Double
    Dim s As String, decSep As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
            DfSafeNum = CDbl(v)
            Exit Function
    End Select
    s = Trim$(Replace(Replace(CStr(v), ChrW(160), ""), " ", ""))
    If Len(s) = 0 Then Exit Function
    decSep = Application.DecimalSeparator
    s = Replace(Replace(s, ".", decSep), ",", decSep)
    If IsNumeric(s) Then DfSafeNum = CDbl(s)
End Function

Private Function DfTryDate(ByVal v As Variant, ByRef d As Date) As Boolean
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        d = CDate(v)
        DfTryDate = True
    ElseIf IsNumeric(v) Then
        If CDbl(v) > 0 And CDbl(v) < 2958466 Then
            d = CDate(CDbl(v))
            DfTryDate = True
        End If
    ElseIf IsDate(v) Then
        d = CDate(v)
        DfTryDate = True
    End If
End Function

Private Function DfIsDirectory(ByVal p As String) As Boolean
    On Error Resume Next
    DfIsDirectory = ((GetAttr(p) And vbDirectory) = vbDirectory)
    On Error GoTo 0
End Function

Private Function DfFolderExists(ByVal p As String) As Boolean
    If Len(p) = 0 Then Exit Function
    DfFolderExists = DfIsDirectory(p)
End Function

Private Function DfGetFileExt(ByVal fileName As String) As String
    Dim pos As Long
    pos = InStrRev(fileName, ".")
    If pos > 0 Then DfGetFileExt = Mid$(fileName, pos + 1)
End Function

Private Function DfGetBaseName(ByVal fileName As String) As String
    Dim pos As Long
    pos = InStrRev(fileName, ".")
    If pos > 0 Then
        DfGetBaseName = Left$(fileName, pos - 1)
    Else
        DfGetBaseName = fileName
    End If
End Function

