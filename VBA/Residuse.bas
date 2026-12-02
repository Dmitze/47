Attribute VB_Name = "Residuse"
Option Explicit

Sub UpdateResiduse()

    Dim wbAllData As Workbook
    Dim wsAllData As Worksheet
    Dim wsResiduse As Worksheet
    Dim tbAllData As ListObject
    Dim ptUnitResiduse As PivotTable

    Dim errNum As Long
    Dim errDesc As String
    Dim pct As Single

    Set wbAllData = ThisWorkbook
    Set wsAllData = wbAllData.Worksheets("База")
    Set tbAllData = wsAllData.ListObjects("AllData")
    Set wsResiduse = wbAllData.Worksheets("Залишки по підрозділах")

    If tbAllData.DataBodyRange Is Nothing Then
        MsgBox "У таблиці AllData немає даних.", vbExclamation, "Залишки по підрозділах"
        Exit Sub
    End If

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' 1. Оновлюємо зведену таблицю зі списком найменувань (колонка A)
    On Error Resume Next
    Set ptUnitResiduse = wsResiduse.PivotTables("ptUnitResiduse")
    If Not ptUnitResiduse Is Nothing Then ptUnitResiduse.RefreshTable
    On Error GoTo ErrHandler

    ' 2. Очищаємо старі дані праворуч від D та значення в B8:B...
    wsResiduse.Range(wsResiduse.Cells(6, 4), wsResiduse.Cells(wsResiduse.Rows.count, wsResiduse.Columns.count)).Clear
    wsResiduse.Range(wsResiduse.Cells(8, 2), wsResiduse.Cells(wsResiduse.Rows.count, 2)).ClearContents

    ' 3. Зчитуємо базу в масив
    Dim data As Variant
    Dim nRows As Long, i As Long
    data = tbAllData.DataBodyRange.Value2
    nRows = UBound(data, 1)

    Dim colName As Long, colFrom As Long, colTo As Long
    Dim colIn As Long, colOut As Long, colDocType As Long, colOp As Long
    With tbAllData
        colName = .ListColumns("Найменування").Index
        colFrom = .ListColumns("Звідки").Index
        colTo = .ListColumns("Куди").Index
        colIn = .ListColumns("Надійшло").Index
        colOut = .ListColumns("Вибуло").Index
        colDocType = .ListColumns("Тип документа").Index
        colOp = .ListColumns("Запасне поле2").Index
    End With

    ' Прохід 1: формуємо словник внутрішніх підрозділів
    Dim dictInternal As Object
    Set dictInternal = CreateObject("Scripting.Dictionary")
    dictInternal.CompareMode = vbTextCompare

    Dim uFrom As String, uTo As String
    Dim vIn As Double, vOut As Double

    For i = 1 To nRows
        uFrom = ResCleanText(data(i, colFrom))
        uTo = ResCleanText(data(i, colTo))
        vOut = ResSafeNum(data(i, colOut))

        If ResIsSklad(uFrom) And vOut > 0 And Len(uTo) > 0 Then
            If Not ResIsSklad(uTo) And Not ResIsWriteOff(uTo) Then
                dictInternal(uTo) = True
            End If
        ElseIf ResIsWriteOff(uTo) And vOut > 0 And Len(uFrom) > 0 Then
            If Not ResIsSklad(uFrom) Then
                dictInternal(uFrom) = True
            End If
        End If
    Next i

    ' Прохід 2: агрегація за статусами (логіка Common.gs / Config.gs)
    ' dictItemStat(itemName)       = Array(Отримано, Видано, Повернено, Знищено)
    ' dictUnitStat(unit)(itemName) = Array(Видано, Повернено, Знищено)
    Dim dictItemStat As Object, dictUnitStat As Object, dictUnit As Object
    Set dictItemStat = CreateObject("Scripting.Dictionary")
    dictItemStat.CompareMode = vbTextCompare
    Set dictUnitStat = CreateObject("Scripting.Dictionary")
    dictUnitStat.CompareMode = vbTextCompare

    Dim itemName As String, docType As String, opType As String
    Dim qty As Double

    For i = 1 To nRows
        itemName = ResCleanText(data(i, colName))
        If Len(itemName) > 0 Then
            uFrom = ResCleanText(data(i, colFrom))
            uTo = ResCleanText(data(i, colTo))
            vIn = ResSafeNum(data(i, colIn))
            vOut = ResSafeNum(data(i, colOut))
            docType = LCase$(ResCleanText(data(i, colDocType)))
            opType = LCase$(ResCleanText(data(i, colOp)))

            If ResIsWriteOff(uTo) Then
                ' Статус "Знищено": списується з підрозділу, на Склад НЕ впливає
                If vOut > 0 Then qty = vOut Else qty = vIn
                If qty > 0 Then
                    ResAddItemStat dictItemStat, itemName, 3, qty
                    If Len(uFrom) > 0 And Not ResIsSklad(uFrom) Then
                        ResAddUnitStat dictUnitStat, uFrom, itemName, 2, qty
                    End If
                End If

            ElseIf ResIsSklad(uFrom) And Not ResIsSklad(uTo) Then
                ' Статус "Видано": зі Складу на підрозділ
                If vOut > 0 Then qty = vOut Else qty = vIn
                If qty > 0 Then
                    ResAddItemStat dictItemStat, itemName, 1, qty
                    If Len(uTo) > 0 Then
                        ResAddUnitStat dictUnitStat, uTo, itemName, 0, qty
                    End If
                End If

            ElseIf ResIsSklad(uTo) And Not ResIsSklad(uFrom) Then
                ' Статус "Повернено" або "Отримано"
                If vIn > 0 Then qty = vIn Else qty = vOut
                If qty > 0 Then
                    If ResIsReturnToSklad(uFrom, docType, opType, dictInternal) Then
                        ResAddItemStat dictItemStat, itemName, 2, qty
                        ResAddUnitStat dictUnitStat, uFrom, itemName, 1, qty
                    Else
                        ResAddItemStat dictItemStat, itemName, 0, qty
                    End If
                End If

            ElseIf Len(uFrom) > 0 And Len(uTo) > 0 And StrComp(uFrom, uTo, vbTextCompare) <> 0 Then
                ' Пряма передача між двома підрозділами (Склад не змінюється)
                If vOut > 0 Then qty = vOut Else qty = vIn
                If qty > 0 Then
                    ResAddUnitStat dictUnitStat, uFrom, itemName, 1, qty
                    ResAddUnitStat dictUnitStat, uTo, itemName, 0, qty
                End If
            End If
        End If

        If i Mod 500 = 0 Then
            pct = CSng(i / nRows * 50)
            Call ProgressBar.Progress(pct)
        End If
    Next i

    ' 4. Відбираємо підрозділи з фактичним залишком > 0: max(0, Видано - Повернено - Знищено)
    Dim dictActiveUnits As Object
    Set dictActiveUnits = CreateObject("Scripting.Dictionary")
    dictActiveUnits.CompareMode = vbTextCompare

    Dim uKey As Variant, iKey As Variant, uStat As Variant
    Dim netVal As Double

    For Each uKey In dictUnitStat.Keys
        If Not ResIsWriteOff(CStr(uKey)) And Not ResIsSklad(CStr(uKey)) Then
            Set dictUnit = dictUnitStat(uKey)
            For Each iKey In dictUnit.Keys
                uStat = dictUnit(iKey)
                netVal = Round(CDbl(uStat(0)) - CDbl(uStat(1)) - CDbl(uStat(2)), 6)
                If netVal > 0 Then
                    dictActiveUnits(CStr(uKey)) = True
                    Exit For
                End If
            Next iKey
        End If
    Next uKey

    Dim lastRow As Long, lastCol As Long, colDestroyed As Long
    lastRow = wsResiduse.Cells(wsResiduse.Rows.count, "A").End(xlUp).Row
    If lastRow < 8 Then GoTo CleanExit

    wsResiduse.Cells(6, 2).value = "Отримано на Склад"
    wsResiduse.Cells(6, 4).value = "Склад"

    ' Сортуємо підрозділи за алфавітом (починаючи з колонки E = 5)
    Dim arrUnits As Variant
    Dim j As Long, tmp As Variant
    If dictActiveUnits.count > 0 Then
        arrUnits = dictActiveUnits.Keys
        For i = LBound(arrUnits) To UBound(arrUnits) - 1
            For j = i + 1 To UBound(arrUnits)
                If LCase$(CStr(arrUnits(i))) > LCase$(CStr(arrUnits(j))) Then
                    tmp = arrUnits(i)
                    arrUnits(i) = arrUnits(j)
                    arrUnits(j) = tmp
                End If
            Next j
        Next i

        For i = LBound(arrUnits) To UBound(arrUnits)
            wsResiduse.Cells(6, 5 + i).value = arrUnits(i)
        Next i
        lastCol = 5 + UBound(arrUnits)
    Else
        lastCol = 4
    End If

    ' Остання колонка — "Знищено"
    lastCol = lastCol + 1
    colDestroyed = lastCol
    wsResiduse.Cells(6, colDestroyed).value = "Знищено"

    ' 5. Формуємо масиви виводу
    Dim nDataRows As Long, nRightCols As Long
    nDataRows = lastRow - 7
    nRightCols = lastCol - 3   ' колонки D..lastCol (1 = Склад, 2..n-1 = Підрозділи, n = Знищено)

    Dim colNamesA As Variant, headersRight As Variant
    colNamesA = wsResiduse.Range(wsResiduse.Cells(8, 1), wsResiduse.Cells(lastRow, 1)).Value2
    headersRight = wsResiduse.Range(wsResiduse.Cells(6, 4), wsResiduse.Cells(6, lastCol)).Value2

    Dim outB() As Variant, outMatrix() As Variant
    ReDim outB(1 To nDataRows, 1 To 1)
    ReDim outMatrix(1 To nDataRows, 1 To nRightCols)

    Dim r As Long, cIdx As Long
    Dim rowName As String, colUnit As String
    Dim st As Variant
    Dim valOtry As Double, valSaldo As Double, valZny As Double

    For r = 1 To nDataRows
        If nDataRows = 1 Then
            rowName = ResCleanText(colNamesA)
        Else
            rowName = ResCleanText(colNamesA(r, 1))
        End If

        If Len(rowName) > 0 And _
           LCase$(rowName) <> "загальний підсумок" And _
           LCase$(rowName) <> "grand total" Then

            If dictItemStat.exists(rowName) Then
                st = dictItemStat(rowName)

                ' Колонка B: Отримано на Склад (зовнішній прихід)
                valOtry = Round(CDbl(st(0)), 6)
                If valOtry > 0 Then outB(r, 1) = valOtry

                ' Колонка D (cIdx = 1): На складі = (Отримано + Повернено) - Видано
                valSaldo = Round(CDbl(st(0)) + CDbl(st(2)) - CDbl(st(1)), 6)
                If valSaldo > 0 Then outMatrix(r, 1) = valSaldo

                ' Остання колонка: Знищено
                valZny = Round(CDbl(st(3)), 6)
                If valZny > 0 Then outMatrix(r, nRightCols) = valZny
            End If

            ' Колонки підрозділів (cIdx = 2 .. nRightCols - 1): max(0, Видано - Повернено - Знищено)
            If nRightCols > 2 Then
                For cIdx = 2 To nRightCols - 1
                    colUnit = CStr(headersRight(1, cIdx))
                    If dictUnitStat.exists(colUnit) Then
                        Set dictUnit = dictUnitStat(colUnit)
                        If dictUnit.exists(rowName) Then
                            uStat = dictUnit(rowName)
                            netVal = Round(CDbl(uStat(0)) - CDbl(uStat(1)) - CDbl(uStat(2)), 6)
                            If netVal > 0 Then outMatrix(r, cIdx) = netVal
                        End If
                    End If
                Next cIdx
            End If
        End If

        If r Mod 100 = 0 Then
            pct = CSng(50 + (r / nDataRows * 45))
            Call ProgressBar.Progress(pct)
        End If
    Next r

    wsResiduse.Range("B8").Resize(nDataRows, 1).value = outB
    wsResiduse.Range("D8").Resize(nDataRows, nRightCols).value = outMatrix

    ' 6. Дизайн таблиці
    FormatResiduseTable wsResiduse, lastRow, lastCol, colDestroyed
    pct = 100
    Call ProgressBar.Progress(pct)

CleanExit:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    errNum = Err.Number
    errDesc = Err.Description
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Помилка оновлення звіту (" & errNum & "): " & errDesc, vbCritical, "Залишки по підрозділах"

End Sub

Private Sub FormatResiduseTable(ByVal ws As Worksheet, ByVal lastRow As Long, ByVal lastCol As Long, ByVal colDestroyed As Long)
    Dim rngHeader As Range, rngData As Range, rngAll As Range
    Dim r As Long, c As Long

    Set rngHeader = ws.Range(ws.Cells(6, 1), ws.Cells(6, lastCol))
    Set rngData = ws.Range(ws.Cells(8, 1), ws.Cells(lastRow, lastCol))
    Set rngAll = ws.Range(ws.Cells(6, 1), ws.Cells(lastRow, lastCol))

    With rngHeader
        .Interior.Color = RGB(31, 78, 120)
        .Font.name = "Calibri"
        .Font.Size = 11
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .RowHeight = 32
    End With

    With rngData
        .Font.name = "Calibri"
        .Font.Size = 10
        .Font.Bold = False
        .Font.Color = RGB(0, 0, 0)
        .VerticalAlignment = xlCenter
        .Interior.ColorIndex = xlNone
    End With

    For r = 8 To lastRow
        If r Mod 2 = 1 Then
            ws.Range(ws.Cells(r, 1), ws.Cells(r, lastCol)).Interior.Color = RGB(242, 246, 250)
        End If
    Next r

    ws.Range(ws.Cells(8, 1), ws.Cells(lastRow, 1)).HorizontalAlignment = xlLeft
    With ws.Range(ws.Cells(8, 2), ws.Cells(lastRow, lastCol))
        .HorizontalAlignment = xlCenter
        .NumberFormat = "#,##0.###"
    End With

    ' Підсвітка колонки B ("Отримано на Склад")
    With ws.Range(ws.Cells(8, 2), ws.Cells(lastRow, 2))
        .Font.Bold = True
        .Interior.Color = RGB(234, 241, 221)
    End With

    ' Підсвітка колонки D ("Склад")
    With ws.Cells(6, 4)
        .Interior.Color = RGB(56, 118, 29)
        .Font.Color = RGB(255, 255, 255)
    End With
    With ws.Range(ws.Cells(8, 4), ws.Cells(lastRow, 4))
        .Font.Bold = True
        .Interior.Color = RGB(198, 224, 180)
    End With

    ' Підсвітка колонки "Знищено"
    With ws.Cells(6, colDestroyed)
        .Interior.Color = RGB(192, 0, 0)
        .Font.Color = RGB(255, 255, 255)
    End With
    With ws.Range(ws.Cells(8, colDestroyed), ws.Cells(lastRow, colDestroyed))
        .Font.Bold = True
        .Font.Color = RGB(192, 0, 0)
        .Interior.Color = RGB(255, 230, 230)
    End With

    With rngAll.Borders
        .LineStyle = xlContinuous
        .Color = RGB(191, 191, 191)
        .Weight = xlThin
    End With
    rngHeader.Borders(xlEdgeBottom).Weight = xlMedium
    rngHeader.Borders(xlEdgeBottom).Color = RGB(31, 78, 120)

    ws.Columns(2).ColumnWidth = 14
    If lastCol >= 4 Then
        ws.Range(ws.Cells(6, 4), ws.Cells(6, lastCol)).EntireColumn.AutoFit
        For c = 4 To lastCol
            If ws.Columns(c).ColumnWidth < 11 Then ws.Columns(c).ColumnWidth = 11
            If ws.Columns(c).ColumnWidth > 22 Then ws.Columns(c).ColumnWidth = 22
        Next c
    End If
End Sub

Private Sub ResAddItemStat(ByRef dict As Object, ByVal itemName As String, ByVal idx As Long, ByVal qty As Double)
    Dim a As Variant
    If Not dict.exists(itemName) Then
        dict.Add itemName, Array(0#, 0#, 0#, 0#)
    End If
    a = dict(itemName)
    a(idx) = CDbl(a(idx)) + qty
    dict(itemName) = a
End Sub

Private Sub ResAddUnitStat(ByRef dictUnits As Object, ByVal unitName As String, ByVal itemName As String, ByVal idx As Long, ByVal qty As Double)
    Dim d As Object
    Dim a As Variant
    If Not dictUnits.exists(unitName) Then
        Set d = CreateObject("Scripting.Dictionary")
        d.CompareMode = vbTextCompare
        dictUnits.Add unitName, d
    Else
        Set d = dictUnits(unitName)
    End If
    If Not d.exists(itemName) Then
        d.Add itemName, Array(0#, 0#, 0#)
    End If
    a = d(itemName)
    a(idx) = CDbl(a(idx)) + qty
    d(itemName) = a
End Sub

Private Function ResIsSklad(ByVal u As String) As Boolean
    ResIsSklad = (Left$(LCase$(Trim$(u)), 5) = "склад")
End Function

Private Function ResIsWriteOff(ByVal u As String) As Boolean
    Dim t As String
    t = LCase$(Trim$(u))
    ResIsWriteOff = (InStr(1, t, "списан", vbTextCompare) > 0 Or InStr(1, t, "знищен", vbTextCompare) > 0)
End Function

Private Function ResIsReturnToSklad(ByVal uFrom As String, ByVal docType As String, ByVal opType As String, ByVal dictInternal As Object) As Boolean
    If Len(uFrom) = 0 Then Exit Function
    If ResIsSklad(uFrom) Then Exit Function
    If StrComp(uFrom, "А4219", vbTextCompare) = 0 Then Exit Function
    If InStr(1, docType, "акт приймання-передач", vbTextCompare) > 0 Then Exit Function
    If dictInternal.exists(uFrom) Or opType = "внутрішнє переміщення" Then
        ResIsReturnToSklad = True
    End If
End Function

Private Function ResCleanText(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    s = Trim$(Replace(CStr(v), ChrW(160), " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    ResCleanText = s
End Function

Private Function ResSafeNum(ByVal v As Variant) As Double
    Dim s As String, decSep As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
            ResSafeNum = CDbl(v)
            Exit Function
    End Select
    s = Trim$(Replace(Replace(CStr(v), ChrW(160), ""), " ", ""))
    If Len(s) = 0 Then Exit Function
    decSep = Application.DecimalSeparator
    s = Replace(Replace(s, ".", decSep), ",", decSep)
    If IsNumeric(s) Then ResSafeNum = CDbl(s)
End Function

