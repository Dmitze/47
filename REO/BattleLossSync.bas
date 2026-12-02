Attribute VB_Name = "BattleLossSync"
Option Explicit

Private Const LOSS_SHEET As String = "2_Бойові_втрати_та_знищено"
Private Const BASE_SHEET As String = "База"
Private Const RES2_SHEET As String = "Залишки по підрозділах2"
Private Const DICT_SHEET As String = "Довідники"

' =====================================================================
'  1. Додавання позиції про знищене / втрачене майно із залишків
' =====================================================================
Public Sub AddBattleLossFromResiduse()
    Dim wb As Workbook
    Dim wsLoss As Worksheet, wsRes2 As Worksheet
    Dim lastResRow As Long, i As Long, validCount As Long
    Dim resData As Variant
    Dim poolList() As Variant
    Dim dictRowByGoods As Object
    Dim goodsTxt As String
    Dim frm As UserForm1
    Dim selectedGoods As String
    Dim srcRow As Long

    Dim itemName As String, itemUom As String, itemCode As String
    Dim itemSerial As String, itemSubAcc As String, itemUnit As String
    Dim itemPrice As Double, restQty As Double

    Dim qtyInput As String, qtyVal As Double
    Dim evtDateStr As String, serialStr As String
    Dim repDateStr As String, repNumStr As String, statusStr As String

    Set wb = ThisWorkbook
    Set wsLoss = wb.Worksheets(LOSS_SHEET)
    Set wsRes2 = wb.Worksheets(RES2_SHEET)

    lastResRow = wsRes2.Cells(wsRes2.Rows.count, "B").End(xlUp).Row
    If lastResRow < 3 Then
        If MsgBox("На аркуші «Залишки по підрозділах2» ще немає даних." & vbCrLf & _
                  "Оновити залишки з аркуша «База» зараз?", vbYesNo + vbQuestion, "Оновлення залишків") = vbYes Then
            Call UpdateResiduseDetailedAll
            lastResRow = wsRes2.Cells(wsRes2.Rows.count, "B").End(xlUp).Row
        End If
        If lastResRow < 3 Then
            MsgBox "Залишків не знайдено. Спочатку імпортуйте накладні у «База» або введіть рядок у таблицю вручну.", vbInformation, "Знищене майно"
            Exit Sub
        End If
    End If

    resData = wsRes2.Range("A3:N" & lastResRow).Value2
    Set dictRowByGoods = CreateObject("Scripting.Dictionary")
    dictRowByGoods.CompareMode = vbTextCompare

    validCount = 0
    For i = 1 To UBound(resData, 1)
        If BLS_SafeNum(resData(i, 4)) > 0 And Len(BLS_Clean(resData(i, 2))) > 0 Then
            goodsTxt = BLS_Clean(resData(i, 14))
            If Len(goodsTxt) > 0 And Not dictRowByGoods.exists(goodsTxt) Then
                dictRowByGoods.Add goodsTxt, i
                validCount = validCount + 1
            End If
        End If
    Next i

    If validCount = 0 Then
        MsgBox "Позицій із додатним залишком не знайдено.", vbExclamation, "Знищене майно"
        Exit Sub
    End If

    ReDim poolList(1 To validCount, 1 To 1)
    Dim k As Variant, idx As Long
    idx = 0
    For Each k In dictRowByGoods.Keys
        idx = idx + 1
        poolList(idx, 1) = CStr(k)
    Next k

    Set frm = New UserForm1
    frm.Caption = "Виберіть знищене/втрачене майно"
    frm.ListData = poolList
    frm.show

    If frm.ListBox1.ListIndex = -1 Then
        Unload frm
        Exit Sub
    End If
    selectedGoods = BLS_Clean(frm.ListBox1.value)
    Unload frm

    If Not dictRowByGoods.exists(selectedGoods) Then
        MsgBox "Обрану позицію не знайдено у списку залишків.", vbExclamation, "Знищене майно"
        Exit Sub
    End If

    srcRow = CLng(dictRowByGoods(selectedGoods))
    itemName = BLS_Clean(resData(srcRow, 2))
    itemPrice = BLS_SafeNum(resData(srcRow, 3))
    restQty = BLS_SafeNum(resData(srcRow, 4))
    itemSerial = BLS_Clean(resData(srcRow, 5))
    itemUom = BLS_Clean(resData(srcRow, 7))
    itemCode = BLS_Clean(resData(srcRow, 8))
    itemSubAcc = BLS_Clean(resData(srcRow, 11))
    itemUnit = BLS_Clean(resData(srcRow, 12))
    If Len(itemUom) = 0 Then itemUom = "шт"
    If Len(itemCode) = 0 Then itemCode = "б/н"

    Do
        qtyInput = InputBox("Вкажіть кількість знищеного/втраченого майна" & vbCrLf & _
                            "(поточний залишок: " & restQty & " " & itemUom & "):", itemName, "1")
        If Len(Trim$(qtyInput)) = 0 Then Exit Sub
        qtyVal = BLS_SafeNum(qtyInput)
        If qtyVal <= 0 Then
            MsgBox "Кількість має бути числом більше 0.", vbExclamation, "Перевірка кількості"
        Else
            If qtyVal > restQty Then
                If MsgBox("Введена кількість (" & qtyVal & ") перевищує поточний залишок (" & restQty & "). Продовжити?", _
                          vbYesNo + vbQuestion, "Перевищення залишку") = vbNo Then
                    qtyVal = 0
                End If
            End If
            If qtyVal > 0 Then Exit Do
        End If
    Loop

    evtDateStr = InputBox("Дата події (втрати) у форматі ДД.ММ.РРРР:", itemName, Format$(Date, "dd.mm.yyyy"))
    If StrPtr(evtDateStr) = 0 Then Exit Sub

    serialStr = InputBox("Заводський / Серійний номер:", itemName, itemSerial)
    If StrPtr(serialStr) = 0 Then Exit Sub

    repDateStr = InputBox("Дата Рапорту командира:", itemName, "Рапорт від " & Format$(Date, "dd.mm.yyyy"))
    If StrPtr(repDateStr) = 0 Then Exit Sub

    repNumStr = InputBox("№ Рапорту командира / Витягу ЖБД:", itemName, "")
    If StrPtr(repNumStr) = 0 Then Exit Sub

    statusStr = InputBox("Поточний статус списання:", itemName, "На розгляді комісії в/ч")
    If StrPtr(statusStr) = 0 Then Exit Sub

    Dim totalRow As Long, targetRow As Long
    totalRow = BLS_EnsureTableLayout(wsLoss)

    If totalRow = 6 And Len(BLS_Clean(wsLoss.Cells(5, 3).value)) = 0 Then
        targetRow = 5
    Else
        wsLoss.Rows(totalRow).Insert Shift:=xlDown
        targetRow = totalRow
        totalRow = totalRow + 1
        wsLoss.Rows(targetRow - 1).Copy
        wsLoss.Rows(targetRow).PasteSpecial Paste:=xlPasteFormats
        Application.CutCopyMode = False
    End If

    With wsLoss
        .Cells(targetRow, 1).value = targetRow - 4
        .Cells(targetRow, 2).value = Trim$(evtDateStr)
        .Cells(targetRow, 3).value = itemName
        .Cells(targetRow, 4).value = Trim$(serialStr)
        .Cells(targetRow, 5).value = qtyVal
        .Cells(targetRow, 6).value = itemPrice
        .Cells(targetRow, 7).Formula = "=E" & targetRow & "*F" & targetRow
        .Cells(targetRow, 8).value = Trim$(repDateStr)
        .Cells(targetRow, 9).value = Trim$(repNumStr)
        .Cells(targetRow, 10).value = Trim$(statusStr)
        .Cells(targetRow, 11).ClearContents
        .Cells(targetRow, 12).value = itemUom
        .Cells(targetRow, 13).value = itemCode
        .Cells(targetRow, 14).value = itemSubAcc
        .Cells(targetRow, 15).value = itemUnit
    End With

    BLS_RefreshLossTotals wsLoss, totalRow
    MsgBox "Позицію додано до журналу втрат. Натисніть «Перенести в Базу», щоб врахувати списання в залишках.", vbInformation, "Знищене майно"
End Sub

' =====================================================================
'  2. Перенесення записів з «2_Бойові_втрати_та_знищено» у «База» (AllData)
' =====================================================================
Public Sub TransferBattleLossesToBase()
    Dim wb As Workbook
    Dim wsLoss As Worksheet, wsBase As Worksheet, wsRes2 As Worksheet, wsDict As Worksheet
    Dim tbAll As ListObject
    Dim totalRow As Long, r As Long, pendingCount As Long
    Dim defaultUnit As String, defaultMvo As String

    Dim dictMetaExact As Object, dictMetaName As Object, dictDup As Object
    Dim rowsToAdd() As Variant
    Dim rowIndices() As Long
    Dim nCols As Long, addIdx As Long

    Set wb = ThisWorkbook
    Set wsLoss = wb.Worksheets(LOSS_SHEET)
    Set wsBase = wb.Worksheets(BASE_SHEET)
    Set wsRes2 = wb.Worksheets(RES2_SHEET)
    Set wsDict = wb.Worksheets(DICT_SHEET)
    Set tbAll = wsBase.ListObjects("AllData")

    totalRow = BLS_EnsureTableLayout(wsLoss)

    pendingCount = 0
    For r = 5 To totalRow - 1
        If Len(BLS_Clean(wsLoss.Cells(r, 3).value)) > 0 And Len(BLS_Clean(wsLoss.Cells(r, 11).value)) = 0 Then
            If BLS_SafeNum(wsLoss.Cells(r, 5).value) > 0 Then
                pendingCount = pendingCount + 1
            End If
        End If
    Next r

    If pendingCount = 0 Then
        MsgBox "Немає нових рядків для перенесення в «База» (усі заповнені рядки вже перенесені).", vbInformation, "Перенесення в Базу"
        Exit Sub
    End If

    defaultUnit = BLS_ResolveDefaultUnit(wsLoss, wsBase, wsRes2, wsDict, totalRow)
    If Len(defaultUnit) = 0 Then
        MsgBox "Не вказано підрозділ-відправник («Звідки»). Перенесення скасовано.", vbExclamation, "Перенесення в Базу"
        Exit Sub
    End If
    defaultMvo = BLS_ResolveDefaultMvo(wsDict, defaultUnit)

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set dictMetaExact = CreateObject("Scripting.Dictionary")
    dictMetaExact.CompareMode = vbTextCompare
    Set dictMetaName = CreateObject("Scripting.Dictionary")
    dictMetaName.CompareMode = vbTextCompare
    Set dictDup = CreateObject("Scripting.Dictionary")
    dictDup.CompareMode = vbTextCompare

    BLS_BuildLookups wsRes2, tbAll, dictMetaExact, dictMetaName, dictDup

    nCols = tbAll.ListColumns.count
    If nCols < 27 Then nCols = 27
    ReDim rowsToAdd(1 To pendingCount, 1 To nCols)
    ReDim rowIndices(1 To pendingCount)
    addIdx = 0

    Dim itemName As String, serialNum As String, repDateTxt As String, repNumTxt As String
    Dim statusTxt As String, uom As String, itemCode As String, subAcc As String, rowUnit As String
    Dim qty As Double, price As Double, evtDate As Date
    Dim docNum As String, basisTxt As String, docTypeTxt As String
    Dim exactKey As String, meta As Variant, dupKey As String
    Dim skippedDup As Long
    skippedDup = 0

    For r = 5 To totalRow - 1
        itemName = BLS_Clean(wsLoss.Cells(r, 3).value)
        If Len(itemName) > 0 And Len(BLS_Clean(wsLoss.Cells(r, 11).value)) = 0 Then
            qty = BLS_SafeNum(wsLoss.Cells(r, 5).value)
            If qty > 0 Then
                price = BLS_SafeNum(wsLoss.Cells(r, 6).value)
                serialNum = BLS_Clean(wsLoss.Cells(r, 4).value)
                repDateTxt = BLS_Clean(wsLoss.Cells(r, 8).value)
                repNumTxt = BLS_Clean(wsLoss.Cells(r, 9).value)
                statusTxt = BLS_Clean(wsLoss.Cells(r, 10).value)

                If Not BLS_TryParseDate(wsLoss.Cells(r, 2).value, evtDate) Then
                    If Not BLS_TryParseDate(repDateTxt, evtDate) Then evtDate = Date
                End If

                uom = BLS_Clean(wsLoss.Cells(r, 12).value)
                itemCode = BLS_Clean(wsLoss.Cells(r, 13).value)
                subAcc = BLS_Clean(wsLoss.Cells(r, 14).value)
                rowUnit = BLS_Clean(wsLoss.Cells(r, 15).value)
                If Len(rowUnit) = 0 Then rowUnit = defaultUnit

                exactKey = itemName & "||" & CStr(price)
                If dictMetaExact.exists(exactKey) Then
                    meta = dictMetaExact(exactKey)
                ElseIf dictMetaName.exists(itemName) Then
                    meta = dictMetaName(itemName)
                Else
                    meta = Empty
                End If

                If Not IsEmpty(meta) Then
                    If Len(uom) = 0 Then uom = CStr(meta(0))
                    If Len(itemCode) = 0 Then itemCode = CStr(meta(1))
                    If Len(subAcc) = 0 Then subAcc = CStr(meta(2))
                End If
                If Len(uom) = 0 Then uom = "шт"
                If Len(itemCode) = 0 Then itemCode = "б/н"

                docNum = repNumTxt
                If Len(docNum) = 0 Then docNum = repDateTxt
                If Len(docNum) = 0 Then docNum = "Втрата_" & Format$(evtDate, "dd.mm.yyyy")

                basisTxt = Trim$(repDateTxt & " " & repNumTxt)
                If Len(statusTxt) > 0 Then
                    If Len(basisTxt) > 0 Then basisTxt = basisTxt & " (" & statusTxt & ")" Else basisTxt = statusTxt
                End If

                If InStr(1, LCase$(statusTxt), "списано наказ", vbTextCompare) > 0 Then
                    docTypeTxt = "Акт списання"
                Else
                    docTypeTxt = "Рапорт (знищено)"
                End If

                dupKey = itemName & "||" & docNum & "||" & CStr(qty) & "||" & serialNum & "||" & rowUnit
                If dictDup.exists(dupKey) Then
                    wsLoss.Cells(r, 11).value = "Вже є в Базі"
                    skippedDup = skippedDup + 1
                Else
                    dictDup(dupKey) = True
                    addIdx = addIdx + 1
                    rowIndices(addIdx) = r

                    rowsToAdd(addIdx, 1) = Date                   ' A: Дата внесення
                    rowsToAdd(addIdx, 2) = itemName               ' B: Найменування
                    rowsToAdd(addIdx, 4) = uom                    ' D: Одиниця виміру
                    rowsToAdd(addIdx, 5) = 5                      ' E: Категорія
                    rowsToAdd(addIdx, 6) = ""                     ' F: Надійшло
                    rowsToAdd(addIdx, 7) = qty                    ' G: Вибуло
                    rowsToAdd(addIdx, 8) = rowUnit                ' H: Звідки (Підрозділ)
                    rowsToAdd(addIdx, 9) = "Списане"              ' I: Куди
                    rowsToAdd(addIdx, 10) = defaultMvo            ' J: МВО звідки
                    rowsToAdd(addIdx, 12) = basisTxt              ' L: Підстава
                    rowsToAdd(addIdx, 13) = evtDate               ' M: Дата документа
                    rowsToAdd(addIdx, 14) = docNum                ' N: № документа
                    rowsToAdd(addIdx, 16) = serialNum             ' P: Примітка (серійний)
                    rowsToAdd(addIdx, 18) = itemCode              ' R: Код номенклатури
                    rowsToAdd(addIdx, 20) = price                 ' T: Ціна
                    rowsToAdd(addIdx, 22) = "витрата"             ' V: Поле 10
                    rowsToAdd(addIdx, 24) = subAcc                ' X: Поле 12 (субрахунок)
                    rowsToAdd(addIdx, 25) = docTypeTxt            ' Y: Тип документа
                    rowsToAdd(addIdx, 26) = "вибуття"             ' Z: Запасне поле2
                    rowsToAdd(addIdx, 27) = 5                     ' AA: Запасне поле3
                End If
            End If
        End If
    Next r

    If addIdx > 0 Then
        Dim outBlock() As Variant
        Dim c As Long, kRow As Long
        ReDim outBlock(1 To addIdx, 1 To nCols)
        For kRow = 1 To addIdx
            For c = 1 To nCols
                outBlock(kRow, c) = rowsToAdd(kRow, c)
            Next c
        Next kRow

        If wsBase.FilterMode Then wsBase.ShowAllData

        Dim startRow As Long, firstRowEmpty As Boolean
        firstRowEmpty = False
        If tbAll.DataBodyRange Is Nothing Then
            startRow = tbAll.HeaderRowRange.Row + 1
        ElseIf tbAll.ListRows.count = 1 And Len(BLS_Clean(tbAll.DataBodyRange.Cells(1, 2).value)) = 0 Then
            startRow = tbAll.DataBodyRange.Row
            firstRowEmpty = True
        Else
            startRow = tbAll.DataBodyRange.Row + tbAll.ListRows.count
        End If

        wsBase.Range(wsBase.Cells(startRow, 1), wsBase.Cells(startRow + addIdx - 1, nCols)).value = outBlock
        If tbAll.DataBodyRange Is Nothing Or (startRow + addIdx - 1) > (tbAll.HeaderRowRange.Row + tbAll.ListRows.count) Then
            Dim loObj As Object
            Set loObj = tbAll
            loObj.Resize wsBase.Range(wsBase.Cells(tbAll.HeaderRowRange.Row, 1), wsBase.Cells(startRow + addIdx - 1, nCols))
        End If

        For kRow = 1 To addIdx
            wsLoss.Cells(rowIndices(kRow), 11).value = "Так (" & Format$(Date, "dd.mm.yyyy") & ")"
            If Len(BLS_Clean(wsLoss.Cells(rowIndices(kRow), 15).value)) = 0 Then
                wsLoss.Cells(rowIndices(kRow), 15).value = defaultUnit
            End If
        Next kRow
    End If

CleanExit:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    If addIdx > 0 Then
        Call UpdateResiduseDetailedAll
        MsgBox "Перенесено в «База»: " & addIdx & " поз." & _
               IIf(skippedDup > 0, vbCrLf & "Пропущено дублікатів: " & skippedDup, ""), _
               vbInformation, "Перенесення завершено"
    ElseIf skippedDup > 0 Then
        MsgBox "Усі рядки вже були перенесені в «База» раніше (" & skippedDup & ").", vbInformation, "Перенесення в Базу"
    End If
    Exit Sub

ErrHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Помилка при перенесенні втрат у Базу: " & Err.Description, vbCritical, "BattleLossSync"
End Sub

Private Function BLS_EnsureTableLayout(ByVal ws As Worksheet) As Long
    Dim lastR As Long, r As Long, totalRow As Long
    lastR = ws.Cells(ws.Rows.count, 3).End(xlUp).Row
    If lastR < 7 Then lastR = 7
    Dim lastA As Long
    lastA = ws.Cells(ws.Rows.count, 1).End(xlUp).Row
    If lastA > lastR Then lastR = lastA

    totalRow = 0
    For r = 5 To lastR
        If InStr(1, BLS_Clean(ws.Cells(r, 1).value), "РАЗОМ", vbTextCompare) > 0 Then
            totalRow = r
            Exit For
        End If
    Next r

    If totalRow = 0 Then
        totalRow = lastR + 1
        If totalRow < 6 Then totalRow = 6
        ws.Cells(totalRow, 1).value = "РАЗОМ ЗНИЩЕНО ТА СПИСАНО:"
    End If

    If Len(BLS_Clean(ws.Cells(4, 11).value)) = 0 Then ws.Cells(4, 11).value = "Перенесено в Базу"
    If Len(BLS_Clean(ws.Cells(4, 12).value)) = 0 Then ws.Cells(4, 12).value = "Од. вим."
    If Len(BLS_Clean(ws.Cells(4, 13).value)) = 0 Then ws.Cells(4, 13).value = "Код номенклатури"
    If Len(BLS_Clean(ws.Cells(4, 14).value)) = 0 Then ws.Cells(4, 14).value = "Субрахунок"
    If Len(BLS_Clean(ws.Cells(4, 15).value)) = 0 Then ws.Cells(4, 15).value = "Підрозділ"

    BLS_EnsureTableLayout = totalRow
End Function

Private Sub BLS_RefreshLossTotals(ByVal ws As Worksheet, ByVal totalRow As Long)
    Dim r As Long, lastData As Long
    lastData = totalRow - 1
    If lastData < 5 Then Exit Sub
    For r = 5 To lastData
        If Len(BLS_Clean(ws.Cells(r, 3).value)) > 0 Then
            ws.Cells(r, 1).value = r - 4
            ws.Cells(r, 7).Formula = "=E" & r & "*F" & r
        End If
    Next r
    ws.Cells(totalRow, 5).Formula = "=SUM(E5:E" & lastData & ")"
    ws.Cells(totalRow, 7).Formula = "=SUM(G5:G" & lastData & ")"
End Sub

Private Function BLS_ResolveDefaultUnit(ByVal wsLoss As Worksheet, ByVal wsBase As Worksheet, _
                                        ByVal wsRes2 As Worksheet, ByVal wsDict As Worksheet, _
                                        ByVal totalRow As Long) As String
    Dim r As Long, u As String
    For r = 5 To totalRow - 1
        u = BLS_Clean(wsLoss.Cells(r, 15).value)
        If Len(u) > 0 Then
            BLS_ResolveDefaultUnit = u
            Exit Function
        End If
    Next r

    Dim dictUnits As Object
    Set dictUnits = CreateObject("Scripting.Dictionary")
    dictUnits.CompareMode = vbTextCompare

    Dim lastRes As Long, i As Long, arr As Variant
    lastRes = wsRes2.Cells(wsRes2.Rows.count, "L").End(xlUp).Row
    If lastRes >= 3 Then
        arr = wsRes2.Range("L3:L" & lastRes).Value2
        For i = 1 To UBound(arr, 1)
            u = BLS_Clean(arr(i, 1))
            If Len(u) > 0 And Not BLS_IsSklad(u) And Not BLS_IsWriteOff(u) Then dictUnits(u) = True
        Next i
    End If

    On Error Resume Next
    Dim lo6 As ListObject, colU As Long
    Set lo6 = wsDict.ListObjects("Таблиця6")
    If Not lo6 Is Nothing Then
        If Not lo6.DataBodyRange Is Nothing Then
            colU = lo6.ListColumns("Підрозділ").Index
            arr = lo6.DataBodyRange.Columns(colU).Value2
            For i = 1 To UBound(arr, 1)
                u = BLS_Clean(arr(i, 1))
                If Len(u) > 0 And Not BLS_IsSklad(u) And Not BLS_IsWriteOff(u) Then dictUnits(u) = True
            Next i
        End If
    End If
    On Error GoTo 0

    If dictUnits.count = 1 Then
        Dim k As Variant
        For Each k In dictUnits.Keys
            BLS_ResolveDefaultUnit = CStr(k)
            Exit Function
        Next k
    ElseIf dictUnits.count > 1 Then
        Dim unitArr() As Variant, idx As Long
        ReDim unitArr(1 To dictUnits.count, 1 To 1)
        idx = 0
        For Each k In dictUnits.Keys
            idx = idx + 1
            unitArr(idx, 1) = CStr(k)
        Next k
        Dim frm As UserForm1
        Set frm = New UserForm1
        frm.Caption = "Виберіть ваш підрозділ"
        frm.ListData = unitArr
        frm.show
        If frm.ListBox1.ListIndex <> -1 Then
            BLS_ResolveDefaultUnit = BLS_Clean(frm.ListBox1.value)
        End If
        Unload frm
        If Len(BLS_ResolveDefaultUnit) > 0 Then Exit Function
    End If

    BLS_ResolveDefaultUnit = BLS_Clean(InputBox("Вкажіть назву вашого підрозділу (для колонки «Звідки»):", "Підрозділ", ""))
End Function

Private Function BLS_ResolveDefaultMvo(ByVal wsDict As Worksheet, ByVal unitName As String) As String
    On Error Resume Next
    Dim lo6 As ListObject, colU As Long, colF As Long, i As Long
    Dim arrU As Variant, arrF As Variant
    Dim dictMvo As Object
    Set dictMvo = CreateObject("Scripting.Dictionary")
    dictMvo.CompareMode = vbTextCompare

    Set lo6 = wsDict.ListObjects("Таблиця6")
    If Not lo6 Is Nothing Then
        If Not lo6.DataBodyRange Is Nothing Then
            colU = lo6.ListColumns("Підрозділ").Index
            colF = lo6.ListColumns("Для пошуку").Index
            arrU = lo6.DataBodyRange.Columns(colU).Value2
            arrF = lo6.DataBodyRange.Columns(colF).Value2
            For i = 1 To UBound(arrU, 1)
                If StrComp(BLS_Clean(arrU(i, 1)), unitName, vbTextCompare) = 0 Then
                    If Len(BLS_Clean(arrF(i, 1))) > 0 Then dictMvo(BLS_Clean(arrF(i, 1))) = True
                End If
            Next i
        End If
    End If
    On Error GoTo 0

    If dictMvo.count = 1 Then
        Dim k As Variant
        For Each k In dictMvo.Keys
            BLS_ResolveDefaultMvo = CStr(k)
            Exit Function
        Next k
    End If
End Function

Private Sub BLS_BuildLookups(ByVal wsRes2 As Worksheet, ByVal tbAll As ListObject, _
                             ByRef dictExact As Object, ByRef dictName As Object, ByRef dictDup As Object)
    Dim lastRes As Long, i As Long, arr As Variant
    Dim nm As String, pr As Double, uom As String, code As String, subAcc As String, keyEx As String

    lastRes = wsRes2.Cells(wsRes2.Rows.count, "B").End(xlUp).Row
    If lastRes >= 3 Then
        arr = wsRes2.Range("B3:K" & lastRes).Value2
        For i = 1 To UBound(arr, 1)
            nm = BLS_Clean(arr(i, 1))
            If Len(nm) > 0 Then
                pr = BLS_SafeNum(arr(i, 2))
                uom = BLS_Clean(arr(i, 6))
                code = BLS_Clean(arr(i, 7))
                subAcc = BLS_Clean(arr(i, 10))
                keyEx = nm & "||" & CStr(pr)
                If Not dictExact.exists(keyEx) Then dictExact.Add keyEx, Array(uom, code, subAcc)
                If Not dictName.exists(nm) Then dictName.Add nm, Array(uom, code, subAcc)
            End If
        Next i
    End If

    If Not tbAll.DataBodyRange Is Nothing Then
        arr = tbAll.DataBodyRange.Value2
        Dim cName As Long, cUom As Long, cCode As Long, cSub As Long, cPrice As Long
        Dim cOut As Long, cFrom As Long, cTo As Long, cDocNum As Long, cSerial As Long
        cName = tbAll.ListColumns("Найменування").Index
        cUom = tbAll.ListColumns("Одиниця виміру").Index
        cCode = tbAll.ListColumns("Код номенклатури").Index
        cSub = tbAll.ListColumns("Поле 12").Index
        cPrice = tbAll.ListColumns("Ціна").Index
        cOut = tbAll.ListColumns("Вибуло").Index
        cFrom = tbAll.ListColumns("Звідки").Index
        cTo = tbAll.ListColumns("Куди").Index
        cDocNum = tbAll.ListColumns("№ документа").Index
        cSerial = tbAll.ListColumns("Примітка").Index

        Dim dKey As String, qVal As Double, uTo As String
        For i = 1 To UBound(arr, 1)
            nm = BLS_Clean(arr(i, cName))
            If Len(nm) > 0 Then
                pr = BLS_SafeNum(arr(i, cPrice))
                uom = BLS_Clean(arr(i, cUom))
                code = BLS_Clean(arr(i, cCode))
                subAcc = BLS_Clean(arr(i, cSub))
                keyEx = nm & "||" & CStr(pr)
                If Not dictExact.exists(keyEx) Then dictExact.Add keyEx, Array(uom, code, subAcc)
                If Not dictName.exists(nm) Then dictName.Add nm, Array(uom, code, subAcc)

                uTo = BLS_Clean(arr(i, cTo))
                If BLS_IsWriteOff(uTo) Then
                    qVal = BLS_SafeNum(arr(i, cOut))
                    dKey = nm & "||" & BLS_Clean(arr(i, cDocNum)) & "||" & CStr(qVal) & "||" & _
                           BLS_Clean(arr(i, cSerial)) & "||" & BLS_Clean(arr(i, cFrom))
                    dictDup(dKey) = True
                End If
            End If
        Next i
    End If
End Sub

Private Function BLS_IsSklad(ByVal u As String) As Boolean
    BLS_IsSklad = (Left$(LCase$(Trim$(u)), 5) = "склад")
End Function

Private Function BLS_IsWriteOff(ByVal u As String) As Boolean
    Dim t As String
    t = LCase$(Trim$(u))
    BLS_IsWriteOff = (Len(t) = 0 Or InStr(1, t, "списан", vbTextCompare) > 0 Or InStr(1, t, "знищен", vbTextCompare) > 0)
End Function

Private Function BLS_Clean(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    s = Trim$(Replace(CStr(v), ChrW(160), " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    BLS_Clean = s
End Function

Private Function BLS_SafeNum(ByVal v As Variant) As Double
    Dim s As String, decSep As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
            BLS_SafeNum = CDbl(v)
            Exit Function
    End Select
    s = Trim$(Replace(Replace(CStr(v), ChrW(160), ""), " ", ""))
    If Len(s) = 0 Then Exit Function
    decSep = Application.DecimalSeparator
    s = Replace(Replace(s, ".", decSep), ",", decSep)
    If IsNumeric(s) Then BLS_SafeNum = CDbl(s)
End Function

Private Function BLS_TryParseDate(ByVal v As Variant, ByRef outDate As Date) As Boolean
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsDate(v) Then
        outDate = CDate(v)
        BLS_TryParseDate = True
        Exit Function
    End If
    Dim s As String, i As Long, token As String
    s = BLS_Clean(v)
    For i = 1 To Len(s) - 9
        token = Mid$(s, i, 10)
        If token Like "##.##.####" Or token Like "####-##-##" Then
            If IsDate(token) Then
                outDate = CDate(token)
                BLS_TryParseDate = True
                Exit Function
            End If
        End If
    Next i
End Function
