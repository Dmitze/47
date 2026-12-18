Attribute VB_Name = "SummaryReport"
Option Explicit

Public Sub UpdateZvedenaVidomist()

    Dim wb As Workbook
    Dim wsBase As Worksheet
    Dim wsOut As Worksheet
    Dim tbAllData As ListObject

    Dim data As Variant
    Dim nRows As Long, i As Long
    Dim colName As Long, colUnit As Long, colPrice As Long
    Dim colFrom As Long, colTo As Long
    Dim colIn As Long, colOut As Long
    Dim colDocDate As Long, colDocType As Long, colOp As Long

    Dim dictUnits As Object, dictInternal As Object
    Dim uFrom As String, uTo As String
    Dim vIn As Double, vOut As Double, qty As Double

    Dim selectedUnit As String, selectedStatus As String
    Dim startDate As Date, endDate As Date
    Dim hasStartDate As Boolean, hasEndDate As Boolean
    Dim rowDate As Date, hasRowDate As Boolean
    Dim isAllItems As Boolean

    Set wb = ThisWorkbook
    Set wsBase = wb.Worksheets("База")
    Set tbAllData = wsBase.ListObjects("AllData")

    If tbAllData.DataBodyRange Is Nothing Then
        MsgBox "У таблиці AllData немає даних.", vbExclamation, "Зведена відомість"
        Exit Sub
    End If

    On Error Resume Next
    Set wsOut = wb.Worksheets("Зведена відомість")
    On Error GoTo 0
    If wsOut Is Nothing Then
        Set wsOut = wb.Worksheets.Add(After:=wsBase)
        wsOut.name = "Зведена відомість"
    End If

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    With tbAllData
        colName = .ListColumns("Найменування").Index
        colUnit = .ListColumns("Одиниця виміру").Index
        colPrice = .ListColumns("Ціна").Index
        colFrom = .ListColumns("Звідки").Index
        colTo = .ListColumns("Куди").Index
        colIn = .ListColumns("Надійшло").Index
        colOut = .ListColumns("Вибуло").Index
        colDocDate = .ListColumns("Дата документа").Index
        colDocType = .ListColumns("Тип документа").Index
        colOp = .ListColumns("Запасне поле2").Index
    End With

    data = tbAllData.DataBodyRange.Value2
    nRows = UBound(data, 1)

    ' Прохід 1: збираємо УСІ підрозділи з колонок H та I аркуша "База" + внутрішні підрозділи
    Set dictUnits = CreateObject("Scripting.Dictionary")
    dictUnits.CompareMode = vbTextCompare
    Set dictInternal = CreateObject("Scripting.Dictionary")
    dictInternal.CompareMode = vbTextCompare

    Dim lastRowHI As Long
    Dim colHVals As Variant, colIVals As Variant
    lastRowHI = Application.WorksheetFunction.Max( _
        wsBase.Cells(wsBase.Rows.count, "H").End(xlUp).Row, _
        wsBase.Cells(wsBase.Rows.count, "I").End(xlUp).Row)

    If lastRowHI >= 3 Then
        colHVals = wsBase.Range("H3:H" & lastRowHI).Value2
        colIVals = wsBase.Range("I3:I" & lastRowHI).Value2

        For i = 1 To UBound(colHVals, 1)
            uFrom = ZvClean(colHVals(i, 1))
            uTo = ZvClean(colIVals(i, 1))

            If ZvIsValidUnitName(uFrom) Then
                If Not dictUnits.exists(uFrom) Then dictUnits.Add uFrom, True
            End If
            If ZvIsValidUnitName(uTo) Then
                If Not dictUnits.exists(uTo) Then dictUnits.Add uTo, True
            End If
        Next i
    End If

    For i = 1 To nRows
        uFrom = ZvClean(data(i, colFrom))
        uTo = ZvClean(data(i, colTo))
        vOut = ZvSafeNum(data(i, colOut))

        If ZvIsValidUnitName(uFrom) Then
            If Not dictUnits.exists(uFrom) Then dictUnits.Add uFrom, True
        End If
        If ZvIsValidUnitName(uTo) Then
            If Not dictUnits.exists(uTo) Then dictUnits.Add uTo, True
        End If

        If ZvIsSklad(uFrom) And vOut > 0 And Len(uTo) > 0 Then
            If Not ZvIsSklad(uTo) And Not ZvIsWriteOff(uTo) Then
                dictInternal(uTo) = True
            End If
        ElseIf ZvIsWriteOff(uTo) And vOut > 0 And Len(uFrom) > 0 Then
            If Not ZvIsSklad(uFrom) Then
                dictInternal(uFrom) = True
            End If
        End If
    Next i

    ' Налаштовуємо A1:B4 (Підрозділ, Статус, Дата з, Дата по)
    SetupZvedenaControls wsOut, dictUnits

    selectedUnit = ZvReadUnitSelection(wsOut.Range("B1"))
    If Len(selectedUnit) = 0 Then
        selectedUnit = "=Все майно"
        wsOut.Range("B1").NumberFormat = "@"
        wsOut.Range("B1").value = selectedUnit
    End If

    selectedStatus = ZvClean(wsOut.Range("B2").value)
    If Len(selectedStatus) = 0 Then
        selectedStatus = "Фактично"
        wsOut.Range("B2").value = selectedStatus
    End If

    hasStartDate = ZvTryDate(wsOut.Range("B3").value, startDate)
    hasEndDate = ZvTryDate(wsOut.Range("B4").value, endDate)

    isAllItems = (StrComp(selectedUnit, "=Все майно", vbTextCompare) = 0 Or _
                  StrComp(selectedUnit, "Все майно", vbTextCompare) = 0 Or _
                  StrComp(selectedUnit, "Всі підрозділи", vbTextCompare) = 0)

    ' Прохід 2: агрегація даних (якщо B3 і B4 порожні — беремо весь період без обмежень)
    ' dictItems(itemKey)           = Array(Найменування, Од, Ціна)
    ' dictGlobalStat(itemKey)      = Array(ОтриманоВсього, ВиданоЗіСкладу, ПоверненоНаСклад, ЗнищеноВсього)
    ' dictUnitStat(unit)(itemKey)  = Array(Отримано/Видано, Повернено, Знищено, ПоверненоНаСклад)
    Dim dictItems As Object, dictGlobalStat As Object, dictUnitStat As Object
    Set dictItems = CreateObject("Scripting.Dictionary")
    dictItems.CompareMode = vbTextCompare
    Set dictGlobalStat = CreateObject("Scripting.Dictionary")
    dictGlobalStat.CompareMode = vbTextCompare
    Set dictUnitStat = CreateObject("Scripting.Dictionary")
    dictUnitStat.CompareMode = vbTextCompare

    Dim itemName As String, itemUnit As String, itemKey As String
    Dim itemPrice As Double, docType As String, opType As String

    For i = 1 To nRows
        hasRowDate = ZvTryDate(data(i, colDocDate), rowDate)
        If hasRowDate Then
            If hasStartDate And rowDate < startDate Then GoTo NextDataRow
            If hasEndDate And rowDate > endDate Then GoTo NextDataRow
        ElseIf hasStartDate Or hasEndDate Then
            GoTo NextDataRow
        End If

        itemName = ZvClean(data(i, colName))
        If Len(itemName) = 0 Then GoTo NextDataRow

        itemUnit = ZvClean(data(i, colUnit))
        itemPrice = ZvSafeNum(data(i, colPrice))
        itemKey = itemName & "||" & itemUnit & "||" & CStr(itemPrice)

        If Not dictItems.exists(itemKey) Then
            dictItems.Add itemKey, Array(itemName, itemUnit, itemPrice)
        End If
        If Not dictGlobalStat.exists(itemKey) Then
            dictGlobalStat.Add itemKey, Array(0#, 0#, 0#, 0#)
        End If

        uFrom = ZvClean(data(i, colFrom))
        uTo = ZvClean(data(i, colTo))
        vIn = ZvSafeNum(data(i, colIn))
        vOut = ZvSafeNum(data(i, colOut))
        docType = LCase$(ZvClean(data(i, colDocType)))
        opType = LCase$(ZvClean(data(i, colOp)))

        If ZvIsWriteOff(uTo) Then
            ' Знищено / списано
            If vOut > 0 Then qty = vOut Else qty = vIn
            If qty > 0 Then
                ZvAddArr dictGlobalStat, itemKey, 3, qty
                If Len(uFrom) > 0 Then
                    ZvAddUnitStat dictUnitStat, uFrom, itemKey, 2, qty
                End If
            End If

        ElseIf ZvIsSklad(uFrom) And Not ZvIsSklad(uTo) Then
            ' Видано зі Складу на підрозділ
            If vOut > 0 Then qty = vOut Else qty = vIn
            If qty > 0 Then
                ZvAddArr dictGlobalStat, itemKey, 1, qty
                ZvAddUnitStat dictUnitStat, "Склад", itemKey, 1, qty
                If Len(uTo) > 0 Then
                    ZvAddUnitStat dictUnitStat, uTo, itemKey, 0, qty
                End If
            End If

        ElseIf ZvIsSklad(uTo) And Not ZvIsSklad(uFrom) Then
            ' Повернено на Склад або Отримано ззовні на Склад
            If vIn > 0 Then qty = vIn Else qty = vOut
            If qty > 0 Then
                If ZvIsReturnToSklad(uFrom, docType, opType, dictInternal) Then
                    ZvAddArr dictGlobalStat, itemKey, 2, qty
                    ZvAddUnitStat dictUnitStat, "Склад", itemKey, 3, qty
                    ZvAddUnitStat dictUnitStat, uFrom, itemKey, 1, qty
                Else
                    ZvAddArr dictGlobalStat, itemKey, 0, qty
                    ZvAddUnitStat dictUnitStat, "Склад", itemKey, 0, qty
                End If
            End If

        ElseIf Len(uFrom) > 0 And Len(uTo) > 0 And StrComp(uFrom, uTo, vbTextCompare) <> 0 Then
            ' Пряме надходження ззовні на підрозділ або передача між двома підрозділами
            If vOut > 0 Then qty = vOut Else qty = vIn
            If qty > 0 Then
                If Not dictInternal.exists(uFrom) And opType = "надходження" Then
                    ZvAddArr dictGlobalStat, itemKey, 0, qty
                Else
                    ZvAddUnitStat dictUnitStat, uFrom, itemKey, 1, qty
                End If
                ZvAddUnitStat dictUnitStat, uTo, itemKey, 0, qty
            End If
        End If

NextDataRow:
    Next i

    ' Очищаємо область звіту починаючи з рядка 5 (приховану колонку Z зі списком не чіпаємо)
    If wsOut.AutoFilterMode Then wsOut.AutoFilterMode = False
    wsOut.Range("A5:Y" & wsOut.Rows.count).Clear

    If isAllItems Then
        BuildAllItemsTable wsOut, dictItems, dictGlobalStat, selectedStatus
    Else
        BuildSingleUnitTable wsOut, dictItems, dictUnitStat, selectedUnit, selectedStatus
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
    MsgBox "Помилка формування звіту (" & Err.Number & "): " & Err.Description, vbCritical, "Зведена відомість"

End Sub

' =============================================================================
' РЕЖИМ 1: "=Все майно"
' A=Найменування, B=Од., C=Ціна, D=Отримано, E=Знищено, F=По факту (Отримано - Знищено),
' G=На складі, H=У підрозділах, I=Сума, грн
' =============================================================================
Private Sub BuildAllItemsTable( _
    ByVal ws As Worksheet, _
    ByVal dictItems As Object, _
    ByVal dictGlobalStat As Object, _
    ByVal selectedStatus As String)

    With ws
        .Cells(5, 1).value = "Найменування"
        .Cells(5, 2).value = "Од."
        .Cells(5, 3).value = "Ціна"
        .Cells(5, 4).value = "Отримано"
        .Cells(5, 5).value = "Знищено"
        .Cells(5, 6).value = "По факту"
        .Cells(5, 7).value = "На складі"
        .Cells(5, 8).value = "У підрозділах"
        .Cells(5, 9).value = "Сума, грн"
    End With

    Dim keys As Variant
    keys = ZvSortItemKeys(dictItems)

    Dim nMax As Long
    nMax = dictItems.count
    If nMax = 0 Then
        FormatZvedenaTable ws, 5, 9, False, 6
        Exit Sub
    End If

    Dim out() As Variant
    ReDim out(1 To nMax, 1 To 9)

    Dim k As Long, n As Long
    Dim meta As Variant, st As Variant
    Dim vOtry As Double, vVyd As Double, vRet As Double, vDes As Double
    Dim vFact As Double, vSklad As Double, vUnits As Double
    Dim price As Double, rowSum As Double
    Dim showRow As Boolean
    Dim totOtry As Double, totDes As Double, totFact As Double
    Dim totSklad As Double, totUnits As Double, totSum As Double

    n = 0
    For k = LBound(keys) To UBound(keys)
        meta = dictItems(keys(k))
        st = dictGlobalStat(keys(k))

        vOtry = Round(CDbl(st(0)), 6)
        vVyd = Round(CDbl(st(1)), 6)
        vRet = Round(CDbl(st(2)), 6)
        vDes = Round(CDbl(st(3)), 6)

        ' По факту = Отримано - Знищено
        vFact = Round(vOtry - vDes, 6)
        If vFact < 0 Then vFact = 0

        ' На складі = Отримано + Повернено - Видано; У підрозділах = Видано - Повернено - Знищено
        vSklad = Round(vOtry + vRet - vVyd, 6)
        If vSklad < 0 Then vSklad = 0
        vUnits = Round(vVyd - vRet - vDes, 6)
        If vUnits < 0 Then vUnits = 0

        price = CDbl(meta(2))

        Select Case LCase$(selectedStatus)
            Case "знищено"
                showRow = (vDes > 0)
                rowSum = Round(vDes * price, 2)
            Case "видано"
                showRow = (vVyd > 0)
                rowSum = Round(vVyd * price, 2)
            Case "залишки"
                showRow = (vFact > 0)
                rowSum = Round(vFact * price, 2)
            Case Else ' "Фактично" -> показуємо ВСЕ майно, навіть якщо все пішло зі складу чи знищено
                showRow = True
                rowSum = Round(vFact * price, 2)
        End Select

        If showRow Then
            n = n + 1
            out(n, 1) = meta(0)
            out(n, 2) = meta(1)
            If price > 0 Then out(n, 3) = price
            out(n, 4) = vOtry
            out(n, 5) = vDes
            out(n, 6) = vFact
            out(n, 7) = vSklad
            out(n, 8) = vUnits
            If price > 0 Then out(n, 9) = rowSum

            totOtry = totOtry + vOtry
            totDes = totDes + vDes
            totFact = totFact + vFact
            totSklad = totSklad + vSklad
            totUnits = totUnits + vUnits
            totSum = totSum + rowSum
        End If
    Next k

    Dim lastRow As Long
    If n > 0 Then
        ws.Range("A6").Resize(n, 9).value = out
        lastRow = 5 + n

        With ws
            .Cells(lastRow + 1, 1).value = "ВСЬОГО:"
            .Cells(lastRow + 1, 4).value = Round(totOtry, 6)
            .Cells(lastRow + 1, 5).value = Round(totDes, 6)
            .Cells(lastRow + 1, 6).value = Round(totFact, 6)
            .Cells(lastRow + 1, 7).value = Round(totSklad, 6)
            .Cells(lastRow + 1, 8).value = Round(totUnits, 6)
            .Cells(lastRow + 1, 9).value = Round(totSum, 2)
        End With
    Else
        lastRow = 5
    End If

    FormatZvedenaTable ws, lastRow, 9, (n > 0), 6
    ws.Range("A5:I" & lastRow).AutoFilter

End Sub

' =============================================================================
' РЕЖИМ 2: Окремий вибраний підрозділ (або Склад)
' A=Найменування, B=Од., C=Ціна, D=Отримано, E=Знищено, F=По факту, G=Повернено/Видано, H=Сума, грн
' =============================================================================
Private Sub BuildSingleUnitTable( _
    ByVal ws As Worksheet, _
    ByVal dictItems As Object, _
    ByVal dictUnitStat As Object, _
    ByVal selectedUnit As String, _
    ByVal selectedStatus As String)

    Dim isSklad As Boolean
    isSklad = ZvIsSklad(selectedUnit)

    With ws
        .Cells(5, 1).value = "Найменування"
        .Cells(5, 2).value = "Од."
        .Cells(5, 3).value = "Ціна"
        .Cells(5, 4).value = "Отримано"
        .Cells(5, 5).value = "Знищено"
        .Cells(5, 6).value = "По факту"
        .Cells(5, 7).value = IIf(isSklad, "Видано", "Повернено")
        .Cells(5, 8).value = "Сума, грн"
    End With

    Dim dictU As Object
    If dictUnitStat.exists(selectedUnit) Then
        Set dictU = dictUnitStat(selectedUnit)
    Else
        Set dictU = CreateObject("Scripting.Dictionary")
    End If

    Dim keys As Variant
    keys = ZvSortItemKeys(dictItems)

    Dim nMax As Long
    nMax = dictItems.count
    If nMax = 0 Then
        FormatZvedenaTable ws, 5, 8, False, 6
        Exit Sub
    End If

    Dim out() As Variant
    ReDim out(1 To nMax, 1 To 8)

    Dim k As Long, n As Long
    Dim meta As Variant, st As Variant
    Dim vOtry As Double, vDes As Double, vFact As Double, vExtra As Double
    Dim price As Double, rowSum As Double
    Dim showRow As Boolean
    Dim totOtry As Double, totDes As Double, totFact As Double, totExtra As Double, totSum As Double

    n = 0
    For k = LBound(keys) To UBound(keys)
        If dictU.exists(keys(k)) Then
            meta = dictItems(keys(k))
            st = dictU(keys(k))

            If isSklad Then
                vOtry = Round(CDbl(st(0)), 6)
                vDes = Round(CDbl(st(2)), 6)
                vExtra = Round(CDbl(st(1)), 6) ' Видано зі складу
                vFact = Round(CDbl(st(0)) + CDbl(st(3)) - CDbl(st(1)) - CDbl(st(2)), 6)
                If vFact < 0 Then vFact = 0
            Else
                vOtry = Round(CDbl(st(0)), 6)
                vExtra = Round(CDbl(st(1)), 6) ' Повернено
                vDes = Round(CDbl(st(2)), 6)
                vFact = Round(vOtry - vExtra - vDes, 6)
                If vFact < 0 Then vFact = 0
            End If

            price = CDbl(meta(2))

            Select Case LCase$(selectedStatus)
                Case "знищено"
                    showRow = (vDes > 0)
                    rowSum = Round(vDes * price, 2)
                Case "видано"
                    showRow = IIf(isSklad, (vExtra > 0), (vOtry > 0))
                    rowSum = Round(IIf(isSklad, vExtra, vOtry) * price, 2)
                Case "залишки"
                    showRow = (vFact > 0)
                    rowSum = Round(vFact * price, 2)
                Case Else ' "Фактично" -> показуємо ВСЕ майно цього підрозділу/складу, навіть якщо залишок 0
                    showRow = (vOtry > 0 Or vFact > 0 Or vDes > 0 Or vExtra > 0)
                    rowSum = Round(vFact * price, 2)
            End Select

            If showRow Then
                n = n + 1
                out(n, 1) = meta(0)
                out(n, 2) = meta(1)
                If price > 0 Then out(n, 3) = price
                out(n, 4) = vOtry
                out(n, 5) = vDes
                out(n, 6) = vFact
                out(n, 7) = vExtra
                If price > 0 Then out(n, 8) = rowSum

                totOtry = totOtry + vOtry
                totDes = totDes + vDes
                totFact = totFact + vFact
                totExtra = totExtra + vExtra
                totSum = totSum + rowSum
            End If
        End If
    Next k

    Dim lastRow As Long
    If n > 0 Then
        ws.Range("A6").Resize(n, 8).value = out
        lastRow = 5 + n

        With ws
            .Cells(lastRow + 1, 1).value = "ВСЬОГО:"
            .Cells(lastRow + 1, 4).value = Round(totOtry, 6)
            .Cells(lastRow + 1, 5).value = Round(totDes, 6)
            .Cells(lastRow + 1, 6).value = Round(totFact, 6)
            .Cells(lastRow + 1, 7).value = Round(totExtra, 6)
            .Cells(lastRow + 1, 8).value = Round(totSum, 2)
        End With
    Else
        lastRow = 5
    End If

    FormatZvedenaTable ws, lastRow, 8, (n > 0), 6
    ws.Range("A5:H" & lastRow).AutoFilter

End Sub

' =============================================================================
' Налаштування параметрів A1:B4 з випадаючими списками
' =============================================================================
Private Sub SetupZvedenaControls(ByVal ws As Worksheet, ByVal dictUnits As Object)
    Dim arr() As Variant
    Dim uKey As Variant
    Dim idx As Long, i As Long, j As Long, tmp As Variant

    ws.Range("A1").value = "Підрозділ:"
    ws.Range("A2").value = "Статус:"
    ws.Range("A3").value = "Дата з:"
    ws.Range("A4").value = "Дата по:"

    With ws.Range("A1:A4")
        .Font.name = "Calibri"
        .Font.Size = 11
        .Font.Bold = True
        .Interior.Color = RGB(217, 225, 242)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With

    With ws.Range("B1:B4")
        .Font.name = "Calibri"
        .Font.Size = 11
        .Font.Bold = True
        .Interior.Color = RGB(255, 251, 230)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With

    With ws.Range("A1:B4").Borders
        .LineStyle = xlContinuous
        .Color = RGB(142, 169, 219)
        .Weight = xlThin
    End With

    ' Формуємо повний список підрозділів із колонок H та I в прихованій колонці Z
    ReDim arr(1 To dictUnits.count + 1, 1 To 1)
    arr(1, 1) = "'=Все майно"
    idx = 2
    For Each uKey In dictUnits.keys
        arr(idx, 1) = CStr(uKey)
        idx = idx + 1
    Next uKey

    For i = 2 To UBound(arr, 1) - 1
        For j = i + 1 To UBound(arr, 1)
            If ZvUnitSortKey(CStr(arr(i, 1))) > ZvUnitSortKey(CStr(arr(j, 1))) Then
                tmp = arr(i, 1)
                arr(i, 1) = arr(j, 1)
                arr(j, 1) = tmp
            End If
        Next j
    Next i

    ws.Columns("Z").ClearContents
    ws.Columns("Z").NumberFormat = "@"
    ws.Range("Z1").Resize(UBound(arr, 1), 1).value = arr
    ws.Columns("Z").Hidden = True

    ws.Range("B1").NumberFormat = "@"
    With ws.Range("B1").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Formula1:="=$Z$1:$Z$" & UBound(arr, 1)
        .IgnoreBlank = True
        .InCellDropdown = True
    End With

    With ws.Range("B2").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Formula1:="Фактично,Залишки,Видано,Знищено"
        .IgnoreBlank = True
        .InCellDropdown = True
    End With

    ' B3 і B4 залишаємо порожніми за замовчуванням, щоб бачити весь період (включно з 2022–2023 рр.)
    ws.Range("B3:B4").NumberFormat = "dd.mm.yyyy"
    ws.Rows("1:4").RowHeight = 22
End Sub

' =============================================================================
' Оформлення таблиці з рядка 5
' =============================================================================
Private Sub FormatZvedenaTable( _
    ByVal ws As Worksheet, _
    ByVal lastDataRow As Long, _
    ByVal lastCol As Long, _
    ByVal hasTotal As Boolean, _
    ByVal factCol As Long)

    Dim totalRow As Long, r As Long, c As Long
    Dim rngHeader As Range, rngAll As Range

    totalRow = IIf(hasTotal, lastDataRow + 1, lastDataRow)
    Set rngHeader = ws.Range(ws.Cells(5, 1), ws.Cells(5, lastCol))
    Set rngAll = ws.Range(ws.Cells(5, 1), ws.Cells(totalRow, lastCol))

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

    If lastDataRow >= 6 Then
        With ws.Range(ws.Cells(6, 1), ws.Cells(lastDataRow, lastCol))
            .Font.name = "Calibri"
            .Font.Size = 10
            .VerticalAlignment = xlCenter
        End With

        For r = 6 To lastDataRow
            If r Mod 2 = 1 Then
                ws.Range(ws.Cells(r, 1), ws.Cells(r, lastCol)).Interior.Color = RGB(242, 246, 250)
            End If
        Next r

        ws.Range(ws.Cells(6, 1), ws.Cells(lastDataRow, 1)).HorizontalAlignment = xlLeft
        ws.Range(ws.Cells(6, 2), ws.Cells(lastDataRow, 2)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(6, 3), ws.Cells(totalRow, 3)).NumberFormat = "#,##0.00"
        ws.Range(ws.Cells(6, 3), ws.Cells(totalRow, 3)).HorizontalAlignment = xlCenter

        With ws.Range(ws.Cells(6, 4), ws.Cells(totalRow, lastCol - 1))
            .HorizontalAlignment = xlCenter
            .NumberFormat = "#,##0.###"
        End With

        ws.Range(ws.Cells(6, lastCol), ws.Cells(totalRow, lastCol)).NumberFormat = "#,##0.00"
        ws.Range(ws.Cells(6, lastCol), ws.Cells(totalRow, lastCol)).HorizontalAlignment = xlRight

        With ws.Range(ws.Cells(6, 5), ws.Cells(lastDataRow, 5))
            .Font.Color = RGB(192, 0, 0)
        End With

        If factCol >= 4 And factCol <= lastCol Then
            With ws.Range(ws.Cells(6, factCol), ws.Cells(lastDataRow, factCol))
                .Font.Bold = True
                .Interior.Color = RGB(226, 239, 218)
            End With
        End If
    End If

    If hasTotal Then
        With ws.Range(ws.Cells(totalRow, 1), ws.Cells(totalRow, lastCol))
            .Interior.Color = RGB(217, 225, 242)
            .Font.name = "Calibri"
            .Font.Size = 11
            .Font.Bold = True
            .RowHeight = 24
            .VerticalAlignment = xlCenter
        End With
        ws.Cells(totalRow, 1).HorizontalAlignment = xlLeft
    End If

    With rngAll.Borders
        .LineStyle = xlContinuous
        .Color = RGB(191, 191, 191)
        .Weight = xlThin
    End With
    rngHeader.Borders(xlEdgeBottom).Weight = xlMedium
    rngHeader.Borders(xlEdgeBottom).Color = RGB(31, 78, 120)

    ws.Columns(1).ColumnWidth = 46
    ws.Columns(2).ColumnWidth = 10
    ws.Columns(3).ColumnWidth = 14
    For c = 4 To lastCol
        ws.Columns(c).AutoFit
        If ws.Columns(c).ColumnWidth < 13 Then ws.Columns(c).ColumnWidth = 13
        If ws.Columns(c).ColumnWidth > 22 Then ws.Columns(c).ColumnWidth = 22
    Next c
End Sub

' =============================================================================
' Допоміжні функції
' =============================================================================
Private Function ZvReadUnitSelection(ByVal rng As Range) As String
    Dim f As String
    If IsError(rng.value) Then
        f = CStr(rng.Formula)
        If InStr(1, f, "Все майно", vbTextCompare) > 0 Then
            rng.NumberFormat = "@"
            rng.value = "=Все майно"
            ZvReadUnitSelection = "=Все майно"
        End If
        Exit Function
    End If
    f = CStr(rng.Formula)
    If Left$(f, 1) = "=" And InStr(1, f, "Все майно", vbTextCompare) > 0 Then
        rng.NumberFormat = "@"
        rng.value = "=Все майно"
        ZvReadUnitSelection = "=Все майно"
        Exit Function
    End If
    ZvReadUnitSelection = ZvClean(rng.value)
End Function

Private Function ZvIsValidUnitName(ByVal u As String) As Boolean
    Dim t As String
    t = LCase$(Trim$(u))
    If Len(t) = 0 Then Exit Function
    If t = "звідки" Or t = "куди" Then Exit Function
    If ZvIsWriteOff(t) Then Exit Function
    ZvIsValidUnitName = True
End Function

Private Sub ZvAddArr(ByRef dict As Object, ByVal key As String, ByVal idx As Long, ByVal qty As Double)
    Dim a As Variant
    a = dict(key)
    a(idx) = CDbl(a(idx)) + qty
    dict(key) = a
End Sub

Private Sub ZvAddUnitStat(ByRef dictUnits As Object, ByVal unitName As String, ByVal itemKey As String, ByVal idx As Long, ByVal qty As Double)
    Dim d As Object
    Dim a As Variant
    If Not dictUnits.exists(unitName) Then
        Set d = CreateObject("Scripting.Dictionary")
        d.CompareMode = vbTextCompare
        dictUnits.Add unitName, d
    Else
        Set d = dictUnits(unitName)
    End If
    If Not d.exists(itemKey) Then
        d.Add itemKey, Array(0#, 0#, 0#, 0#)
    End If
    a = d(itemKey)
    a(idx) = CDbl(a(idx)) + qty
    d(itemKey) = a
End Sub

Private Function ZvSortItemKeys(ByVal dictItems As Object) As Variant
    Dim arr As Variant
    Dim i As Long, j As Long, tmp As Variant
    If dictItems.count = 0 Then
        ZvSortItemKeys = Array()
        Exit Function
    End If
    arr = dictItems.keys
    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If LCase$(CStr(arr(i))) > LCase$(CStr(arr(j))) Then
                tmp = arr(i)
                arr(i) = arr(j)
                arr(j) = tmp
            End If
        Next j
    Next i
    ZvSortItemKeys = arr
End Function

Private Function ZvIsSklad(ByVal u As String) As Boolean
    ZvIsSklad = (Left$(LCase$(Trim$(u)), 5) = "склад")
End Function

Private Function ZvIsWriteOff(ByVal u As String) As Boolean
    Dim t As String
    t = LCase$(Trim$(u))
    ZvIsWriteOff = (InStr(1, t, "списан", vbTextCompare) > 0 Or InStr(1, t, "знищен", vbTextCompare) > 0)
End Function

Private Function ZvIsReturnToSklad(ByVal uFrom As String, ByVal docType As String, ByVal opType As String, ByVal dictInternal As Object) As Boolean
    If Len(uFrom) = 0 Then Exit Function
    If ZvIsSklad(uFrom) Then Exit Function
    If StrComp(uFrom, "А4219", vbTextCompare) = 0 Then Exit Function
    If InStr(1, docType, "акт приймання-передач", vbTextCompare) > 0 Then Exit Function
    If dictInternal.exists(uFrom) Or opType = "внутрішнє переміщення" Then
        ZvIsReturnToSklad = True
    End If
End Function

Private Function ZvClean(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    s = Trim$(Replace(CStr(v), ChrW(160), " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    ZvClean = s
End Function

Private Function ZvSafeNum(ByVal v As Variant) As Double
    Dim s As String, decSep As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
            ZvSafeNum = CDbl(v)
            Exit Function
    End Select
    s = Trim$(Replace(Replace(CStr(v), ChrW(160), ""), " ", ""))
    If Len(s) = 0 Then Exit Function
    decSep = Application.DecimalSeparator
    s = Replace(Replace(s, ".", decSep), ",", decSep)
    If IsNumeric(s) Then ZvSafeNum = CDbl(s)
End Function

Private Function ZvTryDate(ByVal v As Variant, ByRef d As Date) As Boolean
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        d = CDate(v)
        ZvTryDate = True
    ElseIf IsNumeric(v) Then
        If CDbl(v) > 0 And CDbl(v) < 2958466 Then
            d = CDate(CDbl(v))
            ZvTryDate = True
        End If
    ElseIf IsDate(v) Then
        d = CDate(v)
        ZvTryDate = True
    End If
End Function

Private Function ZvUnitSortKey(ByVal u As String) As String
    If ZvIsSklad(u) Then
        ZvUnitSortKey = "0_" & LCase$(u)
    Else
        ZvUnitSortKey = "1_" & LCase$(u)
    End If
End Function

