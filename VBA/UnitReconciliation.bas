Attribute VB_Name = "UnitReconciliation"
Option Explicit

'===============================================================================
' МОДУЛЬ: UnitReconciliation
' Призначення: Звірка даних обліку Служби (книга v4.9 LTS) із ротною книгою
'              підрозділу (База / AllData + 2_Бойові_втрати_та_знищено)
'              на аркуші "Звірка".
' Кодування: Windows-1251 (CP1251)
'===============================================================================

Private Const RECON_SHEET As String = "Звірка"
Private Const BASE_SHEET As String = "База"
Private Const LOSS_SHEET As String = "2_Бойові_втрати_та_знищено"
Private Const DICT_SHEET As String = "Довідники"
Private Const KEY_SEP As String = "||"

Public Sub RunUnitReconciliation()
    Dim fd As FileDialog
    Dim filePath As String

    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Оберіть файл ротного обліку підрозділу (.xlsm / .xlsx)"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Книги Excel", "*.xlsm;*.xlsx;*.xlsb"
        If .show = False Then Exit Sub
        filePath = .SelectedItems(1)
    End With

    Call RunUnitReconciliationForFile(filePath, False)
End Sub

Public Function RunUnitReconciliationForFile( _
    ByVal unitFilePath As String, _
    Optional ByVal silent As Boolean = False) As Boolean

    Dim wbSvc As Workbook
    Dim wbUnit As Workbook
    Dim wsZvirka As Worksheet
    Dim wsSvcBase As Worksheet
    Dim wsUnitBase As Worksheet
    Dim wsUnitLoss As Worksheet
    Dim wsUnitDict As Worksheet
    Dim tbSvc As ListObject
    Dim tbUnit As ListObject

    Dim prevScreen As Boolean, prevEvents As Boolean
    Dim prevCalc As XlCalculation, prevAskLinks As Boolean

    Dim startDate As Date, endDate As Date
    Dim hasStartDate As Boolean, hasEndDate As Boolean

    Dim targetUnit As String
    Dim svcData As Variant, unitData As Variant
    Dim dictSvcInternal As Object, dictUnitInternal As Object
    Dim dictSvcStat As Object, dictUnitStat As Object
    Dim dictItemMeta As Object
    Dim dictLossJournal As Object
    Dim dictDocsSvc As Object, dictDocsUnit As Object, dictDocsMeta As Object
    Dim dictUnitCands As Object

    Dim cntTotal As Long, cntMatch As Long, cntLossOnly As Long
    Dim cntDiff As Long, cntSvcOnly As Long, cntUnitOnly As Long
    Dim cntDocIssues As Long

    Set wbSvc = ThisWorkbook
    Set wsZvirka = RecEnsureSheet(wbSvc, RECON_SHEET)
    Set wsSvcBase = wbSvc.Worksheets(BASE_SHEET)
    Set tbSvc = wsSvcBase.ListObjects("AllData")

    If Len(Trim$(unitFilePath)) = 0 Or Dir(unitFilePath) = vbNullString Then
        If Not silent Then MsgBox "Файл підрозділу не знайдено: " & unitFilePath, vbCritical, "Звірка"
        Exit Function
    End If

    If tbSvc.DataBodyRange Is Nothing Then
        If Not silent Then MsgBox "У книзі Служби таблиця AllData порожня.", vbExclamation, "Звірка"
        Exit Function
    End If

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    prevAskLinks = Application.AskToUpdateLinks

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.AskToUpdateLinks = False

    hasStartDate = RecTryParseDate(wsZvirka.Range("D2").Value2, startDate)
    hasEndDate = RecTryParseDate(wsZvirka.Range("D3").Value2, endDate)

    Set wbUnit = Workbooks.Open(fileName:=unitFilePath, UpdateLinks:=0, ReadOnly:=True)

    Set wsUnitBase = Nothing
    On Error Resume Next
    Set wsUnitBase = wbUnit.Worksheets(BASE_SHEET)
    Set wsUnitLoss = wbUnit.Worksheets(LOSS_SHEET)
    Set wsUnitDict = wbUnit.Worksheets(DICT_SHEET)
    On Error GoTo ErrHandler

    If wsUnitBase Is Nothing Then
        Err.Raise vbObjectError + 513, "UnitReconciliation", "У файлі підрозділу відсутній аркуш «" & BASE_SHEET & "»."
    End If

    Set tbUnit = wsUnitBase.ListObjects("AllData")

    svcData = RecReadTableArray(tbSvc)
    unitData = RecReadTableArray(tbUnit)

    Set dictSvcInternal = RecBuildInternalUnits(svcData)
    Set dictUnitInternal = RecBuildInternalUnits(unitData)

    ' Визначаємо підрозділ з ротної книги
    targetUnit = RecDetectUnitName(unitData, wsUnitLoss, wsUnitDict, wsZvirka.Range("B2").Value2, dictUnitCands)
    If Len(targetUnit) = 0 And Not silent Then
        If Not dictUnitCands Is Nothing Then
            If dictUnitCands.count > 0 Then
                targetUnit = RecPickUnitWithForm(dictUnitCands)
            End If
        End If
    End If
    If Len(targetUnit) = 0 Then
        If Not silent Then
            targetUnit = Trim$(InputBox("Не вдалося автоматично визначити назву підрозділу. Введіть назву точно як у «База»:", "Звірка"))
        End If
    End If
    If Len(targetUnit) = 0 Then
        GoTo CleanExit
    End If

    ' Журнал бойових втрат підрозділу
    Set dictLossJournal = CreateObject("Scripting.Dictionary")
    dictLossJournal.CompareMode = vbTextCompare
    If Not wsUnitLoss Is Nothing Then
        RecReadLossJournal wsUnitLoss, targetUnit, hasStartDate, startDate, hasEndDate, endDate, dictLossJournal
    End If

    ' Закриваємо файл підрозділу до формування звіту
    wbUnit.Close SaveChanges:=False
    Set wbUnit = Nothing

    ' Агрегація балансу Служби та Підрозділу за обраним підрозділом
    Set dictSvcStat = CreateObject("Scripting.Dictionary")
    dictSvcStat.CompareMode = vbTextCompare
    Set dictUnitStat = CreateObject("Scripting.Dictionary")
    dictUnitStat.CompareMode = vbTextCompare
    Set dictItemMeta = CreateObject("Scripting.Dictionary")
    dictItemMeta.CompareMode = vbTextCompare
    Set dictDocsSvc = CreateObject("Scripting.Dictionary")
    dictDocsSvc.CompareMode = vbTextCompare
    Set dictDocsUnit = CreateObject("Scripting.Dictionary")
    dictDocsUnit.CompareMode = vbTextCompare
    Set dictDocsMeta = CreateObject("Scripting.Dictionary")
    dictDocsMeta.CompareMode = vbTextCompare

    RecAggregateForUnit svcData, targetUnit, dictSvcInternal, _
                        hasStartDate, startDate, hasEndDate, endDate, _
                        dictSvcStat, dictItemMeta, dictDocsSvc, dictDocsMeta, True

    RecAggregateForUnit unitData, targetUnit, dictUnitInternal, _
                        hasStartDate, startDate, hasEndDate, endDate, _
                        dictUnitStat, dictItemMeta, dictDocsUnit, dictDocsMeta, False

    ' Вивід на аркуш "Звірка"
    RecRenderReport wsZvirka, targetUnit, unitFilePath, _
                    dictItemMeta, dictSvcStat, dictUnitStat, dictLossJournal, _
                    dictDocsSvc, dictDocsUnit, dictDocsMeta, _
                    cntTotal, cntMatch, cntLossOnly, cntDiff, cntSvcOnly, cntUnitOnly, cntDocIssues

    RunUnitReconciliationForFile = True

CleanExit:
    On Error Resume Next
    If Not wbUnit Is Nothing Then
        wbUnit.Close SaveChanges:=False
        Set wbUnit = Nothing
    End If
    Application.AskToUpdateLinks = prevAskLinks
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen

    If RunUnitReconciliationForFile And Not silent Then
        MsgBox "Звірку завершено для підрозділу: " & targetUnit & vbCrLf & _
               "Позицій всього: " & cntTotal & vbCrLf & _
               "Збігається: " & cntMatch & vbCrLf & _
               "Списання роти (очікує проведення в Службі): " & cntLossOnly & vbCrLf & _
               "Розбіжностей (табл. 1): " & (cntDiff + cntSvcOnly + cntUnitOnly) & vbCrLf & _
               "Проблемних документів (табл. 2): " & cntDocIssues, _
               vbInformation, "Звірка даних"
    End If
    Exit Function

ErrHandler:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    If Not wbUnit Is Nothing Then
        wbUnit.Close SaveChanges:=False
        Set wbUnit = Nothing
    End If
    Application.AskToUpdateLinks = prevAskLinks
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    If Not silent Then
        MsgBox "Помилка під час звірки (" & errNum & "): " & errDesc, vbCritical, "Звірка"
    Else
        Err.Raise errNum, "UnitReconciliation", errDesc
    End If
End Function

Public Sub SaveReconciliationReport(Optional ByVal saveAsPath As String = vbNullString)
    Dim wsSrc As Worksheet
    Dim wbNew As Workbook
    Dim wsNew As Worksheet
    Dim shp As Shape
    Dim cell As Range
    Dim unitName As String, outPath As String, cleanUnit As String
    Dim prevAlerts As Boolean, prevScreen As Boolean

    Set wsSrc = RecEnsureSheet(ThisWorkbook, RECON_SHEET)
    unitName = RecClean(wsSrc.Range("B2").Value2)
    If Len(unitName) = 0 Then unitName = "Підрозділ"
    cleanUnit = CleanFileName(unitName)

    If Len(Trim$(saveAsPath)) > 0 Then
        outPath = Trim$(saveAsPath)
    Else
        outPath = ThisWorkbook.Path & Application.PathSeparator & _
                  "Звірка_" & cleanUnit & "_" & Format$(Date, "dd.mm.yyyy") & ".xlsx"
    End If

    prevAlerts = Application.DisplayAlerts
    prevScreen = Application.ScreenUpdating

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    wsSrc.Copy
    Set wbNew = ActiveWorkbook
    Set wsNew = wbNew.Worksheets(1)

    For Each shp In wsNew.Shapes
        shp.Delete
    Next shp

    For Each cell In wsNew.UsedRange
        If cell.HasFormula Then
            cell.value = cell.value
        End If
    Next cell

    ' Видаляємо гіперпосилання повернення в меню
    On Error Resume Next
    wsNew.Range("A1").Hyperlinks.Delete
    wsNew.Range("A1").ClearContents
    On Error GoTo ErrHandler

    wbNew.SaveAs fileName:=outPath, FileFormat:=xlOpenXMLWorkbook
    wbNew.Close SaveChanges:=False
    Set wbNew = Nothing

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    If Len(Trim$(saveAsPath)) = 0 Then
        MsgBox "Звіт звірки збережено у файл:" & vbCrLf & outPath, vbInformation, "Збережено"
    End If
    Exit Sub

ErrHandler:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    If Not wbNew Is Nothing Then
        wbNew.Close SaveChanges:=False
        Set wbNew = Nothing
    End If
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    If Len(Trim$(saveAsPath)) = 0 Then
        MsgBox "Помилка збереження звіту звірки (" & errNum & "): " & errDesc, vbCritical, "Звірка"
    Else
        Err.Raise errNum, "SaveReconciliationReport", errDesc
    End If
End Sub

'===============================================================================
' ВНУТРІШНІ ПРОЦЕДУРИ АГРЕГАЦІЇ ТА ФОРМУВАННЯ ЗВІТУ
'===============================================================================

Private Function RecReadTableArray(ByVal tb As ListObject) As Variant
    If tb Is Nothing Then Exit Function
    If tb.DataBodyRange Is Nothing Then Exit Function
    If tb.DataBodyRange.Rows.count = 1 And tb.DataBodyRange.Columns.count = 1 Then
        Dim tmp(1 To 1, 1 To 1) As Variant
        tmp(1, 1) = tb.DataBodyRange.Value2
        RecReadTableArray = tmp
    Else
        RecReadTableArray = tb.DataBodyRange.Value2
    End If
End Function

Private Function RecBuildInternalUnits(ByVal data As Variant) As Object
    Dim dict As Object
    Dim i As Long, nRows As Long
    Dim uFrom As String, uTo As String
    Dim vOut As Double

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    If Not IsArray(data) Then
        Set RecBuildInternalUnits = dict
        Exit Function
    End If

    nRows = UBound(data, 1)
    For i = 1 To nRows
        uFrom = RecClean(data(i, 8))
        uTo = RecClean(data(i, 9))
        vOut = RecSafeNum(data(i, 7))

        If RecIsSklad(uFrom) And vOut > 0 And Len(uTo) > 0 Then
            If Not RecIsSklad(uTo) And Not RecIsWriteOff(uTo) Then
                dict(uTo) = True
            End If
        ElseIf RecIsWriteOff(uTo) And vOut > 0 And Len(uFrom) > 0 Then
            If Not RecIsSklad(uFrom) Then
                dict(uFrom) = True
            End If
        End If
    Next i

    Set RecBuildInternalUnits = dict
End Function

Private Function RecDetectUnitName( _
    ByVal unitData As Variant, _
    ByVal wsLoss As Worksheet, _
    ByVal wsDict As Worksheet, _
    ByVal existingB2 As Variant, _
    ByRef dictCands As Object) As String

    Dim i As Long, nRows As Long
    Dim uFrom As String, uTo As String
    Dim bestUnit As String, bestCnt As Long
    Dim k As Variant

    Set dictCands = CreateObject("Scripting.Dictionary")
    dictCands.CompareMode = vbTextCompare

    ' 1. Зчитуємо підрозділи з таблиці втрат (колонка O)
    If Not wsLoss Is Nothing Then
        Dim lastLossR As Long
        lastLossR = wsLoss.Cells(wsLoss.Rows.count, 3).End(xlUp).Row
        For i = 5 To lastLossR
            uFrom = RecClean(wsLoss.Cells(i, 15).Value2)
            If Len(uFrom) > 0 And Not RecIsSklad(uFrom) And Not RecIsWriteOff(uFrom) Then
                dictCands(uFrom) = CLng(IIf(dictCands.exists(uFrom), dictCands(uFrom), 0)) + 10
            End If
        Next i
    End If

    ' 2. Підрахунок частоти підрозділів у ротній Базі (AllData)
    If IsArray(unitData) Then
        nRows = UBound(unitData, 1)
        For i = 1 To nRows
            If Len(RecClean(unitData(i, 2))) > 0 Then
                uFrom = RecClean(unitData(i, 8))
                uTo = RecClean(unitData(i, 9))
                If Len(uFrom) > 0 And Not RecIsSklad(uFrom) And Not RecIsWriteOff(uFrom) _
                   And StrComp(uFrom, "А4219", vbTextCompare) <> 0 _
                   And StrComp(uFrom, "СОВТ та МСВ", vbTextCompare) <> 0 Then
                    dictCands(uFrom) = CLng(IIf(dictCands.exists(uFrom), dictCands(uFrom), 0)) + 1
                End If
                If Len(uTo) > 0 And Not RecIsSklad(uTo) And Not RecIsWriteOff(uTo) _
                   And StrComp(uTo, "А4219", vbTextCompare) <> 0 _
                   And StrComp(uTo, "СОВТ та МСВ", vbTextCompare) <> 0 Then
                    dictCands(uTo) = CLng(IIf(dictCands.exists(uTo), dictCands(uTo), 0)) + 1
                End If
            End If
        Next i
    End If

    If dictCands.count > 0 Then
        bestCnt = -1
        For Each k In dictCands.keys
            If CLng(dictCands(k)) > bestCnt Then
                bestCnt = CLng(dictCands(k))
                bestUnit = CStr(k)
            End If
        Next k
        RecDetectUnitName = bestUnit
        Exit Function
    End If

    ' 3. З Таблиця6 на аркуші Довідники ротної книги
    If Not wsDict Is Nothing Then
        On Error Resume Next
        Dim tb6 As ListObject
        Set tb6 = wsDict.ListObjects("Таблиця6")
        If Not tb6 Is Nothing Then
            If Not tb6.DataBodyRange Is Nothing Then
                Dim colUnitIdx As Long
                colUnitIdx = tb6.ListColumns("Підрозділ").Index
                If colUnitIdx > 0 Then
                    For i = 1 To tb6.ListRows.count
                        uFrom = RecClean(tb6.DataBodyRange.Cells(i, colUnitIdx).Value2)
                        If Len(uFrom) > 0 And Not RecIsSklad(uFrom) And Not RecIsWriteOff(uFrom) Then
                            RecDetectUnitName = uFrom
                            Exit Function
                        End If
                    Next i
                End If
            End If
        End If
        On Error GoTo 0
    End If

    ' 4. Запасне значення з B2 на аркуші Звірка
    uFrom = RecClean(existingB2)
    If Len(uFrom) > 0 Then RecDetectUnitName = uFrom
End Function

Private Function RecPickUnitWithForm(ByVal dictCands As Object) As String
    Dim frm As UserForm1
    Dim arr() As String
    Dim k As Variant, idx As Long

    ReDim arr(0 To dictCands.count - 1)
    idx = 0
    For Each k In dictCands.keys
        arr(idx) = CStr(k)
        idx = idx + 1
    Next k

    Set frm = New UserForm1
    frm.Caption = "Оберіть підрозділ для звірки"
    frm.ListData = arr
    frm.show
    If frm.ListBox1.ListIndex <> -1 Then
        RecPickUnitWithForm = RecClean(frm.ListBox1.value)
    End If
    Unload frm
End Function

Private Sub RecReadLossJournal( _
    ByVal wsLoss As Worksheet, _
    ByVal targetUnit As String, _
    ByVal hasStartDate As Boolean, ByVal startDate As Date, _
    ByVal hasEndDate As Boolean, ByVal endDate As Date, _
    ByRef dictLossJournal As Object)

    Dim lastRow As Long, r As Long
    Dim itemName As String, serialNum As String
    Dim repDateTxt As String, repNumTxt As String, statusTxt As String
    Dim transTxt As String, itemUnit As String, itemCode As String, rowUnit As String
    Dim qty As Double, price As Double, evtDate As Date, hasEvt As Boolean
    Dim itemKey As String, entryTxt As String, infoArr As Variant

    lastRow = wsLoss.Cells(wsLoss.Rows.count, 3).End(xlUp).Row
    If lastRow < 5 Then Exit Sub

    For r = 5 To lastRow
        itemName = RecClean(wsLoss.Cells(r, 3).Value2)
        If Len(itemName) = 0 Then GoTo NextLossRow
        If InStr(1, itemName, "РАЗОМ", vbTextCompare) > 0 Then GoTo NextLossRow

        qty = RecSafeNum(wsLoss.Cells(r, 5).Value2)
        If qty <= 0# Then GoTo NextLossRow

        rowUnit = RecClean(wsLoss.Cells(r, 15).Value2)
        If Len(rowUnit) > 0 And StrComp(rowUnit, targetUnit, vbTextCompare) <> 0 Then GoTo NextLossRow

        hasEvt = RecTryParseDate(wsLoss.Cells(r, 2).Value2, evtDate)
        If Not hasEvt Then hasEvt = RecTryParseDate(wsLoss.Cells(r, 8).Value2, evtDate)
        If hasStartDate Or hasEndDate Then
            If Not hasEvt Then GoTo NextLossRow
            If hasStartDate And evtDate < startDate Then GoTo NextLossRow
            If hasEndDate And evtDate > endDate Then GoTo NextLossRow
        End If

        serialNum = RecClean(wsLoss.Cells(r, 4).Value2)
        price = RecSafeNum(wsLoss.Cells(r, 6).Value2)
        repDateTxt = RecClean(wsLoss.Cells(r, 8).Value2)
        If Len(repDateTxt) = 0 And hasEvt Then repDateTxt = Format$(evtDate, "dd.mm.yyyy")
        repNumTxt = RecClean(wsLoss.Cells(r, 9).Value2)
        statusTxt = RecClean(wsLoss.Cells(r, 10).Value2)
        transTxt = RecClean(wsLoss.Cells(r, 11).Value2)
        itemUnit = RecClean(wsLoss.Cells(r, 12).Value2)
        itemCode = RecClean(wsLoss.Cells(r, 13).Value2)

        itemKey = RecMakeItemKey(itemCode, itemName, price, itemUnit)
        entryTxt = "Рапорт № " & IIf(Len(repNumTxt) > 0, repNumTxt, "б/н") & _
                   IIf(Len(repDateTxt) > 0, " від " & repDateTxt, vbNullString) & _
                   " (" & qty & " од." & IIf(Len(serialNum) > 0, ", сер. " & serialNum, vbNullString) & ")" & _
                   IIf(Len(statusTxt) > 0, " — " & statusTxt, vbNullString) & _
                   IIf(Len(transTxt) > 0, " [У базі роти: " & transTxt & "]", " [НЕ перенесено в базу роти]")

        If Not dictLossJournal.exists(itemKey) Then
            dictLossJournal.Add itemKey, Array(qty, entryTxt, IIf(Len(transTxt) = 0, qty, 0#))
        Else
            infoArr = dictLossJournal(itemKey)
            infoArr(0) = CDbl(infoArr(0)) + qty
            infoArr(1) = CStr(infoArr(1)) & "; " & entryTxt
            If Len(transTxt) = 0 Then infoArr(2) = CDbl(infoArr(2)) + qty
            dictLossJournal(itemKey) = infoArr
        End If

        ' Також зберігаємо індекс за (Найменування || Ціна) для фолбеку при порожніх Коді/Од.вим.
        Dim fallbackKey As String
        fallbackKey = "@NP||" & LCase$(itemName) & "||" & CStr(Round(price, 2))
        If Not dictLossJournal.exists(fallbackKey) Then
            dictLossJournal.Add fallbackKey, itemKey
        End If

NextLossRow:
    Next r
End Sub

Private Sub RecAggregateForUnit( _
    ByVal data As Variant, _
    ByVal targetUnit As String, _
    ByVal dictInternal As Object, _
    ByVal hasStartDate As Boolean, ByVal startDate As Date, _
    ByVal hasEndDate As Boolean, ByVal endDate As Date, _
    ByRef dictUnitStat As Object, _
    ByRef dictItemMeta As Object, _
    ByRef dictDocs As Object, _
    ByRef dictDocsMeta As Object, _
    ByVal isServiceSide As Boolean)

    Dim i As Long, nRows As Long
    Dim itemName As String, itemCode As String, itemUnit As String
    Dim uFrom As String, uTo As String, docType As String, docNum As String, opType As String
    Dim price As Double, vIn As Double, vOut As Double, qty As Double
    Dim rowDate As Date, hasDate As Boolean
    Dim itemKey As String, docKey As String
    Dim isTargetSklad As Boolean
    Dim dIn As Double, dRet As Double, dDes As Double
    Dim docQty As Double, docKind As String

    If Not IsArray(data) Then Exit Sub
    nRows = UBound(data, 1)
    isTargetSklad = RecIsSklad(targetUnit)

    For i = 1 To nRows
        itemName = RecClean(data(i, 2))
        If Len(itemName) = 0 Then GoTo NextDataRow

        hasDate = RecTryParseDate(data(i, 13), rowDate)
        If hasStartDate Or hasEndDate Then
            If Not hasDate Then GoTo NextDataRow
            If hasStartDate And rowDate < startDate Then GoTo NextDataRow
            If hasEndDate And rowDate > endDate Then GoTo NextDataRow
        End If

        uFrom = RecClean(data(i, 8))
        uTo = RecClean(data(i, 9))
        vIn = RecSafeNum(data(i, 6))
        vOut = RecSafeNum(data(i, 7))
        docType = RecClean(data(i, 25))
        docNum = RecClean(data(i, 14))
        opType = LCase$(RecClean(data(i, 26)))
        itemCode = RecClean(data(i, 18))
        itemUnit = RecClean(data(i, 4))
        price = RecSafeNum(data(i, 20))

        itemKey = RecMakeItemKey(itemCode, itemName, price, itemUnit)

        dIn = 0#: dRet = 0#: dDes = 0#
        docQty = 0#: docKind = vbNullString

        If RecIsWriteOff(uTo) Then
            ' Списання / знищення
            If vOut > 0 Then qty = vOut Else qty = vIn
            If qty > 0 And StrComp(uFrom, targetUnit, vbTextCompare) = 0 Then
                dDes = qty
                docQty = qty
                docKind = "Списання"
            End If

        ElseIf RecIsSklad(uFrom) And Not RecIsSklad(uTo) Then
            ' Видача зі Складу на підрозділ
            If vOut > 0 Then qty = vOut Else qty = vIn
            If qty > 0 Then
                If isTargetSklad And StrComp(uFrom, targetUnit, vbTextCompare) = 0 Then
                    dRet = qty
                    docQty = -qty
                    docKind = "Видача зі складу"
                ElseIf StrComp(uTo, targetUnit, vbTextCompare) = 0 Then
                    dIn = qty
                    docQty = qty
                    docKind = "Отримано зі складу"
                End If
            End If

        ElseIf RecIsSklad(uTo) And Not RecIsSklad(uFrom) Then
            ' Повернення на Склад або зовнішнє надходження
            If vIn > 0 Then qty = vIn Else qty = vOut
            If qty > 0 Then
                If Not isTargetSklad And StrComp(uFrom, targetUnit, vbTextCompare) = 0 Then
                    dRet = qty
                    docQty = qty
                    docKind = "Повернено на склад"
                ElseIf RecIsReturnToSklad(uFrom, LCase$(docType), opType, dictInternal) Then
                    If isTargetSklad And StrComp(uTo, targetUnit, vbTextCompare) = 0 Then
                        dIn = qty
                        docQty = qty
                        docKind = "Повернено на склад"
                    End If
                ElseIf isTargetSklad And StrComp(uTo, targetUnit, vbTextCompare) = 0 Then
                    dIn = qty
                    docQty = qty
                    docKind = "Отримано ззовні"
                End If
            End If

        ElseIf Len(uFrom) > 0 And Len(uTo) > 0 And StrComp(uFrom, uTo, vbTextCompare) <> 0 Then
            ' Передача між підрозділами (або пряме надходження)
            If vOut > 0 Then qty = vOut Else qty = vIn
            If qty > 0 Then
                If StrComp(uTo, targetUnit, vbTextCompare) = 0 Then
                    dIn = qty
                    docQty = qty
                    docKind = "Передача (прихід)"
                ElseIf StrComp(uFrom, targetUnit, vbTextCompare) = 0 Then
                    dRet = qty
                    docQty = qty
                    docKind = "Передача (видаток)"
                End If
            End If
        End If

        If dIn <> 0# Or dRet <> 0# Or dDes <> 0# Then
            If Not dictItemMeta.exists(itemKey) Then
                dictItemMeta.Add itemKey, Array(itemCode, itemName, itemUnit, price)
            End If

            Dim st As Variant
            If Not dictUnitStat.exists(itemKey) Then
                dictUnitStat.Add itemKey, Array(0#, 0#, 0#)
            End If
            st = dictUnitStat(itemKey)
            st(0) = CDbl(st(0)) + dIn
            st(1) = CDbl(st(1)) + dRet
            st(2) = CDbl(st(2)) + dDes
            dictUnitStat(itemKey) = st

            ' Індексація по документах
            docKey = RecNormDocNum(docNum) & KEY_SEP & LCase$(itemName)
            Dim dArr As Variant
            If Not dictDocs.exists(docKey) Then
                dictDocs.Add docKey, Array(docQty, 1&)
            Else
                dArr = dictDocs(docKey)
                dArr(0) = CDbl(dArr(0)) + docQty
                dArr(1) = CLng(dArr(1)) + 1&
                dictDocs(docKey) = dArr
            End If

            If Not dictDocsMeta.exists(docKey) Then
                dictDocsMeta.Add docKey, Array(docType, docNum, IIf(hasDate, Format$(rowDate, "dd.mm.yyyy"), vbNullString), itemName, docKind)
            ElseIf Not isServiceSide Then
                ' Доповнюємо тип/дату, якщо раніше було порожньо
                Dim dm As Variant
                dm = dictDocsMeta(docKey)
                If Len(CStr(dm(0))) = 0 Then dm(0) = docType
                If Len(CStr(dm(1))) = 0 Then dm(1) = docNum
                If Len(CStr(dm(2))) = 0 And hasDate Then dm(2) = Format$(rowDate, "dd.mm.yyyy")
                dictDocsMeta(docKey) = dm
            End If
        End If

NextDataRow:
    Next i
End Sub

Private Sub RecRenderReport( _
    ByVal ws As Worksheet, _
    ByVal targetUnit As String, _
    ByVal unitFilePath As String, _
    ByVal dictItemMeta As Object, _
    ByVal dictSvcStat As Object, _
    ByVal dictUnitStat As Object, _
    ByVal dictLossJournal As Object, _
    ByVal dictDocsSvc As Object, _
    ByVal dictDocsUnit As Object, _
    ByVal dictDocsMeta As Object, _
    ByRef cntTotal As Long, _
    ByRef cntMatch As Long, _
    ByRef cntLossOnly As Long, _
    ByRef cntDiff As Long, _
    ByRef cntSvcOnly As Long, _
    ByRef cntUnitOnly As Long, _
    ByRef cntDocIssues As Long)

    Dim allKeysDict As Object
    Dim k As Variant, keysArr As Variant
    Dim i As Long, j As Long, tmpKey As String
    Dim meta As Variant, svcSt As Variant, unitSt As Variant, lossInfo As Variant
    Dim svcIn As Double, svcRet As Double, svcDes As Double, svcBal As Double
    Dim unitIn As Double, unitRet As Double, unitDes As Double, unitBal As Double
    Dim diffBal As Double, diffDes As Double
    Dim statusTxt As String, lossTxt As String, fallbackKey As String
    Dim out1() As Variant, rowColors() As Long
    Dim rOut As Long, rowCount As Long

    ' Заголовок шапки
    ws.Range("B2").value = targetUnit
    ws.Range("B3").value = unitFilePath

    ' Очищаємо все нижче 4-го рядка
    Dim lastClearRow As Long
    lastClearRow = ws.Cells(ws.Rows.count, 2).End(xlUp).Row
    If lastClearRow < ws.Cells(ws.Rows.count, 1).End(xlUp).Row Then lastClearRow = ws.Cells(ws.Rows.count, 1).End(xlUp).Row
    If lastClearRow >= 5 Then
        ws.Range("A5:Q" & (lastClearRow + 50)).Clear
    Else
        ws.Range("A5:Q100").Clear
    End If

    ' Об'єднуємо ключі з dictItemMeta та журналу втрат (якщо є позиції з втрат без запису в Базі)
    Set allKeysDict = CreateObject("Scripting.Dictionary")
    allKeysDict.CompareMode = vbTextCompare
    For Each k In dictItemMeta.keys
        allKeysDict(CStr(k)) = True
    Next k

    ' Заголовки Таблиці 1 (рядок 5)
    Dim hdr1 As Variant
    hdr1 = Array("№", "Найменування", "Код номенклатури", "Од. вим.", "Ціна, грн", _
                 "Служба: Отримано", "Служба: Повернено", "Служба: Знищено", "Служба: Залишок", _
                 "Підр.: Отримано", "Підр.: Повернено", "Підр.: Знищено", "Підр.: Залишок", _
                 "Різниця Залишку", "Різниця Знищеного", "Статус звірки", "Журнал втрат роти (рапорт / статус)")
    ws.Range("A5:Q5").value = hdr1
    With ws.Range("A5:Q5")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 120)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .RowHeight = 30
    End With

    rowCount = allKeysDict.count
    cntTotal = rowCount: cntMatch = 0: cntLossOnly = 0
    cntDiff = 0: cntSvcOnly = 0: cntUnitOnly = 0

    If rowCount > 0 Then
        keysArr = allKeysDict.keys
        ' Сортування по найменуванню
        For i = 0 To rowCount - 2
            For j = i + 1 To rowCount - 1
                If StrComp(CStr(dictItemMeta(keysArr(i))(1)), CStr(dictItemMeta(keysArr(j))(1)), vbTextCompare) > 0 Then
                    tmpKey = CStr(keysArr(i))
                    keysArr(i) = keysArr(j)
                    keysArr(j) = tmpKey
                End If
            Next j
        Next i

        ReDim out1(1 To rowCount, 1 To 17)
        ReDim rowColors(1 To rowCount)

        For i = 0 To rowCount - 1
            rOut = i + 1
            meta = dictItemMeta(keysArr(i))

            If dictSvcStat.exists(keysArr(i)) Then
                svcSt = dictSvcStat(keysArr(i))
            Else
                svcSt = Array(0#, 0#, 0#)
            End If
            If dictUnitStat.exists(keysArr(i)) Then
                unitSt = dictUnitStat(keysArr(i))
            Else
                unitSt = Array(0#, 0#, 0#)
            End If

            svcIn = Round(CDbl(svcSt(0)), 6)
            svcRet = Round(CDbl(svcSt(1)), 6)
            svcDes = Round(CDbl(svcSt(2)), 6)
            svcBal = Round(svcIn - svcRet - svcDes, 6)

            unitIn = Round(CDbl(unitSt(0)), 6)
            unitRet = Round(CDbl(unitSt(1)), 6)
            unitDes = Round(CDbl(unitSt(2)), 6)
            unitBal = Round(unitIn - unitRet - unitDes, 6)

            lossTxt = vbNullString
            If dictLossJournal.exists(keysArr(i)) Then
                lossInfo = dictLossJournal(keysArr(i))
                lossTxt = CStr(lossInfo(1))
            Else
                fallbackKey = "@NP||" & LCase$(CStr(meta(1))) & "||" & CStr(Round(CDbl(meta(3)), 2))
                If dictLossJournal.exists(fallbackKey) Then
                    lossInfo = dictLossJournal(dictLossJournal(fallbackKey))
                    lossTxt = CStr(lossInfo(1))
                End If
            End If

            diffBal = Round(svcBal - unitBal, 6)
            diffDes = Round(unitDes - svcDes, 6)

            If svcIn = 0 And svcRet = 0 And svcDes = 0 And (unitIn <> 0 Or unitRet <> 0 Or unitDes <> 0) Then
                statusTxt = "Тільки у Підрозділі"
                rowColors(rOut) = RGB(252, 228, 214)
                cntUnitOnly = cntUnitOnly + 1
            ElseIf unitIn = 0 And unitRet = 0 And unitDes = 0 And (svcIn <> 0 Or svcRet <> 0 Or svcDes <> 0) Then
                statusTxt = "Тільки у Службі"
                rowColors(rOut) = RGB(252, 228, 214)
                cntSvcOnly = cntSvcOnly + 1
            ElseIf Abs(diffBal) < 0.0001 And Abs(diffDes) < 0.0001 And Abs(svcIn - unitIn) < 0.0001 And Abs(svcRet - unitRet) < 0.0001 Then
                If Len(lossTxt) > 0 Then
                    statusTxt = "Подано ротою на списання (не проведено в Службі)"
                    rowColors(rOut) = RGB(255, 242, 204)
                    cntLossOnly = cntLossOnly + 1
                Else
                    statusTxt = "Збігається"
                    rowColors(rOut) = RGB(226, 239, 218)
                    cntMatch = cntMatch + 1
                End If
            ElseIf (diffDes > 0.0001 Or Len(lossTxt) > 0) And Abs(svcIn - unitIn) < 0.0001 And Abs(svcRet - unitRet) < 0.0001 Then
                statusTxt = "Подано ротою на списання (не проведено в Службі)"
                rowColors(rOut) = RGB(255, 242, 204)
                cntLossOnly = cntLossOnly + 1
            ElseIf Len(lossTxt) > 0 Or diffDes > 0.0001 Then
                statusTxt = "Розбіжність (є запис у журналі втрат роти)"
                rowColors(rOut) = RGB(255, 242, 204)
                cntLossOnly = cntLossOnly + 1
            Else
                statusTxt = "Розбіжність"
                rowColors(rOut) = RGB(248, 203, 173)
                cntDiff = cntDiff + 1
            End If

            out1(rOut, 1) = rOut
            out1(rOut, 2) = meta(1)
            out1(rOut, 3) = meta(0)
            out1(rOut, 4) = meta(2)
            out1(rOut, 5) = meta(3)
            out1(rOut, 6) = svcIn
            out1(rOut, 7) = svcRet
            out1(rOut, 8) = svcDes
            out1(rOut, 9) = svcBal
            out1(rOut, 10) = unitIn
            out1(rOut, 11) = unitRet
            out1(rOut, 12) = unitDes
            out1(rOut, 13) = unitBal
            out1(rOut, 14) = diffBal
            out1(rOut, 15) = diffDes
            out1(rOut, 16) = statusTxt
            out1(rOut, 17) = lossTxt
        Next i

        ws.Range("A6").Resize(rowCount, 17).value = out1
        For i = 1 To rowCount
            ws.Range(ws.Cells(5 + i, 1), ws.Cells(5 + i, 17)).Interior.Color = rowColors(i)
        Next i
        With ws.Range("A5").Resize(rowCount + 1, 17)
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(190, 190, 190)
        End With
        ws.Range("E6").Resize(rowCount, 1).NumberFormat = "#,##0.00"
    End If

    ' -------------------------------------------------------------------------
    ' Таблиця 2: Деталізація розбіжностей по документах
    ' -------------------------------------------------------------------------
    Dim t2Start As Long
    t2Start = 6 + IIf(rowCount > 0, rowCount, 1) + 2

    ws.Cells(t2Start, 1).value = "ДЕТАЛІЗАЦІЯ РОЗБІЖНОСТЕЙ ПО ДОКУМЕНТАХ"
    ws.Cells(t2Start, 1).Font.Bold = True
    ws.Cells(t2Start, 1).Font.Size = 11

    Dim hdr2 As Variant
    hdr2 = Array("№", "Тип документа", "№ документа", "Дата документа", "Найменування майна", _
                 "К-сть у Службі", "К-сть у Підрозділі", "Різниця", "Статус / Причина")
    ws.Range(ws.Cells(t2Start + 1, 1), ws.Cells(t2Start + 1, 9)).value = hdr2
    With ws.Range(ws.Cells(t2Start + 1, 1), ws.Cells(t2Start + 1, 9))
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(56, 87, 35)
        .HorizontalAlignment = xlCenter
    End With

    Dim allDocKeys As Object
    Set allDocKeys = CreateObject("Scripting.Dictionary")
    allDocKeys.CompareMode = vbTextCompare
    For Each k In dictDocsSvc.keys
        allDocKeys(CStr(k)) = True
    Next k
    For Each k In dictDocsUnit.keys
        allDocKeys(CStr(k)) = True
    Next k

    Dim docRows() As Variant
    Dim docColors() As Long
    Dim dMeta As Variant, dS As Variant, dU As Variant
    Dim qS As Double, qU As Double, cS As Long, cU As Long
    Dim dStatus As String, dColor As Long

    If allDocKeys.count > 0 Then
        ReDim docRows(1 To allDocKeys.count, 1 To 9)
        ReDim docColors(1 To allDocKeys.count)
    End If

    cntDocIssues = 0
    For Each k In allDocKeys.keys
        If dictDocsSvc.exists(k) Then dS = dictDocsSvc(k) Else dS = Array(0#, 0&)
        If dictDocsUnit.exists(k) Then dU = dictDocsUnit(k) Else dU = Array(0#, 0&)

        qS = Round(CDbl(dS(0)), 6): cS = CLng(dS(1))
        qU = Round(CDbl(dU(0)), 6): cU = CLng(dU(1))

        If Abs(qS - qU) > 0.0001 Or cS <> cU Then
            dMeta = dictDocsMeta(k)
            If cS > 0 And cU = 0 Then
                dStatus = "Не імпортовано підрозділом"
                dColor = RGB(248, 203, 173)
            ElseIf cS = 0 And cU > 0 Then
                If LCase$(CStr(dMeta(4))) = "списання" Or InStr(1, LCase$(CStr(dMeta(0))), "рапорт", vbTextCompare) > 0 Then
                    dStatus = "Списання в підрозділі (не проведено в Службі)"
                    dColor = RGB(255, 242, 204)
                Else
                    dStatus = "Є тільки у підрозділі"
                    dColor = RGB(252, 228, 214)
                End If
            ElseIf cU > cS And qU > qS Then
                dStatus = "Можливий дубль у підрозділі"
                dColor = RGB(248, 203, 173)
            Else
                dStatus = "Різна кількість або дубль"
                dColor = RGB(248, 203, 173)
            End If

            cntDocIssues = cntDocIssues + 1
            docRows(cntDocIssues, 1) = cntDocIssues
            docRows(cntDocIssues, 2) = dMeta(0)
            docRows(cntDocIssues, 3) = dMeta(1)
            docRows(cntDocIssues, 4) = dMeta(2)
            docRows(cntDocIssues, 5) = dMeta(3)
            docRows(cntDocIssues, 6) = qS
            docRows(cntDocIssues, 7) = qU
            docRows(cntDocIssues, 8) = Round(qS - qU, 6)
            docRows(cntDocIssues, 9) = dStatus
            docColors(cntDocIssues) = dColor
        End If
    Next k

    If cntDocIssues > 0 Then
        Dim out2() As Variant
        Dim cIdx As Long
        ReDim out2(1 To cntDocIssues, 1 To 9)
        For i = 1 To cntDocIssues
            For cIdx = 1 To 9
                out2(i, cIdx) = docRows(i, cIdx)
            Next cIdx
        Next i
        ws.Range(ws.Cells(t2Start + 2, 1), ws.Cells(t2Start + 1 + cntDocIssues, 9)).value = out2
        For i = 1 To cntDocIssues
            ws.Range(ws.Cells(t2Start + 1 + i, 1), ws.Cells(t2Start + 1 + i, 9)).Interior.Color = docColors(i)
        Next i
        With ws.Range(ws.Cells(t2Start + 1, 1), ws.Cells(t2Start + 1 + cntDocIssues, 9))
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(190, 190, 190)
        End With
    Else
        ws.Cells(t2Start + 2, 1).value = 1
        ws.Cells(t2Start + 2, 5).value = "Розбіжностей по документах не виявлено"
        ws.Range(ws.Cells(t2Start + 2, 1), ws.Cells(t2Start + 2, 9)).Interior.Color = RGB(226, 239, 218)
    End If

    ' Підсумок у F2
    ws.Range("F2").value = "Позицій: " & cntTotal & _
                          " | Збіг: " & cntMatch & _
                          " | Втрати роти: " & cntLossOnly & _
                          " | Розбіжності: " & (cntDiff + cntSvcOnly + cntUnitOnly) & _
                          " | Проблемних док.: " & cntDocIssues

    ws.Columns("A:Q").AutoFit
    If ws.Columns("B").ColumnWidth < 30 Then ws.Columns("B").ColumnWidth = 30
    If ws.Columns("P").ColumnWidth < 34 Then ws.Columns("P").ColumnWidth = 34
    If ws.Columns("Q").ColumnWidth < 45 Then ws.Columns("Q").ColumnWidth = 45
End Sub

'===============================================================================
' ДОПОМІЖНІ ФУНКЦІЇ
'===============================================================================

Private Function RecEnsureSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set RecEnsureSheet = wb.Worksheets(sheetName)
    On Error GoTo 0
    If RecEnsureSheet Is Nothing Then
        Set RecEnsureSheet = wb.Worksheets.Add(Before:=wb.Worksheets(1))
        RecEnsureSheet.name = sheetName
    End If
End Function

Private Function RecMakeItemKey( _
    ByVal itemCode As String, ByVal itemName As String, _
    ByVal price As Double, ByVal itemUnit As String) As String
    RecMakeItemKey = itemCode & KEY_SEP & itemName & KEY_SEP & CStr(Round(price, 2)) & KEY_SEP & itemUnit
End Function

Private Function RecNormDocNum(ByVal s As String) As String
    Dim t As String
    t = LCase$(RecClean(s))
    t = Replace(t, "№", vbNullString)
    t = Replace(t, " ", vbNullString)
    RecNormDocNum = t
End Function

Private Function RecIsSklad(ByVal u As String) As Boolean
    RecIsSklad = (Left$(LCase$(Trim$(u)), 5) = "склад")
End Function

Private Function RecIsWriteOff(ByVal u As String) As Boolean
    Dim t As String
    t = LCase$(Trim$(u))
    RecIsWriteOff = (Len(t) = 0 Or InStr(1, t, "списан", vbTextCompare) > 0 Or _
                     InStr(1, t, "знищен", vbTextCompare) > 0 Or _
                     InStr(1, t, "втрат", vbTextCompare) > 0 Or _
                     InStr(1, t, "утиліз", vbTextCompare) > 0)
End Function

Private Function RecIsReturnToSklad( _
    ByVal uFrom As String, ByVal docType As String, _
    ByVal opType As String, ByVal dictInternal As Object) As Boolean

    If Len(uFrom) = 0 Then Exit Function
    If RecIsSklad(uFrom) Then Exit Function
    If StrComp(uFrom, "А4219", vbTextCompare) = 0 Then Exit Function
    If InStr(1, docType, "акт приймання-передач", vbTextCompare) > 0 Then Exit Function
    If dictInternal.exists(uFrom) Or opType = "внутрішнє переміщення" Then
        RecIsReturnToSklad = True
    End If
End Function

Private Function RecClean(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    s = Trim$(Replace(CStr(v), ChrW(160), " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    RecClean = s
End Function

Private Function RecSafeNum(ByVal v As Variant) As Double
    Dim s As String, decSep As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
            RecSafeNum = CDbl(v)
            Exit Function
    End Select
    s = Trim$(Replace(Replace(CStr(v), ChrW(160), vbNullString), " ", vbNullString))
    If Len(s) = 0 Then Exit Function
    decSep = Application.DecimalSeparator
    s = Replace(Replace(s, ".", decSep), ",", decSep)
    If IsNumeric(s) Then RecSafeNum = CDbl(s)
End Function

Private Function RecTryParseDate(ByVal v As Variant, ByRef outDate As Date) As Boolean
    Dim s As String, p() As String
    Dim d As Long, m As Long, y As Long

    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        outDate = CDate(v)
        RecTryParseDate = True
        Exit Function
    End If
    If IsNumeric(v) Then
        If CDbl(v) > 20000# And CDbl(v) < 80000# Then
            outDate = CDate(CDbl(v))
            RecTryParseDate = True
            Exit Function
        End If
    End If
    s = RecClean(v)
    If Len(s) = 0 Then Exit Function
    If InStr(s, " ") > 0 Then s = Left$(s, InStr(s, " ") - 1)
    If InStr(s, ".") > 0 Then
        p = Split(s, ".")
        If UBound(p) = 2 Then
            If IsNumeric(p(0)) And IsNumeric(p(1)) And IsNumeric(p(2)) Then
                d = CLng(p(0)): m = CLng(p(1)): y = CLng(p(2))
                If y < 100 Then y = y + 2000
                If y >= 1900 And y <= 2200 And m >= 1 And m <= 12 And d >= 1 And d <= 31 Then
                    outDate = DateSerial(y, m, d)
                    RecTryParseDate = True
                    Exit Function
                End If
            End If
        End If
    End If
    If IsDate(s) Then
        outDate = CDate(s)
        RecTryParseDate = True
    End If
End Function
