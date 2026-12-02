Attribute VB_Name = "UnitReconciliation"
Option Explicit

Private Const REC_SHEET As String = "Звірка"
Private Const BASE_SHEET As String = "База"
Private Const LOSS_SHEET As String = "2_Бойові_втрати_та_знищено"
Private Const REC_SEP As String = "||"

' =====================================================================
'  Головна процедура звірки даних Служби та Підрозділу
' =====================================================================
Public Sub RunUnitReconciliation()
    Dim wbSvc As Workbook, wbUnit As Workbook
    Dim wsRec As Worksheet, wsSvcBase As Worksheet, wsUnitBase As Worksheet, wsUnitLoss As Worksheet
    Dim tbSvc As ListObject, tbUnit As ListObject
    Dim unitPath As String
    Dim hasFrom As Boolean, hasTo As Boolean
    Dim dFrom As Date, dTo As Date
    Dim selectedUnit As String

    Dim svcData As Variant, unitData As Variant
    Dim dictSvcStat As Object, dictUnitStat As Object
    Dim dictSvcDocs As Object, dictUnitDocs As Object
    Dim dictLossInfo As Object
    Dim dictMeta As Object

    Set wbSvc = ThisWorkbook
    Set wsRec = wbSvc.Worksheets(REC_SHEET)
    Set wsSvcBase = wbSvc.Worksheets(BASE_SHEET)
    Set tbSvc = wsSvcBase.ListObjects("AllData")

    If tbSvc.DataBodyRange Is Nothing Then
        MsgBox "У таблиці AllData Служби немає даних.", vbExclamation, "Звірка даних"
        Exit Sub
    End If

    ' Вибір файлу підрозділу (.xlsm або .xlsx)
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "Виберіть файл обліку підрозділу для звірки"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Файли Excel", "*.xlsm;*.xlsx;*.xls"
        If .show = False Then Exit Sub
        unitPath = .SelectedItems(1)
    End With

    ' Необов'язковий фільтр дат із D2 / D3
    hasFrom = UR_TryDate(wsRec.Range("D2").value, dFrom)
    hasTo = UR_TryDate(wsRec.Range("D3").value, dTo)
    If Not hasFrom Then dFrom = DateSerial(1900, 1, 1)
    If Not hasTo Then dTo = DateSerial(2100, 12, 31)

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    Set wbUnit = Workbooks.Open(fileName:=unitPath, UpdateLinks:=0, ReadOnly:=True)

    On Error Resume Next
    Set wsUnitBase = wbUnit.Worksheets(BASE_SHEET)
    Set wsUnitLoss = wbUnit.Worksheets(LOSS_SHEET)
    On Error GoTo ErrHandler

    If wsUnitBase Is Nothing Then
        MsgBox "У вибраному файлі не знайдено аркуш «База».", vbCritical, "Звірка даних"
        GoTo CleanExit
    End If

    On Error Resume Next
    Set tbUnit = wsUnitBase.ListObjects("AllData")
    On Error GoTo ErrHandler

    If tbUnit Is Nothing Then
        MsgBox "На аркуші «База» у файлі підрозділу не знайдено таблицю AllData.", vbCritical, "Звірка даних"
        GoTo CleanExit
    End If

    ' Зчитуємо дані підрозділу до закриття зовнішньої книги
    If Not tbUnit.DataBodyRange Is Nothing Then
        unitData = tbUnit.DataBodyRange.Value2
    End If

    Dim uColMap As Object
    Set uColMap = UR_GetColMap(tbUnit)

    ' Зчитуємо журнал втрат підрозділу (2_Бойові_втрати_та_знищено)
    Set dictLossInfo = CreateObject("Scripting.Dictionary")
    dictLossInfo.CompareMode = vbTextCompare
    If Not wsUnitLoss Is Nothing Then
        UR_ReadLossJournal wsUnitLoss, dictLossInfo
    End If

    ' Визначаємо підрозділ з AllData підрозділу або вибираємо вручну
    selectedUnit = UR_DetectUnitName(wbUnit, unitData, uColMap, wsRec)
    wbUnit.Close SaveChanges:=False
    Set wbUnit = Nothing

    If Len(selectedUnit) = 0 Then
        MsgBox "Підрозділ для звірки не вибрано.", vbExclamation, "Звірка даних"
        GoTo CleanExit
    End If

    ' Зчитуємо AllData Служби
    svcData = tbSvc.DataBodyRange.Value2
    Dim sColMap As Object
    Set sColMap = UR_GetColMap(tbSvc)

    Set dictSvcStat = CreateObject("Scripting.Dictionary")
    dictSvcStat.CompareMode = vbTextCompare
    Set dictUnitStat = CreateObject("Scripting.Dictionary")
    dictUnitStat.CompareMode = vbTextCompare
    Set dictSvcDocs = CreateObject("Scripting.Dictionary")
    dictSvcDocs.CompareMode = vbTextCompare
    Set dictUnitDocs = CreateObject("Scripting.Dictionary")
    dictUnitDocs.CompareMode = vbTextCompare
    Set dictMeta = CreateObject("Scripting.Dictionary")
    dictMeta.CompareMode = vbTextCompare

    UR_CollectUnitBalance svcData, sColMap, selectedUnit, hasFrom Or hasTo, dFrom, dTo, dictSvcStat, dictSvcDocs, dictMeta
    If Not IsEmpty(unitData) Then
        UR_CollectUnitBalance unitData, uColMap, selectedUnit, hasFrom Or hasTo, dFrom, dTo, dictUnitStat, dictUnitDocs, dictMeta
    End If

    ' Заповнюємо шапку звіту
    wsRec.Range("B2").value = selectedUnit
    wsRec.Range("B3").value = unitPath

    ' Очищаємо старі результати (рядок 6 і нижче)
    If wsRec.AutoFilterMode Then wsRec.AutoFilterMode = False
    Dim lastClear As Long
    lastClear = wsRec.UsedRange.Row + wsRec.UsedRange.Rows.count + 5
    If lastClear < 100 Then lastClear = 100
    wsRec.Range("A6:Q" & lastClear).Clear

    ' Формуємо Таблицю 1: Звірка балансу за номенклатурою
    Dim dictAllKeys As Object, k As Variant
    Set dictAllKeys = CreateObject("Scripting.Dictionary")
    dictAllKeys.CompareMode = vbTextCompare
    For Each k In dictSvcStat.Keys: dictAllKeys(CStr(k)) = True: Next k
    For Each k In dictUnitStat.Keys: dictAllKeys(CStr(k)) = True: Next k

    Dim totalItems As Long, cntMatch As Long, cntPendingDes As Long, cntMismatch As Long
    totalItems = dictAllKeys.count
    cntMatch = 0: cntPendingDes = 0: cntMismatch = 0

    UR_WriteBalanceHeader wsRec, 6

    Dim rOut As Long
    rOut = 6
    If totalItems > 0 Then
        Dim outArr() As Variant, statusArr() As String
        ReDim outArr(1 To totalItems, 1 To 17)
        ReDim statusArr(1 To totalItems)

        Dim idx As Long, parts() As String, meta As Variant
        Dim sArr As Variant, uArr As Variant
        Dim sIn As Double, sRet As Double, sDes As Double, sBal As Double
        Dim uIn As Double, uRet As Double, uDes As Double, uBal As Double
        Dim dBal As Double, dDes As Double
        Dim stText As String, lossKey As String, lossNote As String

        idx = 0
        For Each k In dictAllKeys.Keys
            idx = idx + 1
            parts = Split(CStr(k), REC_SEP)
            meta = dictMeta(CStr(k))

            If dictSvcStat.exists(CStr(k)) Then
                sArr = dictSvcStat(CStr(k))
                sIn = Round(CDbl(sArr(0)), 6)
                sRet = Round(CDbl(sArr(1)), 6)
                sDes = Round(CDbl(sArr(2)), 6)
            Else
                sIn = 0#: sRet = 0#: sDes = 0#
            End If
            sBal = Round(sIn - sRet - sDes, 6)

            If dictUnitStat.exists(CStr(k)) Then
                uArr = dictUnitStat(CStr(k))
                uIn = Round(CDbl(uArr(0)), 6)
                uRet = Round(CDbl(uArr(1)), 6)
                uDes = Round(CDbl(uArr(2)), 6)
            Else
                uIn = 0#: uRet = 0#: uDes = 0#
            End If
            uBal = Round(uIn - uRet - uDes, 6)

            dBal = Round(sBal - uBal, 6)
            dDes = Round(uDes - sDes, 6)

            lossKey = parts(1) & REC_SEP & parts(2)
            lossNote = ""
            If dictLossInfo.exists(lossKey) Then
                lossNote = CStr(dictLossInfo(lossKey)(1))
            End If

            If Not dictUnitStat.exists(CStr(k)) Then
                stText = "Тільки у Службі"
                cntMismatch = cntMismatch + 1
            ElseIf Not dictSvcStat.exists(CStr(k)) Then
                stText = "Тільки у Підрозділі"
                cntMismatch = cntMismatch + 1
            ElseIf dBal = 0 And Round(sIn - uIn, 6) = 0 And Round(sRet - uRet, 6) = 0 And dDes = 0 Then
                stText = "Збігається"
                cntMatch = cntMatch + 1
            ElseIf Round(sIn - uIn, 6) = 0 And Round(sRet - uRet, 6) = 0 And dDes > 0 And dBal = dDes Then
                stText = "Подано ротою на списання (не проведено в Службі)"
                cntPendingDes = cntPendingDes + 1
            ElseIf dBal > 0 And Len(lossNote) > 0 Then
                stText = "Розбіжність (є запис у журналі втрат роти)"
                cntPendingDes = cntPendingDes + 1
            Else
                stText = "Розбіжність"
                cntMismatch = cntMismatch + 1
            End If

            outArr(idx, 1) = idx
            outArr(idx, 2) = parts(1)
            outArr(idx, 3) = parts(0)
            outArr(idx, 4) = parts(3)
            outArr(idx, 5) = UR_SafeNum(parts(2))
            outArr(idx, 6) = sIn
            outArr(idx, 7) = sRet
            outArr(idx, 8) = sDes
            outArr(idx, 9) = sBal
            outArr(idx, 10) = uIn
            outArr(idx, 11) = uRet
            outArr(idx, 12) = uDes
            outArr(idx, 13) = uBal
            outArr(idx, 14) = dBal
            outArr(idx, 15) = dDes
            outArr(idx, 16) = stText
            outArr(idx, 17) = lossNote
            statusArr(idx) = stText
        Next k

        wsRec.Range("A7").Resize(totalItems, 17).value = outArr
        UR_FormatBalanceRows wsRec, 7, 6 + totalItems, statusArr
        rOut = 6 + totalItems
    End If

    wsRec.Range("A6:Q" & rOut).AutoFilter

    ' Таблиця 2: Деталізація розбіжностей по документах (№ документа)
    Dim docHeaderRow As Long, docCount As Long
    docHeaderRow = rOut + 3
    docCount = UR_WriteDocMismatches(wsRec, docHeaderRow, dictSvcDocs, dictUnitDocs)

    wsRec.Range("F2").value = "Позицій: " & totalItems & " | Збігається: " & cntMatch & _
                              " | На списання: " & cntPendingDes & " | Розбіжностей: " & cntMismatch & _
                              " | Проблемних док.: " & docCount

    wsRec.Columns("A:Q").AutoFit
    If wsRec.Columns("B").ColumnWidth > 45 Then wsRec.Columns("B").ColumnWidth = 45
    If wsRec.Columns("Q").ColumnWidth > 45 Then wsRec.Columns("Q").ColumnWidth = 45

CleanExit:
    If Not wbUnit Is Nothing Then
        On Error Resume Next
        wbUnit.Close SaveChanges:=False
        Set wbUnit = Nothing
        On Error GoTo 0
    End If
    Application.Calculation = xlCalculationAutomatic
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    If Len(selectedUnit) > 0 Then
        MsgBox "Звірку завершено для підрозділу: " & selectedUnit & vbCrLf & _
               "Всього позицій: " & totalItems & vbCrLf & _
               "Збігається: " & cntMatch & vbCrLf & _
               "Подано на списання (очікує проведення): " & cntPendingDes & vbCrLf & _
               "Інших розбіжностей: " & cntMismatch & vbCrLf & _
               "Розбіжностей по документах: " & docCount, vbInformation, "Звірка даних"
    End If
    Exit Sub

ErrHandler:
    If Not wbUnit Is Nothing Then
        On Error Resume Next
        wbUnit.Close SaveChanges:=False
        Set wbUnit = Nothing
        On Error GoTo 0
    End If
    Application.Calculation = xlCalculationAutomatic
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Помилка при звірці даних: " & Err.Description, vbCritical, "UnitReconciliation"
End Sub

' =====================================================================
'  Збереження звіту звірки в автономний .xlsx
' =====================================================================
Public Sub SaveReconciliationReport()
    Dim wbNew As Workbook
    Dim wsSrc As Worksheet, wsNew As Worksheet
    Dim shp As Shape
    Dim savePath As String, unitLabel As String
    Dim lastR As Long, r As Long, c As Long

    Set wsSrc = ThisWorkbook.Worksheets(REC_SHEET)
    unitLabel = UR_Clean(wsSrc.Range("B2").value)
    If Len(unitLabel) = 0 Then unitLabel = "Підрозділ"

    savePath = ThisWorkbook.Path & Application.PathSeparator & _
               CleanFileName("Звірка_" & unitLabel & "_" & Format$(Date, "yyyy-mm-dd") & ".xlsx")

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    wsSrc.Copy
    Set wbNew = ActiveWorkbook
    Set wsNew = wbNew.Worksheets(1)

    For Each shp In wsNew.Shapes
        shp.Delete
    Next shp

    lastR = wsNew.UsedRange.Row + wsNew.UsedRange.Rows.count - 1
    For r = 1 To lastR
        For c = 1 To 17
            If wsNew.Cells(r, c).HasFormula Then
                wsNew.Cells(r, c).value = wsNew.Cells(r, c).value
            End If
        Next c
    Next r

    wbNew.SaveAs fileName:=savePath, FileFormat:=xlOpenXMLWorkbook
    wbNew.Close SaveChanges:=False
    Set wbNew = Nothing

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Звіт звірки збережено:" & vbCrLf & savePath, vbInformation, "Збережено"
    Exit Sub

ErrHandler:
    If Not wbNew Is Nothing Then
        On Error Resume Next
        wbNew.Close SaveChanges:=False
        Set wbNew = Nothing
        On Error GoTo 0
    End If
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Помилка збереження звіту звірки: " & Err.Description, vbCritical, "SaveReconciliationReport"
End Sub

' =====================================================================
'  Двопрохідний розрахунок балансу та документів по підрозділу
' =====================================================================
Private Sub UR_CollectUnitBalance(ByVal data As Variant, ByVal colMap As Object, _
                                  ByVal targetUnit As String, ByVal useDates As Boolean, _
                                  ByVal dFrom As Date, ByVal dTo As Date, _
                                  ByRef dictStat As Object, ByRef dictDocs As Object, _
                                  ByRef dictMeta As Object)
    Dim nRows As Long, i As Long
    nRows = UBound(data, 1)

    Dim cFrom As Long, cTo As Long, cIn As Long, cOut As Long
    Dim cDocType As Long, cOp As Long, cDocDate As Long, cDocNum As Long
    Dim cCode As Long, cName As Long, cPrice As Long, cUnit As Long

    cFrom = colMap("Звідки")
    cTo = colMap("Куди")
    cIn = colMap("Надійшло")
    cOut = colMap("Вибуло")
    cDocType = colMap("Тип документа")
    cOp = colMap("Запасне поле2")
    cDocDate = colMap("Дата документа")
    cDocNum = colMap("№ документа")
    cCode = colMap("Код номенклатури")
    cName = colMap("Найменування")
    cPrice = colMap("Ціна")
    cUnit = colMap("Одиниця виміру")

    ' Прохід 1: внутрішні підрозділи (по всій базі)
    Dim dictInternal As Object
    Set dictInternal = CreateObject("Scripting.Dictionary")
    dictInternal.CompareMode = vbTextCompare

    Dim uFrom As String, uTo As String, vIn As Double, vOut As Double
    For i = 1 To nRows
        uFrom = UR_Clean(data(i, cFrom))
        uTo = UR_Clean(data(i, cTo))
        vOut = UR_SafeNum(data(i, cOut))
        If UR_IsSklad(uFrom) And vOut > 0 And Len(uTo) > 0 Then
            If Not UR_IsSklad(uTo) And Not UR_IsWriteOff(uTo) Then dictInternal(uTo) = True
        ElseIf UR_IsWriteOff(uTo) And vOut > 0 And Len(uFrom) > 0 Then
            If Not UR_IsSklad(uFrom) Then dictInternal(uFrom) = True
        End If
    Next i

    ' Прохід 2: події по цільовому підрозділу (Звідки / Куди, без категорії в ключі)
    Dim itemName As String, itemCode As String, itemUnit As String, docType As String, opType As String, docNum As String
    Dim itemPrice As Double, qty As Double, rowDate As Date
    Dim key As String, docKey As String, dirTag As String
    Dim isFromTarget As Boolean, isToTarget As Boolean

    For i = 1 To nRows
        itemName = UR_Clean(data(i, cName))
        If Len(itemName) = 0 Then GoTo NextRow

        If useDates Then
            If Not UR_TryDate(data(i, cDocDate), rowDate) Then GoTo NextRow
            If rowDate < dFrom Or rowDate > dTo Then GoTo NextRow
        Else
            If Not UR_TryDate(data(i, cDocDate), rowDate) Then rowDate = 0
        End If

        uFrom = UR_Clean(data(i, cFrom))
        uTo = UR_Clean(data(i, cTo))
        isFromTarget = (StrComp(uFrom, targetUnit, vbTextCompare) = 0)
        isToTarget = (StrComp(uTo, targetUnit, vbTextCompare) = 0)
        If Not isFromTarget And Not isToTarget Then GoTo NextRow

        vIn = UR_SafeNum(data(i, cIn))
        vOut = UR_SafeNum(data(i, cOut))
        docType = UR_Clean(data(i, cDocType))
        opType = LCase$(UR_Clean(data(i, cOp)))
        docNum = UR_Clean(data(i, cDocNum))
        itemCode = UR_Clean(data(i, cCode))
        itemUnit = UR_Clean(data(i, cUnit))
        itemPrice = UR_SafeNum(data(i, cPrice))

        ' Ключ БЕЗ категорії та примітки
        key = itemCode & REC_SEP & itemName & REC_SEP & CStr(itemPrice) & REC_SEP & itemUnit
        If Not dictMeta.exists(key) Then dictMeta.Add key, True

        dirTag = ""
        qty = 0#

        If UR_IsWriteOff(uTo) Then
            If isFromTarget And Not UR_IsSklad(uFrom) Then
                If vOut > 0 Then qty = vOut Else qty = vIn
                If qty > 0 Then
                    UR_AddStat dictStat, key, 2, qty
                    dirTag = "DES"
                End If
            End If

        ElseIf UR_IsSklad(uFrom) And Not UR_IsSklad(uTo) Then
            If isToTarget Then
                If vOut > 0 Then qty = vOut Else qty = vIn
                If qty > 0 Then
                    UR_AddStat dictStat, key, 0, qty
                    dirTag = "IN"
                End If
            End If

        ElseIf UR_IsSklad(uTo) And Not UR_IsSklad(uFrom) Then
            If isFromTarget And UR_IsReturnToSklad(uFrom, LCase$(docType), opType, dictInternal) Then
                If vIn > 0 Then qty = vIn Else qty = vOut
                If qty > 0 Then
                    UR_AddStat dictStat, key, 1, qty
                    dirTag = "RET"
                End If
            End If

        ElseIf Len(uFrom) > 0 And Len(uTo) > 0 And StrComp(uFrom, uTo, vbTextCompare) <> 0 Then
            If vOut > 0 Then qty = vOut Else qty = vIn
            If qty > 0 Then
                If isToTarget Then
                    UR_AddStat dictStat, key, 0, qty
                    dirTag = "IN"
                ElseIf isFromTarget Then
                    UR_AddStat dictStat, key, 1, qty
                    dirTag = "RET"
                End If
            End If
        End If

        If Len(dirTag) > 0 And qty > 0 Then
            docKey = UR_NormDocNo(docNum) & REC_SEP & itemName & REC_SEP & CStr(itemPrice) & REC_SEP & dirTag
            UR_AddDocEntry dictDocs, docKey, qty, docNum, rowDate, docType, itemName, itemPrice, dirTag
        End If

NextRow:
    Next i
End Sub

Private Sub UR_AddStat(ByRef dict As Object, ByVal key As String, ByVal idx As Long, ByVal qty As Double)
    Dim a As Variant
    If Not dict.exists(key) Then dict.Add key, Array(0#, 0#, 0#)
    a = dict(key)
    a(idx) = CDbl(a(idx)) + qty
    dict(key) = a
End Sub

Private Sub UR_AddDocEntry(ByRef dict As Object, ByVal docKey As String, ByVal qty As Double, _
                           ByVal docNum As String, ByVal rowDate As Date, ByVal docType As String, _
                           ByVal itemName As String, ByVal itemPrice As Double, ByVal dirTag As String)
    Dim a As Variant
    If Not dict.exists(docKey) Then
        dict.Add docKey, Array(0#, 0&, docNum, rowDate, docType, itemName, itemPrice, dirTag)
    End If
    a = dict(docKey)
    a(0) = CDbl(a(0)) + qty
    a(1) = CLng(a(1)) + 1
    dict(docKey) = a
End Sub

Private Sub UR_ReadLossJournal(ByVal wsLoss As Worksheet, ByRef dictLoss As Object)
    Dim lastR As Long, r As Long
    Dim nm As String, pr As Double, qty As Double, repDate As String, repNum As String, st As String
    Dim k As String, a As Variant, noteLine As String
    lastR = wsLoss.Cells(wsLoss.Rows.count, 3).End(xlUp).Row
    If lastR < 5 Then Exit Sub

    For r = 5 To lastR
        If InStr(1, UR_Clean(wsLoss.Cells(r, 1).value), "РАЗОМ", vbTextCompare) > 0 Then Exit For
        nm = UR_Clean(wsLoss.Cells(r, 3).value)
        qty = UR_SafeNum(wsLoss.Cells(r, 5).value)
        If Len(nm) > 0 And qty > 0 Then
            pr = UR_SafeNum(wsLoss.Cells(r, 6).value)
            repDate = UR_Clean(wsLoss.Cells(r, 8).value)
            repNum = UR_Clean(wsLoss.Cells(r, 9).value)
            st = UR_Clean(wsLoss.Cells(r, 10).value)
            noteLine = Trim$(repDate & " " & repNum)
            If Len(st) > 0 Then noteLine = noteLine & " [" & st & "]"
            noteLine = noteLine & " (" & qty & " од.)"

            k = nm & REC_SEP & CStr(pr)
            If Not dictLoss.exists(k) Then
                dictLoss.Add k, Array(qty, noteLine)
            Else
                a = dictLoss(k)
                a(0) = CDbl(a(0)) + qty
                a(1) = CStr(a(1)) & "; " & noteLine
                dictLoss(k) = a
            End If
        End If
    Next r
End Sub

Private Function UR_DetectUnitName(ByVal wbUnit As Workbook, ByVal unitData As Variant, _
                                   ByVal colMap As Object, ByVal wsRec As Worksheet) As String
    Dim dictU As Object, i As Long, u As String
    Set dictU = CreateObject("Scripting.Dictionary")
    dictU.CompareMode = vbTextCompare

    If Not IsEmpty(unitData) Then
        Dim cFrom As Long, cTo As Long, cOut As Long
        cFrom = colMap("Звідки")
        cTo = colMap("Куди")
        cOut = colMap("Вибуло")
        For i = 1 To UBound(unitData, 1)
            u = UR_Clean(unitData(i, cTo))
            If Len(u) > 0 And Not UR_IsSklad(u) And Not UR_IsWriteOff(u) And StrComp(u, "А4219", vbTextCompare) <> 0 Then
                dictU(u) = True
            End If
            u = UR_Clean(unitData(i, cFrom))
            If Len(u) > 0 And Not UR_IsSklad(u) And Not UR_IsWriteOff(u) And StrComp(u, "А4219", vbTextCompare) <> 0 Then
                If UR_SafeNum(unitData(i, cOut)) > 0 Then dictU(u) = True
            End If
        Next i
    End If

    If dictU.count = 0 Then
        On Error Resume Next
        Dim lo6 As ListObject, colU As Long, arr6 As Variant
        Set lo6 = wbUnit.Worksheets("Довідники").ListObjects("Таблиця6")
        If Not lo6 Is Nothing Then
            If Not lo6.DataBodyRange Is Nothing Then
                colU = lo6.ListColumns("Підрозділ").Index
                arr6 = lo6.DataBodyRange.Columns(colU).Value2
                For i = 1 To UBound(arr6, 1)
                    u = UR_Clean(arr6(i, 1))
                    If Len(u) > 0 And Not UR_IsSklad(u) And Not UR_IsWriteOff(u) Then dictU(u) = True
                Next i
            End If
        End If
        On Error GoTo 0
    End If

    If dictU.count = 1 Then
        Dim k As Variant
        For Each k In dictU.Keys
            UR_DetectUnitName = CStr(k)
            Exit Function
        Next k
    ElseIf dictU.count > 1 Then
        Dim arr() As Variant, idx As Long
        ReDim arr(1 To dictU.count, 1 To 1)
        idx = 0
        For Each k In dictU.Keys
            idx = idx + 1
            arr(idx, 1) = CStr(k)
        Next k
        Dim frm As UserForm1
        Set frm = New UserForm1
        frm.Caption = "Виберіть підрозділ для звірки"
        frm.ListData = arr
        frm.show
        If frm.ListBox1.ListIndex <> -1 Then
            UR_DetectUnitName = UR_Clean(frm.ListBox1.value)
        End If
        Unload frm
    Else
        UR_DetectUnitName = UR_Clean(wsRec.Range("B2").value)
        If Len(UR_DetectUnitName) = 0 Then
            UR_DetectUnitName = UR_Clean(InputBox("Введіть точну назву підрозділу для звірки:", "Підрозділ", ""))
        End If
    End If
End Function

Private Sub UR_WriteBalanceHeader(ByVal ws As Worksheet, ByVal hdrRow As Long)
    Dim headers As Variant
    headers = Array( _
        "№", "Найменування", "Код", "Од.", "Ціна", _
        "Служба: Отримано", "Служба: Повернено", "Служба: Знищено", "Служба: Залишок", _
        "Підр.: Отримано", "Підр.: Повернено", "Підр.: Знищено", "Підр.: Залишок", _
        "Різниця Залишку", "Різниця Знищеного", "Статус звірки", "Примітка / Рапорт втрат з роти")
    ws.Cells(hdrRow, 1).Resize(1, 17).value = headers
    With ws.Range(ws.Cells(hdrRow, 1), ws.Cells(hdrRow, 17))
        .Interior.Color = RGB(31, 78, 120)
        .Font.name = "Calibri"
        .Font.Size = 10
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .RowHeight = 30
    End With
End Sub

Private Sub UR_FormatBalanceRows(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByRef statusArr() As String)
    Dim r As Long, st As String, cStatus As Range
    With ws.Range(ws.Cells(firstRow, 1), ws.Cells(lastRow, 17))
        .Font.name = "Calibri"
        .Font.Size = 10
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(200, 200, 200)
    End With
    ws.Range(ws.Cells(firstRow, 5), ws.Cells(lastRow, 5)).NumberFormat = "#,##0.00"
    ws.Range(ws.Cells(firstRow, 6), ws.Cells(lastRow, 15)).NumberFormat = "General"

    For r = firstRow To lastRow
        st = statusArr(r - firstRow + 1)
        Set cStatus = ws.Cells(r, 16)
        If st = "Збігається" Then
            cStatus.Interior.Color = RGB(217, 234, 211)
            cStatus.Font.Color = RGB(39, 78, 19)
        ElseIf InStr(1, st, "списання", vbTextCompare) > 0 Or InStr(1, st, "втрат", vbTextCompare) > 0 Then
            cStatus.Interior.Color = RGB(255, 242, 204)
            cStatus.Font.Color = RGB(127, 96, 0)
            cStatus.Font.Bold = True
        ElseIf InStr(1, st, "Тільки", vbTextCompare) > 0 Then
            cStatus.Interior.Color = RGB(252, 229, 205)
            cStatus.Font.Color = RGB(153, 76, 0)
            cStatus.Font.Bold = True
        Else
            cStatus.Interior.Color = RGB(244, 204, 204)
            cStatus.Font.Color = RGB(153, 0, 0)
            cStatus.Font.Bold = True
        End If
    Next r
End Sub

Private Function UR_WriteDocMismatches(ByVal ws As Worksheet, ByVal startRow As Long, _
                                       ByVal dictSvcDocs As Object, ByVal dictUnitDocs As Object) As Long
    ws.Cells(startRow - 1, 1).value = "ДЕТАЛІЗАЦІЯ РОЗБІЖНОСТЕЙ ПО ДОКУМЕНТАХ"
    ws.Cells(startRow - 1, 1).Font.Bold = True
    ws.Cells(startRow - 1, 1).Font.Size = 11

    Dim hdr As Variant
    hdr = Array("№", "Статус документа", "№ документа", "Дата", "Тип документа", "Напрямок", _
                "Найменування", "Ціна", "К-сть Служба", "К-сть Підрозділ", "Різниця (Служба - Підр.)")
    ws.Cells(startRow, 1).Resize(1, 11).value = hdr
    With ws.Range(ws.Cells(startRow, 1), ws.Cells(startRow, 11))
        .Interior.Color = RGB(65, 113, 156)
        .Font.name = "Calibri"
        .Font.Size = 10
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .RowHeight = 24
    End With

    Dim dictAll As Object, k As Variant
    Set dictAll = CreateObject("Scripting.Dictionary")
    dictAll.CompareMode = vbTextCompare
    For Each k In dictSvcDocs.Keys: dictAll(CStr(k)) = True: Next k
    For Each k In dictUnitDocs.Keys: dictAll(CStr(k)) = True: Next k

    Dim maxRows As Long, cnt As Long
    maxRows = dictAll.count
    If maxRows = 0 Then Exit Function

    Dim out() As Variant
    ReDim out(1 To maxRows, 1 To 11)
    cnt = 0

    Dim sInfo As Variant, uInfo As Variant, refInfo As Variant
    Dim sQ As Double, uQ As Double, sC As Long, uC As Long
    Dim st As String, dirText As String

    For Each k In dictAll.Keys
        sQ = 0#: sC = 0
        uQ = 0#: uC = 0
        If dictSvcDocs.exists(CStr(k)) Then
            sInfo = dictSvcDocs(CStr(k))
            sQ = Round(CDbl(sInfo(0)), 6)
            sC = CLng(sInfo(1))
        End If
        If dictUnitDocs.exists(CStr(k)) Then
            uInfo = dictUnitDocs(CStr(k))
            uQ = Round(CDbl(uInfo(0)), 6)
            uC = CLng(uInfo(1))
        End If

        If sC = uC And Round(sQ - uQ, 6) = 0 Then GoTo NextDocKey

        If dictSvcDocs.exists(CStr(k)) Then refInfo = sInfo Else refInfo = uInfo

        Select Case CStr(refInfo(7))
            Case "IN": dirText = "Надходження в підр."
            Case "RET": dirText = "Повернення / Передача"
            Case "DES": dirText = "Списання / Знищення"
            Case Else: dirText = CStr(refInfo(7))
        End Select

        If uC = 0 Then
            If CStr(refInfo(7)) = "DES" Then
                st = "Списання є у Службі, немає у підрозділі"
            Else
                st = "Не імпортовано підрозділом"
            End If
        ElseIf sC = 0 Then
            If CStr(refInfo(7)) = "DES" Then
                st = "Списання в підрозділі (не проведено в Службі)"
            Else
                st = "Є у підрозділі, немає у Службі"
            End If
        ElseIf uC > sC Then
            st = "Можливий дубль у підрозділі (" & uC & " vs " & sC & ")"
        Else
            st = "Різна кількість або дубль"
        End If

        cnt = cnt + 1
        out(cnt, 1) = cnt
        out(cnt, 2) = st
        out(cnt, 3) = CStr(refInfo(2))
        If IsDate(refInfo(3)) And CDbl(refInfo(3)) > 0 Then out(cnt, 4) = CDate(refInfo(3)) Else out(cnt, 4) = ""
        out(cnt, 5) = CStr(refInfo(4))
        out(cnt, 6) = dirText
        out(cnt, 7) = CStr(refInfo(5))
        out(cnt, 8) = CDbl(refInfo(6))
        out(cnt, 9) = sQ
        out(cnt, 10) = uQ
        out(cnt, 11) = Round(sQ - uQ, 6)

NextDocKey:
    Next k

    If cnt > 0 Then
        Dim finalArr() As Variant, r As Long, c As Long
        ReDim finalArr(1 To cnt, 1 To 11)
        For r = 1 To cnt
            For c = 1 To 11
                finalArr(r, c) = out(r, c)
            Next c
        Next r
        ws.Cells(startRow + 1, 1).Resize(cnt, 11).value = finalArr
        ws.Range(ws.Cells(startRow + 1, 4), ws.Cells(startRow + cnt, 4)).NumberFormat = "dd.mm.yyyy"
        ws.Range(ws.Cells(startRow + 1, 8), ws.Cells(startRow + cnt, 8)).NumberFormat = "#,##0.00"
        With ws.Range(ws.Cells(startRow + 1, 1), ws.Cells(startRow + cnt, 11))
            .Font.name = "Calibri"
            .Font.Size = 10
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(200, 200, 200)
        End With
    Else
        ws.Cells(startRow + 1, 2).value = "Розбіжностей по документах не виявлено."
        ws.Cells(startRow + 1, 2).Font.Italic = True
    End If

    UR_WriteDocMismatches = cnt
End Function

Private Function UR_GetColMap(ByVal tb As ListObject) As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    d("Звідки") = tb.ListColumns("Звідки").Index
    d("Куди") = tb.ListColumns("Куди").Index
    d("Надійшло") = tb.ListColumns("Надійшло").Index
    d("Вибуло") = tb.ListColumns("Вибуло").Index
    d("Тип документа") = tb.ListColumns("Тип документа").Index
    d("Запасне поле2") = tb.ListColumns("Запасне поле2").Index
    d("Дата документа") = tb.ListColumns("Дата документа").Index
    d("№ документа") = tb.ListColumns("№ документа").Index
    d("Код номенклатури") = tb.ListColumns("Код номенклатури").Index
    d("Найменування") = tb.ListColumns("Найменування").Index
    d("Ціна") = tb.ListColumns("Ціна").Index
    d("Одиниця виміру") = tb.ListColumns("Одиниця виміру").Index
    Set UR_GetColMap = d
End Function

Private Function UR_IsSklad(ByVal u As String) As Boolean
    UR_IsSklad = (Left$(LCase$(Trim$(u)), 5) = "склад")
End Function

Private Function UR_IsWriteOff(ByVal u As String) As Boolean
    Dim t As String
    t = LCase$(Trim$(u))
    UR_IsWriteOff = (Len(t) = 0 Or InStr(1, t, "списан", vbTextCompare) > 0 Or InStr(1, t, "знищен", vbTextCompare) > 0)
End Function

Private Function UR_IsReturnToSklad(ByVal uFrom As String, ByVal docType As String, ByVal opType As String, ByVal dictInternal As Object) As Boolean
    If Len(uFrom) = 0 Then Exit Function
    If UR_IsSklad(uFrom) Then Exit Function
    If StrComp(uFrom, "А4219", vbTextCompare) = 0 Then Exit Function
    If InStr(1, docType, "акт приймання-передач", vbTextCompare) > 0 Then Exit Function
    If dictInternal.exists(uFrom) Or opType = "внутрішнє переміщення" Then
        UR_IsReturnToSklad = True
    End If
End Function

Private Function UR_NormDocNo(ByVal s As String) As String
    UR_NormDocNo = LCase$(UR_Clean(s))
End Function

Private Function UR_Clean(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    s = Trim$(Replace(CStr(v), ChrW(160), " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    UR_Clean = s
End Function

Private Function UR_SafeNum(ByVal v As Variant) As Double
    Dim s As String, decSep As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
            UR_SafeNum = CDbl(v)
            Exit Function
    End Select
    s = Trim$(Replace(Replace(CStr(v), ChrW(160), ""), " ", ""))
    If Len(s) = 0 Then Exit Function
    decSep = Application.DecimalSeparator
    s = Replace(Replace(s, ".", decSep), ",", decSep)
    If IsNumeric(s) Then UR_SafeNum = CDbl(s)
End Function

Private Function UR_TryDate(ByVal v As Variant, ByRef d As Date) As Boolean
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsDate(v) Then
        d = CDate(v)
        UR_TryDate = True
        Exit Function
    End If
    Dim s As String
    s = UR_Clean(v)
    If Len(s) > 0 And IsDate(s) Then
        d = CDate(s)
        UR_TryDate = True
    End If
End Function
