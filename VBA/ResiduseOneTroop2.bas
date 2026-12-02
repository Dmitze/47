Attribute VB_Name = "ResiduseOneTroop2"
Option Explicit

Private Const RES_SEP As String = "||"

Public Sub UpdateResiduseDetailed2()

    Dim wb As Workbook
    Dim wsData As Worksheet
    Dim tbAllData As ListObject
    Dim frm As UserForm1
    Dim dictUnits As Object
    Dim unitArray() As Variant
    Dim data As Variant
    Dim unitKey As Variant
    Dim selectedUnit As String
    Dim buildAllUnits As Boolean
    Dim answer As VbMsgBoxResult
    Dim startDate As Date
    Dim endDate As Date
    Dim i As Long, nRows As Long
    Dim colFrom As Long, colTo As Long
    Dim uFrom As String, uTo As String

    Set wb = ThisWorkbook
    Set wsData = wb.Worksheets("База")
    Set tbAllData = wsData.ListObjects("AllData")

    If tbAllData.DataBodyRange Is Nothing Then
        MsgBox "У таблиці AllData немає даних.", vbExclamation, "Довідка по підрозділу 2.0"
        Exit Sub
    End If

    Set dictUnits = CreateObject("Scripting.Dictionary")
    dictUnits.CompareMode = vbTextCompare

    colFrom = tbAllData.ListColumns("Звідки").Index
    colTo = tbAllData.ListColumns("Куди").Index
    data = tbAllData.DataBodyRange.Value2
    nRows = UBound(data, 1)

    For i = 1 To nRows
        uFrom = ResClean(data(i, colFrom))
        uTo = ResClean(data(i, colTo))
        If Not ResIsWriteOff(uFrom) Then
            If Not dictUnits.exists(uFrom) Then dictUnits.Add uFrom, Nothing
        End If
        If Not ResIsWriteOff(uTo) Then
            If Not dictUnits.exists(uTo) Then dictUnits.Add uTo, Nothing
        End If
    Next i

    If dictUnits.count = 0 Then
        MsgBox "У базі не знайдено підрозділів.", vbExclamation, "Довідка по підрозділу 2.0"
        Exit Sub
    End If

    ReDim unitArray(1 To dictUnits.count, 1 To 1)
    i = 1
    For Each unitKey In dictUnits.Keys
        unitArray(i, 1) = unitKey
        i = i + 1
    Next unitKey

    Set frm = New UserForm1
    frm.Caption = "Виберіть підрозділ"
    frm.ListData = unitArray
    frm.show

    If frm.ListBox1.ListIndex <> -1 Then
        selectedUnit = ResClean(frm.ListBox1.value)
        buildAllUnits = False
        Unload frm
    Else
        Unload frm
        answer = MsgBox( _
            "Підрозділ не вибрано." & vbCrLf & vbCrLf & _
            "Сформувати довідку за ВСІМА підрозділами?" & vbCrLf & vbCrLf & _
            "Так — сформувати за всіма підрозділами." & vbCrLf & _
            "Ні — закрити без формування.", _
            vbYesNo + vbQuestion, "Формування довідки")

        If answer = vbNo Then Exit Sub
        buildAllUnits = True
        selectedUnit = vbNullString
    End If

    If Not AskResidusePeriod(startDate, endDate) Then Exit Sub

    BuildResiduseDetailedReport selectedUnit, startDate, endDate, buildAllUnits

    If buildAllUnits Then
        MsgBox "Довідку сформовано за всіма підрозділами.", vbInformation
    Else
        MsgBox "Довідку сформовано за підрозділом: " & selectedUnit, vbInformation
    End If

End Sub

Public Sub BuildResiduseDetailedReport( _
    ByVal selectedUnit As String, _
    ByVal startDate As Date, _
    ByVal endDate As Date, _
    ByVal buildAllUnits As Boolean)

    Dim wb As Workbook
    Dim wsData As Worksheet
    Dim wsOut As Worksheet
    Dim tbAllData As ListObject

    Dim dict As Object
    Dim dictMeta As Object
    Dim dictDocs As Object
    Dim dictInternal As Object

    Dim data As Variant
    Dim dataCount As Long, i As Long, k As Long
    Dim counter As Long, nOut As Long

    Dim colDocDate As Long, colFrom As Long, colTo As Long, colOp As Long
    Dim colIn As Long, colOut As Long, colName As Long, colCode As Long
    Dim colUnit As Long, colPrice As Long, colNote As Long
    Dim colDocType As Long, colDocNum As Long
    Dim colMvoFrom As Long, colMvoTo As Long, colCatFrom As Long, colCatTo As Long

    Dim rowDate As Date
    Dim fromVal As String, toVal As String, docType As String, docNum As String, opType As String
    Dim mvoFrom As String, mvoTo As String
    Dim catFrom As String, catTo As String, catUse As String
    Dim itemName As String, itemCode As String, itemUnit As String, itemNote As String
    Dim itemPrice As Double
    Dim qIn As Double, qOut As Double, qty As Double
    Dim a As Variant, meta As Variant, parts() As String
    Dim allKeys As Variant
    Dim out() As Variant
    Dim qStart As Double, pIn As Double, pOut As Double, pRet As Double, pDes As Double
    Dim endBalance As Double
    Dim docsStr As String
    Dim oldCalc As XlCalculation
    Dim pct As Single

    If endDate < startDate Then
        Err.Raise vbObjectError + 701, "BuildResiduseDetailedReport", _
                  "Дата кінця періоду не може бути меншою за дату початку."
    End If

    Set wb = ThisWorkbook
    Set wsData = wb.Worksheets("База")
    Set wsOut = wb.Worksheets("Довідка по підрозділу 2.0")
    Set tbAllData = wsData.ListObjects("AllData")

    If tbAllData.DataBodyRange Is Nothing Then Exit Sub

    selectedUnit = ResClean(selectedUnit)
    oldCalc = Application.Calculation

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare
    Set dictMeta = CreateObject("Scripting.Dictionary")
    dictMeta.CompareMode = vbTextCompare
    Set dictDocs = CreateObject("Scripting.Dictionary")
    dictDocs.CompareMode = vbTextCompare

    With tbAllData
        colDocDate = .ListColumns("Дата документа").Index
        colFrom = .ListColumns("Звідки").Index
        colTo = .ListColumns("Куди").Index
        colOp = .ListColumns("Запасне поле2").Index
        colIn = .ListColumns("Надійшло").Index
        colOut = .ListColumns("Вибуло").Index
        colName = .ListColumns("Найменування").Index
        colCode = .ListColumns("Код номенклатури").Index
        colUnit = .ListColumns("Одиниця виміру").Index
        colPrice = .ListColumns("Ціна").Index
        colNote = .ListColumns("Примітка").Index
        colDocType = .ListColumns("Тип документа").Index
        colDocNum = .ListColumns("№ документа").Index
        colMvoFrom = .ListColumns("МВО звідки").Index
        colMvoTo = .ListColumns("МВО куди").Index
        colCatFrom = .ListColumns("Категорія").Index
        colCatTo = .ListColumns("Запасне поле3").Index
    End With

    data = tbAllData.DataBodyRange.Value2
    dataCount = UBound(data, 1)

    ' Прохід 1: словник внутрішніх підрозділів (по всій базі, незалежно від періоду)
    Set dictInternal = CreateObject("Scripting.Dictionary")
    dictInternal.CompareMode = vbTextCompare

    For i = 1 To dataCount
        fromVal = ResClean(data(i, colFrom))
        toVal = ResClean(data(i, colTo))
        qOut = ResSafeNum(data(i, colOut))

        If ResIsSklad(fromVal) And qOut > 0 And Len(toVal) > 0 Then
            If Not ResIsSklad(toVal) And Not ResIsWriteOff(toVal) Then
                dictInternal(toVal) = True
            End If
        ElseIf ResIsWriteOff(toVal) And qOut > 0 And Len(fromVal) > 0 Then
            If Not ResIsSklad(fromVal) Then
                dictInternal(fromVal) = True
            End If
        End If
    Next i

    If wsOut.AutoFilterMode Then wsOut.AutoFilterMode = False
    wsOut.Range("B8:Q" & wsOut.Rows.count).ClearContents

    With wsOut
        .Cells(7, 2).value = "№"
        .Cells(7, 3).value = "Підрозділ"
        .Cells(7, 4).value = "МВО"
        .Cells(7, 5).value = "Найменування"
        .Cells(7, 6).value = "Ціна"
        .Cells(7, 7).value = "Надійшло"
        .Cells(7, 8).value = "Вибуло"
        .Cells(7, 9).value = "Залишок"
        .Cells(7, 10).value = "Примітка"
        .Cells(7, 11).value = "Категорія"
        .Cells(7, 12).value = "Одиниця виміру"
        .Cells(7, 13).value = "Код номенклатури"
        .Cells(7, 14).value = "Залишок на початок"
        .Cells(7, 15).value = "Повернено (службова)"
        .Cells(7, 16).value = "Знищено (службова)"
        .Cells(7, 17).value = "Документи (службова)"
        .Columns("N:Q").Hidden = True
    End With

    On Error Resume Next
    If buildAllUnits Then
        wsOut.Range("selectedUnit").value = "Всі підрозділи"
    Else
        wsOut.Range("selectedUnit").value = selectedUnit
    End If
    On Error GoTo ErrHandler

    ' Прохід 2: єдина подійно-балансова логіка (Common.gs / Config.gs)
    For i = 1 To dataCount
        If Not ResTryDate(data(i, colDocDate), rowDate) Then GoTo NextRow
        If rowDate > endDate Then GoTo NextRow

        itemName = ResClean(data(i, colName))
        If Len(itemName) = 0 Then GoTo NextRow

        fromVal = ResClean(data(i, colFrom))
        toVal = ResClean(data(i, colTo))
        opType = LCase$(ResClean(data(i, colOp)))
        qIn = ResSafeNum(data(i, colIn))
        qOut = ResSafeNum(data(i, colOut))

        itemCode = ResClean(data(i, colCode))
        itemUnit = ResClean(data(i, colUnit))
        itemPrice = ResSafeNum(data(i, colPrice))
        itemNote = ResClean(data(i, colNote))
        catFrom = ResClean(data(i, colCatFrom))
        catTo = ResClean(data(i, colCatTo))
        mvoFrom = ResClean(data(i, colMvoFrom))
        mvoTo = ResClean(data(i, colMvoTo))
        docType = ResClean(data(i, colDocType))
        docNum = ResClean(data(i, colDocNum))

        If Len(catTo) > 0 Then catUse = catTo Else catUse = catFrom

        If ResIsWriteOff(toVal) Then
            ' Статус "Знищено": списується з підрозділу, на Склад НЕ впливає
            If qOut > 0 Then qty = qOut Else qty = qIn
            If qty > 0 And Len(fromVal) > 0 And Not ResIsSklad(fromVal) Then
                If buildAllUnits Or StrComp(fromVal, selectedUnit, vbTextCompare) = 0 Then
                    ResAccumulate dict, dictMeta, dictDocs, _
                        fromVal, mvoFrom, itemCode, itemName, itemPrice, itemUnit, _
                        catFrom, itemNote, rowDate, startDate, _
                        0#, qty, 0#, qty, _
                        ResDocEntry(3, docType, docNum, rowDate, itemNote), False
                End If
            End If

        ElseIf ResIsSklad(fromVal) And Not ResIsSklad(toVal) Then
            ' Статус "Видано": зі Складу на Підрозділ
            If qOut > 0 Then qty = qOut Else qty = qIn
            If qty > 0 Then
                If Len(toVal) > 0 And Not ResIsWriteOff(toVal) Then
                    If buildAllUnits Or StrComp(toVal, selectedUnit, vbTextCompare) = 0 Then
                        ResAccumulate dict, dictMeta, dictDocs, _
                            toVal, mvoTo, itemCode, itemName, itemPrice, itemUnit, _
                            catUse, itemNote, rowDate, startDate, _
                            qty, 0#, 0#, 0#, _
                            ResDocEntry(1, docType, docNum, rowDate, itemNote), True
                    End If
                End If

                If buildAllUnits Or StrComp(fromVal, selectedUnit, vbTextCompare) = 0 Then
                    ResAccumulate dict, dictMeta, dictDocs, _
                        fromVal, mvoFrom, itemCode, itemName, itemPrice, itemUnit, _
                        catFrom, itemNote, rowDate, startDate, _
                        0#, qty, 0#, 0#, _
                        ResDocEntry(2, docType, docNum, rowDate, itemNote), False
                End If
            End If

        ElseIf ResIsSklad(toVal) And Not ResIsSklad(fromVal) Then
            ' Статус "Повернено" або "Отримано" на Склад
            If qIn > 0 Then qty = qIn Else qty = qOut
            If qty > 0 Then
                If buildAllUnits Or StrComp(toVal, selectedUnit, vbTextCompare) = 0 Then
                    ResAccumulate dict, dictMeta, dictDocs, _
                        toVal, mvoTo, itemCode, itemName, itemPrice, itemUnit, _
                        catUse, itemNote, rowDate, startDate, _
                        qty, 0#, 0#, 0#, _
                        ResDocEntry(1, docType, docNum, rowDate, itemNote), True
                End If

                If ResIsReturnToSklad(fromVal, LCase$(docType), opType, dictInternal) Then
                    If buildAllUnits Or StrComp(fromVal, selectedUnit, vbTextCompare) = 0 Then
                        ResAccumulate dict, dictMeta, dictDocs, _
                            fromVal, mvoFrom, itemCode, itemName, itemPrice, itemUnit, _
                            catFrom, itemNote, rowDate, startDate, _
                            0#, qty, qty, 0#, _
                            ResDocEntry(2, docType, docNum, rowDate, itemNote), False
                    End If
                End If
            End If

        ElseIf Len(fromVal) > 0 And Len(toVal) > 0 And StrComp(fromVal, toVal, vbTextCompare) <> 0 Then
            ' Пряма передача між двома підрозділами (Склад не змінюється)
            If qOut > 0 Then qty = qOut Else qty = qIn
            If qty > 0 Then
                If Not ResIsWriteOff(toVal) Then
                    If buildAllUnits Or StrComp(toVal, selectedUnit, vbTextCompare) = 0 Then
                        ResAccumulate dict, dictMeta, dictDocs, _
                            toVal, mvoTo, itemCode, itemName, itemPrice, itemUnit, _
                            catUse, itemNote, rowDate, startDate, _
                            qty, 0#, 0#, 0#, _
                            ResDocEntry(1, docType, docNum, rowDate, itemNote), True
                    End If
                End If
                If Not ResIsWriteOff(fromVal) Then
                    If buildAllUnits Or StrComp(fromVal, selectedUnit, vbTextCompare) = 0 Then
                        ResAccumulate dict, dictMeta, dictDocs, _
                            fromVal, mvoFrom, itemCode, itemName, itemPrice, itemUnit, _
                            catFrom, itemNote, rowDate, startDate, _
                            0#, qty, 0#, 0#, _
                            ResDocEntry(2, docType, docNum, rowDate, itemNote), False
                    End If
                End If
            End If
        End If

NextRow:
        If i Mod 500 = 0 Then
            pct = CSng(i / dataCount * 90)
            Call ProgressBar.Progress(pct)
        End If
    Next i

    nOut = dict.count
    counter = 0
    If nOut > 0 Then
        ReDim out(1 To nOut, 1 To 16)
        allKeys = dict.Keys

        For k = 0 To nOut - 1
            parts = Split(allKeys(k), RES_SEP)
            a = dict(allKeys(k))
            qStart = Round(CDbl(a(0)), 6)
            pIn = Round(CDbl(a(1)), 6)
            pOut = Round(CDbl(a(2)), 6)
            pRet = Round(CDbl(a(3)), 6)
            pDes = Round(CDbl(a(4)), 6)
            endBalance = Round(qStart + pIn - pOut, 6)

            ' Для підрозділів відсікаємо від'ємний залишок до 0 (як у Common.gs)
            If Not ResIsSklad(parts(0)) And endBalance < 0 Then endBalance = 0

            If (endBalance <> 0) Or (pIn <> 0) Or (pOut <> 0) Then
                counter = counter + 1
                meta = dictMeta(allKeys(k))
                docsStr = vbNullString
                If dictDocs.exists(allKeys(k)) Then docsStr = dictDocs(allKeys(k))

                out(counter, 1) = counter                     ' B: №
                out(counter, 2) = parts(0)                    ' C: Підрозділ
                out(counter, 3) = meta(2)                     ' D: МВО
                out(counter, 4) = parts(2)                    ' E: Найменування
                out(counter, 5) = ResSafeNum(parts(3))        ' F: Ціна
                out(counter, 6) = pIn                         ' G: Надійшло
                out(counter, 7) = pOut                        ' H: Вибуло
                out(counter, 8) = endBalance                  ' I: Залишок
                out(counter, 9) = meta(1)                     ' J: Примітка
                out(counter, 10) = meta(0)                    ' K: Категорія
                out(counter, 11) = parts(4)                   ' L: Одиниця виміру
                out(counter, 12) = parts(1)                   ' M: Код номенклатури
                out(counter, 13) = qStart                     ' N: Залишок на початок
                out(counter, 14) = pRet                       ' O: Повернено
                out(counter, 15) = pDes                       ' P: Знищено
                out(counter, 16) = docsStr                    ' Q: Документи (формат ¦ / §)
            End If
        Next k

        If counter > 0 Then
            wsOut.Range("B8").Resize(counter, 16).value = out
        End If
    End If

    If counter > 0 Then
        wsOut.Range("B7:N" & (7 + counter)).AutoFilter
    Else
        wsOut.Range("B7:N7").AutoFilter
    End If

    pct = 100
    Call ProgressBar.Progress(pct)

CleanExit:
    Application.Calculation = oldCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    Application.Calculation = oldCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Помилка " & Err.Number & ": " & Err.Description, vbCritical, "BuildResiduseDetailedReport"
End Sub

Private Sub ResAccumulate( _
    ByRef dict As Object, ByRef dictMeta As Object, ByRef dictDocs As Object, _
    ByVal unitName As String, ByVal mvoName As String, _
    ByVal itemCode As String, ByVal itemName As String, _
    ByVal itemPrice As Double, ByVal itemUnit As String, _
    ByVal catVal As String, ByVal noteVal As String, _
    ByVal rowDate As Date, ByVal startDate As Date, _
    ByVal dIn As Double, ByVal dOut As Double, _
    ByVal dRet As Double, ByVal dDes As Double, _
    ByVal docEntry As String, ByVal isIncoming As Boolean)

    Dim key As String
    Dim a As Variant
    Dim curMeta As Variant

    ' Ключ БЕЗ категорії та примітки -> +29 і -29 зводяться в один рядок
    key = unitName & RES_SEP & itemCode & RES_SEP & itemName & RES_SEP & CStr(itemPrice) & RES_SEP & itemUnit

    If Not dict.exists(key) Then
        dict.Add key, Array(0#, 0#, 0#, 0#, 0#)
        dictMeta.Add key, Array(catVal, noteVal, mvoName)
    ElseIf isIncoming Then
        curMeta = dictMeta(key)
        If Len(catVal) > 0 Then curMeta(0) = catVal
        If Len(noteVal) > 0 Then curMeta(1) = noteVal
        If Len(mvoName) > 0 Then curMeta(2) = mvoName
        dictMeta(key) = curMeta
    End If

    a = dict(key)
    If rowDate < startDate Then
        a(0) = CDbl(a(0)) + dIn - dOut
    Else
        a(1) = CDbl(a(1)) + dIn
        a(2) = CDbl(a(2)) + dOut
        a(3) = CDbl(a(3)) + dRet
        a(4) = CDbl(a(4)) + dDes
        If Len(docEntry) > 0 Then
            If Not dictDocs.exists(key) Then
                dictDocs.Add key, docEntry
            Else
                dictDocs(key) = dictDocs(key) & docEntry
            End If
        End If
    End If
    dict(key) = a
End Sub

Public Sub SaveResiduseOneUnit2()
    ThisWorkbook.Sheets("Довідка по підрозділу 2.0").Copy

    Dim wbNew As Workbook
    Dim shp As Shape
    Dim fileName As String

    Set wbNew = ActiveWorkbook
    For Each shp In wbNew.Worksheets(1).Shapes
        shp.Delete
    Next shp

    fileName = ", залишки МЦ станом на " & Date
    wbNew.Worksheets(1).Range("A3").value = fileName

    Application.DisplayAlerts = False
    wbNew.SaveAs _
        fileName:=ThisWorkbook.Path & Application.PathSeparator & _
                  CleanFileName(wbNew.Worksheets(1).Range("selectedUnit").value & _
                  fileName & ".xlsx"), _
        FileFormat:=xlOpenXMLWorkbook
    Application.DisplayAlerts = True

    MsgBox "Файл із залишками збережено в папці з книгою.", vbInformation, ThisWorkbook.Path
End Sub

Private Function ResIsSklad(ByVal u As String) As Boolean
    ResIsSklad = (Left$(LCase$(Trim$(u)), 5) = "склад")
End Function

Private Function ResIsWriteOff(ByVal u As String) As Boolean
    Dim t As String
    t = LCase$(Trim$(u))
    ResIsWriteOff = (Len(t) = 0 Or InStr(1, t, "списан", vbTextCompare) > 0 Or InStr(1, t, "знищен", vbTextCompare) > 0)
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

Private Function ResClean(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    s = Trim$(Replace(CStr(v), ChrW(160), " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    ResClean = s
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

Private Function ResTryDate(ByVal v As Variant, ByRef d As Date) As Boolean
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        d = CDate(v)
        ResTryDate = True
    ElseIf IsNumeric(v) Then
        If CDbl(v) > 0 And CDbl(v) < 2958466 Then
            d = CDate(CDbl(v))
            ResTryDate = True
        End If
    ElseIf IsDate(v) Then
        d = CDate(v)
        ResTryDate = True
    End If
End Function

Private Function ResSerialText(ByVal s As String) As String
    Dim i As Long, ch As Long, cnt As Long
    Dim hasDigit As Boolean

    s = Trim$(s)
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        ch = AscW(Mid$(s, i, 1))
        If ch < 0 Then ch = ch + 65536
        If ch >= 48 And ch <= 57 Then
            hasDigit = True
            cnt = cnt + 1
        ElseIf (ch >= 65 And ch <= 90) Or (ch >= 97 And ch <= 122) Or (ch >= 1024 And ch <= 1279) Then
            cnt = cnt + 1
        End If
    Next i
    If hasDigit And cnt >= 4 And cnt <= 30 And Len(s) <= 40 Then ResSerialText = s
End Function

Private Function ResDocEntry(ByVal st As Long, ByVal docType As String, ByVal docNum As String, _
                             ByVal rowDate As Date, ByVal itemNote As String) As String
    Dim serial As String
    If st = 3 Then serial = ResSerialText(itemNote)
    ResDocEntry = CStr(st) & ChrW(166) & Trim$(docType) & ChrW(166) & Trim$(docNum) & ChrW(166) & _
                  CStr(CLng(rowDate)) & ChrW(166) & serial & ChrW(167)
End Function

Private Function AskResidusePeriod(ByRef startDate As Date, ByRef endDate As Date) As Boolean
    Dim wsAddOne As Worksheet
    Dim defaultFrom As Variant, defaultTo As Variant, v As Variant

    On Error Resume Next
    Set wsAddOne = ThisWorkbook.Worksheets("Додаток 1")
    If Not wsAddOne Is Nothing Then
        defaultFrom = wsAddOne.Range("AddOnePeriodFrom").value
        defaultTo = wsAddOne.Range("AddOnePeriodTo").value
    End If
    On Error GoTo 0

    If Not IsDate(defaultFrom) Then defaultFrom = DateSerial(Year(Date), 1, 1)
    If Not IsDate(defaultTo) Then defaultTo = Date

    v = Application.InputBox("Введіть дату початку періоду у форматі дд.мм.рррр", "Дата З", _
                             Format$(CDate(defaultFrom), "dd.mm.yyyy"), Type:=2)
    If VarType(v) = vbBoolean And v = False Then Exit Function
    If Not IsDate(v) Then
        MsgBox "Некоректна дата початку періоду.", vbExclamation
        Exit Function
    End If
    startDate = CDate(v)

    v = Application.InputBox("Введіть дату кінця періоду у форматі дд.мм.рррр", "Дата ПО", _
                             Format$(CDate(defaultTo), "dd.mm.yyyy"), Type:=2)
    If VarType(v) = vbBoolean And v = False Then Exit Function
    If Not IsDate(v) Then
        MsgBox "Некоректна дата кінця періоду.", vbExclamation
        Exit Function
    End If
    endDate = CDate(v)

    If endDate < startDate Then
        MsgBox "Дата кінця періоду не може бути раніше дати початку.", vbExclamation
        Exit Function
    End If
    AskResidusePeriod = True
End Function

