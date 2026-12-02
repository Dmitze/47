Attribute VB_Name = "Invoice440_25"
Option Explicit

Sub addPosInv440_25()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Накладна440_25")

    Dim tbInv440_25 As ListObject
    Set tbInv440_25 = ws.ListObjects("tbInv440_25")

    ' Перевірка заповнення підрозділів у шапці
    If IsError(ws.Range("FromUnitInv440_25").value) Then
        MsgBox "Схоже ви не заповнили довідник і/або не вибрали хто буде передавати (здавати, видавати) майно." _
            & vbNewLine & vbNewLine & "Заповніть довідник і виберіть, хто буде ПЕРЕДАВАТИ майно.", _
            vbCritical, "Заповніть довідник, виберіть хто буде передавати"
        ws.Range("MRPInv440_25").Activate
        Exit Sub
    End If

    If IsError(ws.Range("toUnitInv440_25").value) Then
        MsgBox "Схоже ви не заповнили довідник і/або не вибрали хто буде отримувати (приймати) майно." _
            & vbNewLine & vbNewLine & "Заповніть довідник і виберіть, хто буде ОТРИМУВАТИ майно.", _
            vbCritical, "Заповніть довідник, виберіть отримувачів"
        ws.Range("MRPToInv440_25").Activate
        Exit Sub
    End If

    ' Визначаємо підрозділ-джерело залежно від виду операції у C13
    Dim FromUnit As String, serviceName As String, opVal As String, searchUnit As String
    FromUnit = Trim$(Replace(CStr(ws.Range("FromUnitInv440_25").value), ChrW(160), " "))
    opVal = LCase$(Trim$(Replace(CStr(ws.Range("C13").value), ChrW(160), " ")))

    On Error Resume Next
    serviceName = Trim$(Replace(CStr(ws.Range("ServiceInv440_25").value), ChrW(160), " "))
    On Error GoTo 0

    If opVal = "внутрішнє переміщення" Or _
       (Len(serviceName) > 0 And StrComp(FromUnit, serviceName, vbTextCompare) = 0) Or _
       Left$(LCase$(FromUnit), 5) = "склад" Then
        searchUnit = "Склад"
    Else
        searchUnit = FromUnit
    End If

    Dim lastResRow As Long
    lastResRow = wsResiduse2.Cells(wsResiduse2.Rows.count, "N").End(xlUp).Row
    If lastResRow < 3 Then
        MsgBox "У таблиці залишків немає даних. Оновіть залишки!", vbExclamation, "Немає даних"
        Exit Sub
    End If

    Dim resData As Variant
    resData = wsResiduse2.Range("A3:N" & lastResRow).Value2

    Dim dictPoolRow As Object
    Set dictPoolRow = CreateObject("Scripting.Dictionary")
    dictPoolRow.CompareMode = vbTextCompare

    Dim r As Long, poolCount As Long
    Dim rowUnit As String, goodsStr As String, qtyVal As Double
    Dim isSearchSklad As Boolean
    isSearchSklad = (Left$(LCase$(searchUnit), 5) = "склад")

    For r = 1 To UBound(resData, 1)
        rowUnit = Trim$(Replace(CStr(resData(r, 12)), ChrW(160), " "))
        goodsStr = Trim$(CStr(resData(r, 14)))
        qtyVal = 0
        If IsNumeric(resData(r, 4)) Then qtyVal = CDbl(resData(r, 4))

        If qtyVal > 0 And Len(goodsStr) > 0 Then
            If (isSearchSklad And Left$(LCase$(rowUnit), 5) = "склад") Or _
               (StrComp(rowUnit, searchUnit, vbTextCompare) = 0) Then
                If Not dictPoolRow.exists(goodsStr) Then
                    dictPoolRow.Add goodsStr, r + 2
                End If
            End If
        End If
    Next r

    poolCount = dictPoolRow.count
    If poolCount = 0 Then
        MsgBox "У підрозділі '" & searchUnit & "' немає майна в наявності (залишок = 0).", _
               vbExclamation, "Немає майна в наявності"
        Exit Sub
    End If

    Dim poolList() As Variant
    ReDim poolList(1 To poolCount, 1 To 1)
    Dim kKey As Variant, idx As Long
    idx = 1
    For Each kKey In dictPoolRow.keys
        poolList(idx, 1) = CStr(kKey)
        idx = idx + 1
    Next kKey

    Dim NameOfThings As String
    Dim AddNext As VbMsgBoxResult
    Dim resRow As Long

    Do
        AddNext = vbNo

        Dim frm As UserForm1
        Set frm = UserForms.Add(UserForm1.name)
        frm.Caption = "Виберіть майно (" & searchUnit & ")"
        frm.ListData = poolList
        frm.show

        NameOfThings = ""
        On Error Resume Next
        NameOfThings = Trim$(CStr(frm.TextBox1.value))
        Unload frm
        On Error GoTo 0

        If Len(NameOfThings) = 0 Or NameOfThings = "Введіть, що ви хочете знайти" Then Exit Do

        If Not dictPoolRow.exists(NameOfThings) Then
            MsgBox "У підрозділі '" & searchUnit & "' такого майна немає (або його залишок дорівнює 0)!" & vbCrLf & _
                   "Оберіть позицію зі списку.", vbExclamation, "Майно відсутнє"
            AddNext = vbYes
            GoTo ContinueLoop
        End If

        resRow = CLng(dictPoolRow(NameOfThings))

        Dim name As String
        Dim Nomenclature As String
        Dim unit As String
        Dim category As String
        Dim note As String
        Dim price As Double
        Dim QuantityRest As Double
        Dim CategoryTo As String
        Dim Note2 As String
        Dim Note3 As String
        Dim quantityInput As String
        Dim quantity As Double

        name = CStr(wsResiduse2.Cells(resRow, 2).value)
        price = CDbl(wsResiduse2.Cells(resRow, 3).value)
        QuantityRest = CDbl(wsResiduse2.Cells(resRow, 4).value)
        note = Trim$(CStr(wsResiduse2.Cells(resRow, 5).value))
        category = CStr(wsResiduse2.Cells(resRow, 6).value)
        unit = CStr(wsResiduse2.Cells(resRow, 7).value)
        Nomenclature = CStr(wsResiduse2.Cells(resRow, 8).value)
        Note2 = Trim$(CStr(wsResiduse2.Cells(resRow, 10).value))
        Note3 = Trim$(CStr(wsResiduse2.Cells(resRow, 11).value))

NextIteration:
        quantityInput = InputBox("Кількість (в наявності: " & QuantityRest & " " & unit & "): ", NameOfThings, CStr(QuantityRest))
        If Len(Trim$(quantityInput)) = 0 Then Exit Sub

        quantityInput = Replace(Replace(Trim$(quantityInput), ".", Application.DecimalSeparator), ",", Application.DecimalSeparator)
        If Not IsNumeric(quantityInput) Then
            MsgBox "Кількість має бути числом.", vbExclamation
            GoTo NextIteration
        End If
        quantity = CDbl(quantityInput)
        If quantity <= 0 Then
            MsgBox "Кількість має бути більше 0.", vbExclamation
            GoTo NextIteration
        End If
        If quantity > QuantityRest Then
            If MsgBox("В наявності обліковується лише " & QuantityRest & " " & unit & "." & vbCrLf & _
                      "Все одно вказати " & quantity & "?", vbYesNo + vbExclamation, "Перевищення залишку") = vbNo Then
                GoTo NextIteration
            End If
        End If

        category = InputBox("Категорія відправника: ", NameOfThings, category)
        CategoryTo = InputBox("Категорія отримувача: ", NameOfThings, category)

        note = InputBox("Примітка (колонка J -> в Базі кол. P): ", NameOfThings, note)
        Note2 = InputBox("Походження / Додаткове поле 2 (колонка M -> в Базі кол. W): ", NameOfThings, Note2)
        Note3 = InputBox("Субрахунок / Додаткове поле 3 (колонка N -> в Базі кол. X): ", NameOfThings, Note3)

        If Trim$(CStr(tbInv440_25.DataBodyRange.Rows(1).Cells(1, 2).value)) = "" Then
            With tbInv440_25.DataBodyRange.Rows(1)
                .Cells(1, 2).value = name
                .Cells(1, 3).value = Nomenclature
                .Cells(1, 4).value = unit
                .Cells(1, 5).value = category
                .Cells(1, 6).value = price
                .Cells(1, 7).value = quantity
                .Cells(1, 10).value = note
                .Cells(1, 11).value = CategoryTo
                .Cells(1, 13).value = Note2
                .Cells(1, 14).value = Note3
            End With
        Else
            Dim newRow As ListRow
            Set newRow = tbInv440_25.ListRows.Add
            With newRow.Range
                .Cells(1, 2).value = name
                .Cells(1, 3).value = Nomenclature
                .Cells(1, 4).value = unit
                .Cells(1, 5).value = category
                .Cells(1, 6).value = price
                .Cells(1, 7).value = quantity
                .Cells(1, 10).value = note
                .Cells(1, 11).value = CategoryTo
                .Cells(1, 13).value = Note2
                .Cells(1, 14).value = Note3
            End With
        End If

        AddNext = MsgBox("Майно додано! Додати наступну позицію?", vbYesNo, NameOfThings)

ContinueLoop:
    Loop While AddNext = vbYes

End Sub

Sub clearTable440_25()
    Dim tbActual As ListObject
    Set tbActual = ThisWorkbook.Worksheets("Накладна440_25").ListObjects("tbInv440_25")
    Dim i As Long
    If tbActual.ListRows.count > 1 Then
        For i = tbActual.ListRows.count To 2 Step -1
            tbActual.ListRows(i).Delete
        Next i
    End If

    Dim firstRow As ListRow
    Set firstRow = tbActual.ListRows(1)
    Dim j As Long
    For j = 1 To tbActual.ListColumns.count
        If j <> 1 And j <> 8 And j <> 9 Then
            firstRow.Range.Cells(1, j).ClearContents
        End If
    Next j
End Sub

Sub addRow440_25()
    Dim tbActual As ListObject
    Set tbActual = ThisWorkbook.Worksheets("Накладна440_25").ListObjects("tbInv440_25")
    Dim newRow As ListRow
    Set newRow = tbActual.ListRows.Add
End Sub

Sub SaveInv440_25()
    Dim wsSrc As Worksheet
    Dim opVal As String
    Dim SavePath As String
    Dim DateInv440_25 As Date
    Dim NumberInv440_25 As String, FromUnit As String, toUnit As String
    Dim fromMRP As String, toMRP As String
    Dim fileName As String
    Dim allCount As String, allSum As String
    Dim clearNumCell As Range, clearNumber As Long
    Dim WbNew As Workbook
    Dim cell As Range, shp As Shape

    Set wsSrc = ThisWorkbook.Sheets("Накладна440_25")

    ' 1. Зчитування та перевірка виду операції у C13
    opVal = LCase$(Trim$(CStr(wsSrc.Range("C13").value)))

    If opVal <> "внутрішнє переміщення" And opVal <> "переміщення" Then
        MsgBox "Будь ласка, оберіть вид операції у клітинці C13 (""внутрішнє переміщення"" або ""переміщення"")!", _
               vbExclamation, "Не обрано вид операції"
        wsSrc.Activate
        wsSrc.Range("C13").Select
        Exit Sub
    End If

    If opVal = "внутрішнє переміщення" Then
        wsSrc.Range("ContentInvAdd440_25").value = "передано до інших в/ч (підрозділів)"
    ElseIf opVal = "переміщення" Then
        wsSrc.Range("ContentInvAdd440_25").value = "надійшло з інших в/ч (підрозділів)"
    End If

    If wsSrc.Range("ContentInv440_25").Address <> wsSrc.Range("C13").Address Then
        wsSrc.Range("ContentInv440_25").value = "внутрішнє переміщення"
    End If

    ' 2. Перевірка та вибір папки збереження ДО копіювання книги та зміни номера
    SavePath = Trim$(CStr(wsSrc.Range("PathToSaveInv440_25").value))

    If Len(SavePath) = 0 Or Dir(SavePath, vbDirectory) = vbNullString Then
        With Application.FileDialog(msoFileDialogFolderPicker)
            .Title = "Виберіть папку для збереження"
            .AllowMultiSelect = False
            If .show = -1 Then
                SavePath = .SelectedItems(1)
                wsSrc.Range("PathToSaveInv440_25").value = SavePath
            Else
                MsgBox "Збереження скасовано.", vbExclamation, "Скасовано"
                Exit Sub
            End If
        End With
    End If

    If Dir(SavePath, vbDirectory) = vbNullString Then
        MsgBox "Вказану папку не знайдено, збереження скасовано.", vbCritical, "Помилка шляху"
        Exit Sub
    End If

    ' 3. Підготовка реквізитів
    If IsDate(wsSrc.Range("DateInv440_25").value) Then
        DateInv440_25 = CDate(wsSrc.Range("DateInv440_25").value)
    Else
        DateInv440_25 = Date
    End If

    NumberInv440_25 = Trim$(CStr(wsSrc.Range("NumberInv440_25").value))
    FromUnit = Trim$(CStr(wsSrc.Range("FromUnitInv440_25").value))
    toUnit = Trim$(CStr(wsSrc.Range("toUnitInv440_25").value))
    fromMRP = Trim$(CStr(wsSrc.Range("MRPInv440_25").value))
    toMRP = Trim$(CStr(wsSrc.Range("MRPToInv440_25").value))

    allCount = CStr(wsSrc.Range("allCountInv440_25").value)
    allSum = CStr(wsSrc.Range("allSumInv440_25").value)

    fileName = SavePath & Application.PathSeparator & CleanFileName(DateInv440_25 & _
        " Накладна(вим.)№ " & NumberInv440_25 & " " & FromUnit & " (" & fromMRP & ") - " & toUnit & " (" & toMRP & ").xlsx")

    Set clearNumCell = wsSrc.Range("clearNumberInv440_25")
    If IsNumeric(clearNumCell.value) Then
        clearNumber = CLng(clearNumCell.value)
    Else
        clearNumber = val(CStr(clearNumCell.value))
    End If

    ' 4. Експорт у новий файл із перехопленням помилок
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    wsSrc.Copy
    Set WbNew = ActiveWorkbook

    For Each cell In WbNew.Worksheets(1).Range(WbNew.Worksheets(1).Cells(1, 1), _
                     WbNew.Worksheets(1).Cells(WbNew.Worksheets(1).Range("bookkeepingInv440_25").Row, 16))
        If cell.HasFormula Then
            cell.value = cell.value
        End If
    Next cell

    WbNew.Worksheets(1).Range("allCountInv440_25").value = allCount
    WbNew.Worksheets(1).Range("allSumInv440_25").value = allSum

    For Each shp In WbNew.Worksheets(1).Shapes
        shp.Delete
    Next shp

    WbNew.SaveAs fileName:=fileName, FileFormat:=xlOpenXMLWorkbook
    WbNew.Close SaveChanges:=False
    Set WbNew = Nothing

    clearNumCell.value = clearNumber + 1

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Накладну успішно збережено:" & vbNewLine & fileName, vbInformation, "Збережено"
    Exit Sub

ErrHandler:
    If Not WbNew Is Nothing Then
        On Error Resume Next
        WbNew.Close SaveChanges:=False
        Set WbNew = Nothing
        On Error GoTo 0
    End If
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Помилка при збереженні файлу: " & Err.Description, vbCritical, "Помилка збереження"
End Sub

Sub addFromTableInv440_25()
    Dim ws As Worksheet
    Set ws = Selection.Worksheet

    Dim wsDoc As Worksheet
    Set wsDoc = ThisWorkbook.Worksheets("Накладна440_25")
    Dim tbActual As ListObject
    Set tbActual = wsDoc.ListObjects("tbInv440_25")

    Dim rowsArr As Variant
    rowsArr = GetSelectedRowsArrayCell()

    Dim colName As Long, colQty1 As Long, colQty2 As Long
    Dim colNomenclature As Long, colUnit As Long, colCategory As Long
    Dim colPrice As Long, colNote As Long, colMRP As Long
    Dim colNote2 As Long, colNote3 As Long
    Dim isMatrixSheet As Boolean

    Select Case ws.name
        Case "База"
            colName = 2
            colQty1 = 6
            colQty2 = 7
            colNomenclature = 18
            colUnit = 4
            colCategory = 27
            colPrice = 20
            colNote = 16
            colMRP = 11
            colNote2 = 23
            colNote3 = 24

        Case "Зведена відомість"
            colName = 1
            colUnit = 2
            colPrice = 3
            colQty1 = 6

        Case "Залишки по підрозділах2"
            colName = 2
            colQty1 = 4
            colNomenclature = 8
            colUnit = 7
            colCategory = 6
            colPrice = 3
            colNote = 5
            colNote2 = 10
            colNote3 = 11

        Case "Залишки по підрозділах"
            colName = 1
            isMatrixSheet = True

        Case "Довідка по підрозділу"
            colName = 3
            colQty1 = 5
            colNomenclature = 9
            colUnit = 8
            colCategory = 7
            colPrice = 4
            colNote = 6

        Case "Довідка по підрозділу 2.0"
            colName = 5
            colPrice = 6
            colQty1 = 9
            colNote = 10
            colCategory = 11
            colUnit = 12
            colNomenclature = 13
            colMRP = 4

        Case "Довідка по людині"
            colName = 2
            colQty1 = 4
            colNomenclature = 8
            colUnit = 7
            colCategory = 6
            colPrice = 3
            colNote = 5

        Case "ЛИСТ ПРОФ.РЕМА", "6020", "ЗЕЛЕНИЙ ХРОМ"
            colName = 2
            colQty1 = 4
            colPrice = 3
            colNote = 5
            colCategory = 6
            colUnit = 7
            colNomenclature = 8

        Case Else
            MsgBox "Невідомий лист: " & ws.name, vbCritical
            Exit Sub
    End Select

    Dim qQuantity As VbMsgBoxResult
    Dim qKategory As VbMsgBoxResult
    qQuantity = MsgBox("Запитувати кількість кожного найменування? (Натисніть - так)" & vbNewLine & _
                       "Взяти дані кількості з поточного листа. (Натисніть - ні)", vbYesNo, "Кількість кожного найменування?")

    qKategory = MsgBox("Запитувати категорію кожного найменування? (Натисніть - так)" & vbNewLine & _
                       "Категорія не буде змінюватись, тому можна взяти з поточного листа. (Натисніть - ні)", vbYesNo, "Категорія кожного найменування?")

    Dim listOfThings As String
    Dim rowIndex As Variant
    Dim rw As Range
    Dim NameOfThings As String, Nomenclature As String, unit As String
    Dim category As String, CategoryTo As String, note As String
    Dim Note2 As String, Note3 As String, MRP As String
    Dim price As Double, QuantityRest As Double, quantity As Double
    Dim qtyStr As String

    For Each rowIndex In rowsArr
        Set rw = ws.Rows(CLng(rowIndex))
        NameOfThings = Inv440CellStr(rw, colName)
        If Len(NameOfThings) = 0 Then GoTo NextSelectedRow
        If StrComp(NameOfThings, "Найменування", vbTextCompare) = 0 Or _
           StrComp(NameOfThings, "ВСЬОГО:", vbTextCompare) = 0 Then GoTo NextSelectedRow

        If isMatrixSheet Then
            If Selection.Column >= 4 And IsNumeric(rw.Cells(1, Selection.Column).value) Then
                QuantityRest = CDbl(rw.Cells(1, Selection.Column).value)
            Else
                QuantityRest = 1
            End If
        ElseIf colQty2 = 0 Then
            QuantityRest = Inv440CellNum(rw, colQty1)
        Else
            QuantityRest = Inv440CellNum(rw, colQty1) + Inv440CellNum(rw, colQty2)
        End If

        If qQuantity = vbYes Then
            qtyStr = InputBox("Кількість: ", NameOfThings, CStr(QuantityRest))
            If Len(Trim$(qtyStr)) = 0 Then GoTo NextSelectedRow
            quantity = Inv440SafeNum(qtyStr)
        Else
            quantity = QuantityRest
        End If

        Nomenclature = Inv440CellStr(rw, colNomenclature)
        unit = Inv440CellStr(rw, colUnit)
        price = Inv440CellNum(rw, colPrice)
        note = Inv440CellStr(rw, colNote)
        category = Inv440CellStr(rw, colCategory)
        Note2 = Inv440CellStr(rw, colNote2)
        Note3 = Inv440CellStr(rw, colNote3)

        If Len(unit) = 0 Or Len(Nomenclature) = 0 Or price = 0 Or Len(category) = 0 Or Len(Note2) = 0 Or Len(Note3) = 0 Then
            Inv440LookupDefaults NameOfThings, Nomenclature, unit, category, price, note, Note2, Note3
        End If

        If qKategory = vbYes Then
            category = InputBox("Категорія відправника:", NameOfThings, category)
            CategoryTo = InputBox("Категорія отримувача:", NameOfThings, category)
        Else
            CategoryTo = category
        End If

        If colMRP > 0 Then
            MRP = Inv440CellStr(rw, colMRP)
            If Len(MRP) > 0 Then wsDoc.Range("MRPInv440_25").value = MRP
        End If

        If Trim$(CStr(tbActual.DataBodyRange.Rows(1).Cells(1, 2).value)) = "" Then
            With tbActual.DataBodyRange.Rows(1)
                .Cells(1, 2).value = NameOfThings
                .Cells(1, 3).value = Nomenclature
                .Cells(1, 4).value = unit
                .Cells(1, 5).value = category
                .Cells(1, 6).value = price
                .Cells(1, 7).value = quantity
                .Cells(1, 10).value = note
                .Cells(1, 11).value = CategoryTo
                .Cells(1, 13).value = Note2
                .Cells(1, 14).value = Note3
            End With
        Else
            Dim newRow As ListRow
            Set newRow = tbActual.ListRows.Add
            With newRow.Range
                .Cells(1, 2).value = NameOfThings
                .Cells(1, 3).value = Nomenclature
                .Cells(1, 4).value = unit
                .Cells(1, 5).value = category
                .Cells(1, 6).value = price
                .Cells(1, 7).value = quantity
                .Cells(1, 10).value = note
                .Cells(1, 11).value = CategoryTo
                .Cells(1, 13).value = Note2
                .Cells(1, 14).value = Note3
            End With
        End If

        listOfThings = listOfThings & NameOfThings & " " & quantity & " " & unit & vbNewLine

NextSelectedRow:
    Next rowIndex

    If Len(listOfThings) > 0 Then
        MsgBox listOfThings, vbInformation, "Майно додане в Накладну д.25"
    End If

    On Error Resume Next
    Application.CommandBars("Cell").Controls("Додати в документ").Delete
    On Error GoTo 0
End Sub

Private Function Inv440CellStr(ByVal rw As Range, ByVal colIdx As Long) As String
    If colIdx <= 0 Then Exit Function
    Dim v As Variant
    v = rw.Cells(1, colIdx).value
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Inv440CellStr = Trim$(CStr(v))
End Function

Private Function Inv440CellNum(ByVal rw As Range, ByVal colIdx As Long) As Double
    If colIdx <= 0 Then Exit Function
    Inv440CellNum = Inv440SafeNum(rw.Cells(1, colIdx).value)
End Function

Private Sub Inv440LookupDefaults(ByVal itemName As String, ByRef Nomenclature As String, _
                                 ByRef unit As String, ByRef category As String, _
                                 ByRef price As Double, ByRef note As String, _
                                 ByRef Note2 As String, ByRef Note3 As String)
    Dim lastR As Long, r As Long, matchRow As Long
    Dim arr As Variant
    Dim rowPrice As Double

    lastR = wsResiduse2.Cells(wsResiduse2.Rows.count, "B").End(xlUp).Row
    If lastR < 3 Then Exit Sub

    arr = wsResiduse2.Range("B3:K" & lastR).Value2
    matchRow = 0

    For r = 1 To UBound(arr, 1)
        If StrComp(Trim$(CStr(arr(r, 1))), itemName, vbTextCompare) = 0 Then
            If matchRow = 0 Then matchRow = r
            rowPrice = Inv440SafeNum(arr(r, 2))
            If price > 0 And Abs(rowPrice - price) < 0.001 Then
                matchRow = r
                Exit For
            End If
        End If
    Next r

    If matchRow > 0 Then
        If price = 0 Then price = Inv440SafeNum(arr(matchRow, 2))
        If Len(note) = 0 Then note = Trim$(CStr(arr(matchRow, 4)))
        If Len(category) = 0 Then category = Trim$(CStr(arr(matchRow, 5)))
        If Len(unit) = 0 Then unit = Trim$(CStr(arr(matchRow, 6)))
        If Len(Nomenclature) = 0 Then Nomenclature = Trim$(CStr(arr(matchRow, 7)))
        If Len(Note2) = 0 Then Note2 = Trim$(CStr(arr(matchRow, 9)))
        If Len(Note3) = 0 Then Note3 = Trim$(CStr(arr(matchRow, 10)))
    End If
End Sub

Private Function Inv440SafeNum(ByVal v As Variant) As Double
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Dim s As String
    s = Replace(Replace(Trim$(CStr(v)), ChrW(160), ""), " ", "")
    s = Replace(Replace(s, ".", Application.DecimalSeparator), ",", Application.DecimalSeparator)
    If IsNumeric(s) Then Inv440SafeNum = CDbl(s)
End Function

