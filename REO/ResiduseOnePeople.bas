Attribute VB_Name = "ResiduseOnePeople"
Option Explicit

' =====================================================================
'  Довідка по людині (залишки матеріальних цінностей за МВО)
'  Приведена до єдиної двопрохідної балансової моделі:
'  1. Ключ групування БЕЗ Категорії та Примітки (усунення дублів +29/-29)
'  2. Рух визначається за МВО та напрямком Звідки/Куди, без прив'язки до колонки Z
'  3. Нормалізація чисел SafeNum (обробка ChrW(160) та роздільників)
'  4. Безпечний виклик ProgressBar та обробник помилок з DisplayAlerts
' =====================================================================

Sub UpdateResiduseOnePeople()

    Dim wbAllData As Workbook
    Dim wsAllData As Worksheet
    Dim wsResiduse As Worksheet
    Dim tbAllData As ListObject

    Set wbAllData = ThisWorkbook
    Set wsAllData = wbAllData.Worksheets("База")
    Set tbAllData = wsAllData.ListObjects("AllData")
    Set wsResiduse = wbAllData.Worksheets("Довідка по людині")

    If tbAllData.DataBodyRange Is Nothing Then
        MsgBox "У таблиці AllData немає даних.", vbExclamation, "Довідка по людині"
        Exit Sub
    End If

    Dim frm As UserForm1
    Set frm = New UserForm1

    Dim colFrom As Range, colTo As Range, cell As Range
    Dim dictPeople As Object
    Set dictPeople = CreateObject("Scripting.Dictionary")
    dictPeople.CompareMode = vbTextCompare

    Set colFrom = tbAllData.ListColumns("МВО звідки").DataBodyRange
    Set colTo = tbAllData.ListColumns("МВО куди").DataBodyRange

    ' Формуємо словник унікальних людей
    For Each cell In colFrom
        If Len(Trim$(PplClean(cell.value))) > 0 Then
            dictPeople(Trim$(PplClean(cell.value))) = True
        End If
    Next cell

    For Each cell In colTo
        If Len(Trim$(PplClean(cell.value))) > 0 Then
            dictPeople(Trim$(PplClean(cell.value))) = True
        End If
    Next cell

    If dictPeople.count = 0 Then
        MsgBox "У базі не знайдено жодної матеріально відповідальної особи (МВО).", vbExclamation, "Довідка по людині"
        Exit Sub
    End If

    ' Виводимо список людей на службовий аркуш "Підрозділи"
    Dim wsTroops As Worksheet
    Set wsTroops = wbAllData.Worksheets("Підрозділи")

    Dim k As Long
    k = 1
    wsTroops.Range("B1:B" & wsTroops.Rows.count).ClearContents

    Dim personKey As Variant
    For Each personKey In dictPeople.Keys
        wsTroops.Cells(k, 2).value = personKey
        k = k + 1
    Next personKey

    Dim lastRowT As Long
    lastRowT = wsTroops.Cells(wsTroops.Rows.count, 2).End(xlUp).Row

    frm.Caption = "Виберіть людину"
    frm.ListData = wsTroops.Range("B1:B" & lastRowT)
    frm.show

    Dim selectedPerson As String
    If frm.ListBox1.ListIndex <> -1 Then
        selectedPerson = Trim$(CStr(frm.ListBox1.value))
    Else
        MsgBox "Людину не вибрано! Спробуйте ще раз!", vbExclamation
        Exit Sub
    End If

    wsResiduse.Range("selectedPeople").value = selectedPerson

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' Очистити старі дані звіту (A8:I...)
    wsResiduse.Range("A8:I" & wsResiduse.Rows.count).ClearContents

    Dim data As Variant
    Dim nRows As Long, i As Long
    data = tbAllData.DataBodyRange.Value2
    nRows = UBound(data, 1)

    Dim cMvoFrom As Long, cMvoTo As Long, cIn As Long, cOut As Long
    Dim cName As Long, cCode As Long, cPrice As Long, cUnit As Long
    Dim cCat As Long, cCat3 As Long, cNote As Long, cFrom As Long, cTo As Long

    With tbAllData
        cMvoFrom = .ListColumns("МВО звідки").Index
        cMvoTo = .ListColumns("МВО куди").Index
        cIn = .ListColumns("Надійшло").Index
        cOut = .ListColumns("Вибуло").Index
        cName = .ListColumns("Найменування").Index
        cCode = .ListColumns("Код номенклатури").Index
        cPrice = .ListColumns("Ціна").Index
        cUnit = .ListColumns("Одиниця виміру").Index
        cCat = .ListColumns("Категорія").Index
        cCat3 = .ListColumns("Запасне поле3").Index
        cNote = .ListColumns("Примітка").Index
        cFrom = .ListColumns("Звідки").Index
        cTo = .ListColumns("Куди").Index
    End With

    ' Словники для розрахунку залишків:
    ' dictBalances(key) = поточний баланс
    ' dictMeta(key)     = Array(sCode, sName, price, sUnit, category, sNote)
    Dim dictBalances As Object, dictMeta As Object
    Set dictBalances = CreateObject("Scripting.Dictionary")
    dictBalances.CompareMode = vbTextCompare
    Set dictMeta = CreateObject("Scripting.Dictionary")
    dictMeta.CompareMode = vbTextCompare

    Dim mFrom As String, mTo As String, uFrom As String, uTo As String
    Dim sName As String, sCode As String, sUnit As String, sNote As String
    Dim sCat As String, sCatTo As String, dynamicCat As String
    Dim price As Double, vIn As Double, vOut As Double, qty As Double
    Dim key As String
    Dim isRecv As Boolean, isSend As Boolean
    Dim pct As Single

    For i = 1 To nRows
        mFrom = PplClean(data(i, cMvoFrom))
        mTo = PplClean(data(i, cMvoTo))

        isRecv = (StrComp(mTo, selectedPerson, vbTextCompare) = 0)
        isSend = (StrComp(mFrom, selectedPerson, vbTextCompare) = 0)

        If isRecv Or isSend Then
            sName = PplClean(data(i, cName))
            If Len(sName) > 0 Then
                sCode = PplClean(data(i, cCode))
                sUnit = PplClean(data(i, cUnit))
                sNote = PplClean(data(i, cNote))
                sCat = PplClean(data(i, cCat))
                sCatTo = PplClean(data(i, cCat3))
                uFrom = PplClean(data(i, cFrom))
                uTo = PplClean(data(i, cTo))

                price = PplSafeNum(data(i, cPrice))
                vIn = PplSafeNum(data(i, cIn))
                vOut = PplSafeNum(data(i, cOut))

                ' Ключ групування БЕЗ категорії та примітки
                key = sCode & "||" & sName & "||" & price & "||" & sUnit

                If Not dictBalances.exists(key) Then
                    dictBalances(key) = 0#
                    dictMeta(key) = Array(sCode, sName, price, sUnit, sCat, sNote)
                End If

                If isRecv And Not isSend Then
                    ' Людина отримує майно
                    If PplIsSklad(uFrom) Then
                        If vOut > 0 Then qty = vOut Else qty = vIn
                    Else
                        If vIn > 0 Then qty = vIn Else qty = vOut
                    End If

                    If qty > 0 Then
                        dictBalances(key) = dictBalances(key) + qty
                        dynamicCat = sCatTo
                        If Len(dynamicCat) = 0 Then dynamicCat = sCat
                        dictMeta(key) = Array(sCode, sName, price, sUnit, dynamicCat, sNote)
                    End If

                ElseIf isSend And Not isRecv Then
                    ' Людина передає, повертає або списує майно
                    If PplIsSklad(uTo) Then
                        ' Повернення на склад
                        If vIn > 0 Then qty = vIn Else qty = vOut
                    ElseIf PplIsWriteOff(uTo) Then
                        ' Списання
                        If vOut > 0 Then qty = vOut Else qty = vIn
                    Else
                        If vOut > 0 Then qty = vOut Else qty = vIn
                    End If

                    If qty > 0 Then
                        dictBalances(key) = dictBalances(key) - qty
                    End If
                End If
            End If
        End If

        If i Mod 500 = 0 Then
            pct = CSng(i / nRows * 50)
            Call ProgressBar.Progress(pct)
        End If
    Next i

    ' Відбираємо лише позитивні залишки (> 0)
    Dim kList As Variant, meta As Variant
    Dim nOut As Long, d As Long, netBal As Double
    kList = dictBalances.Keys
    nOut = 0

    For i = LBound(kList) To UBound(kList)
        netBal = Round(CDbl(dictBalances(kList(i))), 6)
        If netBal > 0 Then nOut = nOut + 1
    Next i

    If nOut > 0 Then
        Dim out() As Variant
        ReDim out(1 To nOut, 1 To 8)
        d = 0

        For i = LBound(kList) To UBound(kList)
            netBal = Round(CDbl(dictBalances(kList(i))), 6)
            If netBal > 0 Then
                d = d + 1
                meta = dictMeta(kList(i))
                out(d, 1) = d                     ' №
                out(d, 2) = meta(1)              ' Найменування
                out(d, 3) = CDbl(meta(2))        ' Ціна
                out(d, 4) = netBal               ' Залишок
                out(d, 5) = meta(5)              ' Примітка
                out(d, 6) = meta(4)              ' Категорія
                out(d, 7) = meta(3)              ' Одиниця виміру
                out(d, 8) = meta(0)              ' Код номенклатури
            End If
        Next i

        wsResiduse.Range("A8").Resize(nOut, 8).value = out
    End If

    If wsResiduse.AutoFilterMode Then wsResiduse.AutoFilterMode = False
    wsResiduse.Range("A7").CurrentRegion.AutoFilter

    pct = 100
    Call ProgressBar.Progress(pct)

CleanExit:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "Помилка при формуванні довідки по людині: " & Err.Description, vbCritical, "Помилка"
    Resume CleanExit
End Sub

Sub SaveResiduseOnePeople()
    On Error GoTo ErrHandler

    ThisWorkbook.Sheets("Довідка по людині").Copy
    Dim WbNew As Workbook
    Set WbNew = ActiveWorkbook

    Dim shp As Shape
    For Each shp In WbNew.Worksheets(1).Shapes
        shp.Delete
    Next shp

    Dim fileName As String
    fileName = ", залишки МЦ станом на " & Date
    WbNew.Worksheets(1).Range("A3") = fileName

    Application.DisplayAlerts = False
    WbNew.SaveAs fileName:=ThisWorkbook.Path & Application.PathSeparator & _
        CleanFileName(WbNew.Worksheets(1).Range("selectedPeople").value & _
        fileName & ".xlsx"), FileFormat:=xlOpenXMLWorkbook
    Application.DisplayAlerts = True
    WbNew.Close SaveChanges:=False
    Set WbNew = Nothing

    MsgBox "Файл з залишками матеріальних цінностей збережений у тій же папці, де файл бази даних", vbInformation, ThisWorkbook.Path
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

Private Function PplIsSklad(ByVal u As String) As Boolean
    PplIsSklad = (Left$(LCase$(Trim$(u)), 5) = "склад")
End Function

Private Function PplIsWriteOff(ByVal u As String) As Boolean
    Dim t As String
    t = LCase$(Trim$(u))
    PplIsWriteOff = (InStr(1, t, "списан", vbTextCompare) > 0 Or InStr(1, t, "знищен", vbTextCompare) > 0)
End Function

Private Function PplClean(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    Dim s As String
    s = Trim$(CStr(v))
    s = Replace(s, ChrW(160), " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    PplClean = Trim$(s)
End Function

Private Function PplSafeNum(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    Dim s As String
    s = Trim$(CStr(v))
    s = Replace(s, ChrW(160), " ")
    s = Replace(s, " ", "")
    s = Replace(s, ",", Application.DecimalSeparator)
    s = Replace(s, ".", Application.DecimalSeparator)
    If IsNumeric(s) Then PplSafeNum = CDbl(s)
End Function
