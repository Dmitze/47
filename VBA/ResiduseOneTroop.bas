Attribute VB_Name = "ResiduseOneTroop"
Option Explicit

Sub UpdateResiduseDetailed()

    Dim wbAllData As Workbook
    Dim wsAllData As Worksheet
    Dim wsResiduse As Worksheet
    Dim tbAllData As ListObject

    Set wbAllData = ThisWorkbook
    Set wsAllData = wbAllData.Worksheets("База")
    Set tbAllData = wsAllData.ListObjects("AllData")
    Set wsResiduse = wbAllData.Worksheets("Довідка по підрозділу")

    If tbAllData.DataBodyRange Is Nothing Then
        MsgBox "У таблиці AllData немає даних.", vbExclamation, "Довідка по підрозділу"
        Exit Sub
    End If

    Dim data As Variant
    Dim dataCount As Long, i As Long
    Dim colFrom As Long, colTo As Long, colIn As Long, colOut As Long
    Dim colDocType As Long, colOp As Long
    Dim colName As Long, colCode As Long, colPrice As Long, colUnit As Long
    Dim colCat As Long, colCat3 As Long, colNote As Long

    With tbAllData
        colFrom = .ListColumns("Звідки").Index
        colTo = .ListColumns("Куди").Index
        colIn = .ListColumns("Надійшло").Index
        colOut = .ListColumns("Вибуло").Index
        colDocType = .ListColumns("Тип документа").Index
        colOp = .ListColumns("Запасне поле2").Index
        colName = .ListColumns("Найменування").Index
        colCode = .ListColumns("Код номенклатури").Index
        colPrice = .ListColumns("Ціна").Index
        colUnit = .ListColumns("Одиниця виміру").Index
        colCat = .ListColumns("Категорія").Index
        colCat3 = .ListColumns("Запасне поле3").Index
        colNote = .ListColumns("Примітка").Index
    End With

    data = tbAllData.DataBodyRange.Value2
    dataCount = UBound(data, 1)

    ' Прохід 1: список підрозділів для вибору + внутрішні підрозділи
    Dim dictUnits As Object, dictInternal As Object
    Set dictUnits = CreateObject("Scripting.Dictionary")
    dictUnits.CompareMode = vbTextCompare
    Set dictInternal = CreateObject("Scripting.Dictionary")
    dictInternal.CompareMode = vbTextCompare

    Dim uFrom As String, uTo As String, vOut As Double
    For i = 1 To dataCount
        uFrom = OT1Clean(data(i, colFrom))
        uTo = OT1Clean(data(i, colTo))
        vOut = OT1SafeNum(data(i, colOut))

        If Not OT1IsWriteOff(uFrom) Then
            If Not dictUnits.exists(uFrom) Then dictUnits.Add uFrom, Nothing
        End If
        If Not OT1IsWriteOff(uTo) Then
            If Not dictUnits.exists(uTo) Then dictUnits.Add uTo, Nothing
        End If

        If OT1IsSklad(uFrom) And vOut > 0 And Len(uTo) > 0 Then
            If Not OT1IsSklad(uTo) And Not OT1IsWriteOff(uTo) Then
                dictInternal(uTo) = True
            End If
        ElseIf OT1IsWriteOff(uTo) And vOut > 0 And Len(uFrom) > 0 Then
            If Not OT1IsSklad(uFrom) Then dictInternal(uFrom) = True
        End If
    Next i

    If dictUnits.count = 0 Then
        MsgBox "У базі немає підрозділів.", vbExclamation, "Довідка по підрозділу"
        Exit Sub
    End If

    Dim unitArr() As Variant
    Dim unitKey As Variant
    ReDim unitArr(1 To dictUnits.count, 1 To 1)
    i = 1
    For Each unitKey In dictUnits.Keys
        unitArr(i, 1) = unitKey
        i = i + 1
    Next unitKey

    Dim frm As UserForm1
    Set frm = New UserForm1
    frm.Caption = "Виберіть підрозділ"
    frm.ListData = unitArr
    frm.show

    Dim selectedUnit As String
    If frm.ListBox1.ListIndex <> -1 Then
        selectedUnit = OT1Clean(frm.ListBox1.value)
        Unload frm
    Else
        Unload frm
        MsgBox "Підрозділ не вибрано!", vbExclamation, "Довідка по підрозділу"
        Exit Sub
    End If

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    wsResiduse.Range("selectedUnit").value = selectedUnit
    If wsResiduse.AutoFilterMode Then wsResiduse.AutoFilterMode = False
    wsResiduse.Range("B8:I" & wsResiduse.Rows.count).ClearContents

    ' dictStat(key) = Array(Отримано, Видано, Повернено, Знищено)
    Dim dictStat As Object, dictMeta As Object
    Set dictStat = CreateObject("Scripting.Dictionary")
    dictStat.CompareMode = vbTextCompare
    Set dictMeta = CreateObject("Scripting.Dictionary")
    dictMeta.CompareMode = vbTextCompare

    Dim isSelectedSklad As Boolean
    isSelectedSklad = OT1IsSklad(selectedUnit)

    Dim vIn As Double, qty As Double
    Dim docType As String, opType As String, catFrom As String, catTo As String
    Dim sCode As String, sName As String, sPrice As String, sUnit As String, sNote As String
    Dim key As String
    Dim isFrom As Boolean, isTo As Boolean
    Dim pct As Single

    For i = 1 To dataCount
        uFrom = OT1Clean(data(i, colFrom))
        uTo = OT1Clean(data(i, colTo))

        isFrom = (StrComp(uFrom, selectedUnit, vbTextCompare) = 0)
        isTo = (StrComp(uTo, selectedUnit, vbTextCompare) = 0)

        If isFrom Or isTo Then
            sName = OT1Clean(data(i, colName))
            If Len(sName) > 0 Then
                vIn = OT1SafeNum(data(i, colIn))
                vOut = OT1SafeNum(data(i, colOut))
                docType = LCase$(OT1Clean(data(i, colDocType)))
                opType = LCase$(OT1Clean(data(i, colOp)))

                catFrom = OT1Clean(data(i, colCat))
                catTo = OT1Clean(data(i, colCat3))
                If Len(catTo) = 0 Then catTo = catFrom

                sCode = OT1Clean(data(i, colCode))
                sPrice = CStr(OT1SafeNum(data(i, colPrice)))
                sUnit = OT1Clean(data(i, colUnit))
                sNote = OT1Clean(data(i, colNote))

                ' Ключ БЕЗ категорії та примітки
                key = sCode & "||" & sName & "||" & sPrice & "||" & sUnit

                If OT1IsWriteOff(uTo) Then
                    ' Статус "Знищено" (на Склад не впливає)
                    If vOut > 0 Then qty = vOut Else qty = vIn
                    If qty > 0 And isFrom And Not isSelectedSklad Then
                        OT1AddStat dictStat, dictMeta, key, 3, qty, catFrom, sNote, False
                    End If

                ElseIf OT1IsSklad(uFrom) And Not OT1IsSklad(uTo) Then
                    ' Статус "Видано"
                    If vOut > 0 Then qty = vOut Else qty = vIn
                    If qty > 0 Then
                        If isSelectedSklad And isFrom Then
                            OT1AddStat dictStat, dictMeta, key, 1, qty, catFrom, sNote, False
                        ElseIf Not isSelectedSklad And isTo Then
                            OT1AddStat dictStat, dictMeta, key, 1, qty, catTo, sNote, True
                        End If
                    End If

                ElseIf OT1IsSklad(uTo) And Not OT1IsSklad(uFrom) Then
                    ' Статус "Повернено" або "Отримано"
                    If vIn > 0 Then qty = vIn Else qty = vOut
                    If qty > 0 Then
                        If OT1IsReturnToSklad(uFrom, docType, opType, dictInternal) Then
                            If isSelectedSklad And isTo Then
                                OT1AddStat dictStat, dictMeta, key, 2, qty, catTo, sNote, True
                            ElseIf Not isSelectedSklad And isFrom Then
                                OT1AddStat dictStat, dictMeta, key, 2, qty, catFrom, sNote, False
                            End If
                        Else
                            If isSelectedSklad And isTo Then
                                OT1AddStat dictStat, dictMeta, key, 0, qty, catTo, sNote, True
                            End If
                        End If
                    End If

                ElseIf Len(uFrom) > 0 And Len(uTo) > 0 And StrComp(uFrom, uTo, vbTextCompare) <> 0 Then
                    ' Передача між підрозділами
                    If vOut > 0 Then qty = vOut Else qty = vIn
                    If qty > 0 And Not isSelectedSklad Then
                        If isTo Then OT1AddStat dictStat, dictMeta, key, 1, qty, catTo, sNote, True
                        If isFrom Then OT1AddStat dictStat, dictMeta, key, 2, qty, catFrom, sNote, False
                    End If
                End If
            End If
        End If

        If i Mod 500 = 0 Then
            pct = CSng(i / dataCount * 90)
            Call ProgressBar.Progress(pct)
        End If
    Next i

    Dim totalKeys As Long
    totalKeys = dictStat.count

    If totalKeys > 0 Then
        Dim out() As Variant
        Dim allKeys As Variant, parts() As String, m As Variant, st As Variant
        Dim k As Long
        Dim bal As Double
        ReDim out(1 To totalKeys, 1 To 8)
        allKeys = dictStat.Keys

        For k = 1 To totalKeys
            parts = Split(allKeys(k - 1), "||")
            m = dictMeta(allKeys(k - 1))
            st = dictStat(allKeys(k - 1))

            If isSelectedSklad Then
                ' Формула Складу: (Отримано + Повернено) - Видано
                bal = Round(CDbl(st(0)) + CDbl(st(2)) - CDbl(st(1)), 6)
            Else
                ' Формула Підрозділу: max(0, Видано - Повернено - Знищено)
                bal = Round(CDbl(st(1)) - CDbl(st(2)) - CDbl(st(3)), 6)
                If bal < 0 Then bal = 0
            End If

            out(k, 1) = k
            out(k, 2) = parts(1)
            out(k, 3) = OT1SafeNum(parts(2))
            out(k, 4) = bal
            out(k, 5) = m(1)
            out(k, 6) = m(0)
            out(k, 7) = parts(3)
            out(k, 8) = parts(0)
        Next k

        wsResiduse.Range("B8").Resize(totalKeys, 8).value = out
        wsResiduse.Range("B7:I" & (7 + totalKeys)).AutoFilter
    Else
        wsResiduse.Range("B7:I7").AutoFilter
    End If

    pct = 100
    Call ProgressBar.Progress(pct)

CleanExit:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Помилка " & Err.Number & ": " & Err.Description, vbCritical, "UpdateResiduseDetailed"
End Sub

Private Sub OT1AddStat(ByRef dict As Object, ByRef dictMeta As Object, _
                       ByVal key As String, ByVal idx As Long, ByVal qty As Double, _
                       ByVal cat As String, ByVal note As String, ByVal preferOverwrite As Boolean)
    Dim a As Variant
    If Not dict.exists(key) Then
        dict.Add key, Array(0#, 0#, 0#, 0#)
        dictMeta.Add key, Array(cat, note)
    ElseIf preferOverwrite Then
        dictMeta(key) = Array(cat, note)
    End If
    a = dict(key)
    a(idx) = CDbl(a(idx)) + qty
    dict(key) = a
End Sub

Private Function OT1IsSklad(ByVal u As String) As Boolean
    OT1IsSklad = (Left$(LCase$(Trim$(u)), 5) = "склад")
End Function

Private Function OT1IsWriteOff(ByVal u As String) As Boolean
    Dim t As String
    t = LCase$(Trim$(u))
    OT1IsWriteOff = (Len(t) = 0 Or InStr(1, t, "списан", vbTextCompare) > 0 Or InStr(1, t, "знищен", vbTextCompare) > 0)
End Function

Private Function OT1IsReturnToSklad(ByVal uFrom As String, ByVal docType As String, ByVal opType As String, ByVal dictInternal As Object) As Boolean
    If Len(uFrom) = 0 Then Exit Function
    If OT1IsSklad(uFrom) Then Exit Function
    If StrComp(uFrom, "А4219", vbTextCompare) = 0 Then Exit Function
    If InStr(1, docType, "акт приймання-передач", vbTextCompare) > 0 Then Exit Function
    If dictInternal.exists(uFrom) Or opType = "внутрішнє переміщення" Then
        OT1IsReturnToSklad = True
    End If
End Function

Private Function OT1Clean(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    s = Trim$(Replace(CStr(v), ChrW(160), " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    OT1Clean = s
End Function

Private Function OT1SafeNum(ByVal v As Variant) As Double
    Dim s As String, decSep As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
            OT1SafeNum = CDbl(v)
            Exit Function
    End Select
    s = Trim$(Replace(Replace(CStr(v), ChrW(160), ""), " ", ""))
    If Len(s) = 0 Then Exit Function
    decSep = Application.DecimalSeparator
    s = Replace(Replace(s, ".", decSep), ",", decSep)
    If IsNumeric(s) Then OT1SafeNum = CDbl(s)
End Function

Sub SaveResiduseOneUnit()
    ThisWorkbook.Sheets("Довідка по підрозділу").Copy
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
    wbNew.SaveAs fileName:=ThisWorkbook.Path & Application.PathSeparator & _
        CleanFileName(wbNew.Worksheets(1).Range("selectedUnit").value & _
        fileName & ".xlsx"), FileFormat:=xlOpenXMLWorkbook
    Application.DisplayAlerts = True

    MsgBox "Файл із довідкою збережено в папці з книгою.", vbInformation, ThisWorkbook.Path
End Sub

