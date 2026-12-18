Attribute VB_Name = "Reiduse2"
Option Explicit

Sub UpdateResiduseDetailedAll()
    Dim wb As Workbook
    Dim wsData As Worksheet, wsOutput As Worksheet
    Dim tbAllData As ListObject
    Dim dictInternal As Object, dictItemStat As Object, dictSkladMeta As Object
    Dim dictUnitStat As Object, dictUnitMeta As Object, d As Object
    Dim data As Variant
    Dim dataCount As Long, i As Long, k As Long, n As Long, totalSlots As Long
    Dim unitKey As Variant, allKeys As Variant
    Dim parts() As String, meta As Variant, st As Variant, uStat As Variant
    Dim out() As Variant
    Dim lastRowRes As Long
    Dim pct As Single

    Dim colFrom As Long, colTo As Long, colIn As Long, colOut As Long
    Dim colDocType As Long, colOp As Long
    Dim colCode As Long, colName As Long, colPrice As Long, colUnit As Long
    Dim colCat As Long, colCat3 As Long, colNote As Long, col11 As Long, col12 As Long

    Dim uFrom As String, uTo As String, docType As String, opType As String
    Dim skladName As String
    Dim catFrom As String, catTo As String
    Dim itemCode As String, itemName As String, itemPrice As String, itemUnit As String
    Dim itemNote As String, item11 As String, item12 As String
    Dim key As String, metaKey As String
    Dim vIn As Double, vOut As Double, qty As Double, v As Double

    Set wb = ThisWorkbook
    Set wsData = wb.Worksheets("����")
    Set wsOutput = wb.Worksheets("������� �� ���������2")
    Set tbAllData = wsData.ListObjects("AllData")

    If tbAllData.DataBodyRange Is Nothing Then
        MsgBox "� ������� AllData ���� �����.", vbExclamation, "������� �� ���������2"
        Exit Sub
    End If

    dataCount = tbAllData.ListRows.count

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    With tbAllData
        colFrom = .ListColumns("�����").Index
        colTo = .ListColumns("����").Index
        colIn = .ListColumns("�������").Index
        colOut = .ListColumns("������").Index
        colDocType = .ListColumns("��� ���������").Index
        colOp = .ListColumns("������� ����2").Index
        colCode = .ListColumns("��� ������������").Index
        colName = .ListColumns("������������").Index
        colPrice = .ListColumns("ֳ��").Index
        colUnit = .ListColumns("������� �����").Index
        colCat = .ListColumns("��������").Index
        ' ��������� ��������� ������� AA ("������� ����3")
        On Error Resume Next
        colCat3 = .ListColumns("������� ����3").Index
        If Err.Number <> 0 Then
            colCat3 = 0  ' ���� ������� ����, ������������ 0 �� ������
            Err.Clear
        End If
        On Error GoTo ErrHandler
        colNote = .ListColumns("�������").Index
        col11 = .ListColumns("���� 11").Index
        col12 = .ListColumns("���� 12").Index
    End With

    data = tbAllData.DataBodyRange.Value2
    skladName = "�����"

    ' ������ 1: �������� ��������
    Set dictInternal = CreateObject("Scripting.Dictionary")
    dictInternal.CompareMode = vbTextCompare

    For i = 1 To dataCount
        uFrom = R2Clean(data(i, colFrom))
        uTo = R2Clean(data(i, colTo))
        vOut = R2SafeNum(data(i, colOut))

        If R2IsSklad(uFrom) Then
            If skladName = "�����" And Len(uFrom) > 0 Then skladName = uFrom
            If vOut > 0 And Len(uTo) > 0 And Not R2IsSklad(uTo) And Not R2IsWriteOff(uTo) Then
                dictInternal(uTo) = True
            End If
        ElseIf R2IsWriteOff(uTo) And vOut > 0 And Len(uFrom) > 0 Then
            If Not R2IsSklad(uFrom) Then dictInternal(uFrom) = True
        End If
    Next i

    ' ������ 2: ��������� �� ��������� (Common.gs / Config.gs)
    Set dictItemStat = CreateObject("Scripting.Dictionary")
    dictItemStat.CompareMode = vbTextCompare
    Set dictSkladMeta = CreateObject("Scripting.Dictionary")
    dictSkladMeta.CompareMode = vbTextCompare
    Set dictUnitStat = CreateObject("Scripting.Dictionary")
    dictUnitStat.CompareMode = vbTextCompare
    Set dictUnitMeta = CreateObject("Scripting.Dictionary")
    dictUnitMeta.CompareMode = vbTextCompare

    For i = 1 To dataCount
        itemName = R2Clean(data(i, colName))
        If Len(itemName) > 0 Then
            uFrom = R2Clean(data(i, colFrom))
            uTo = R2Clean(data(i, colTo))
            vIn = R2SafeNum(data(i, colIn))
            vOut = R2SafeNum(data(i, colOut))
            docType = LCase$(R2Clean(data(i, colDocType)))
            opType = LCase$(R2Clean(data(i, colOp)))

            itemCode = R2Clean(data(i, colCode))
            itemPrice = CStr(R2SafeNum(data(i, colPrice)))
            itemUnit = R2Clean(data(i, colUnit))
            itemNote = R2Clean(data(i, colNote))
            item11 = R2Clean(data(i, col11))
            item12 = R2Clean(data(i, col12))

            catFrom = R2Clean(data(i, colCat))
            If colCat3 > 0 Then
                catTo = R2Clean(data(i, colCat3))
            Else
                catTo = ""
            End If
            If Len(catTo) = 0 Then catTo = catFrom

            ' ���� ��� ������� �� �������
            key = itemCode & "||" & itemName & "||" & itemPrice & "||" & itemUnit

            If R2IsWriteOff(uTo) Then
                ' ������ "�������": ��������� � ��������, �� ����� �� ������
                If vOut > 0 Then qty = vOut Else qty = vIn
                If qty > 0 And Len(uFrom) > 0 And Not R2IsSklad(uFrom) Then
                    R2AddUnitStat dictUnitStat, dictUnitMeta, uFrom, key, 2, qty, catFrom, itemNote, item11, item12, False
                End If

            ElseIf R2IsSklad(uFrom) And Not R2IsSklad(uTo) Then
                ' ������ "������"
                If vOut > 0 Then qty = vOut Else qty = vIn
                If qty > 0 Then
                    R2AddItemStat dictItemStat, dictSkladMeta, key, 1, qty, catFrom, itemNote, item11, item12, False
                    If Len(uTo) > 0 Then
                        R2AddUnitStat dictUnitStat, dictUnitMeta, uTo, key, 0, qty, catTo, itemNote, item11, item12, True
                    End If
                End If

            ElseIf R2IsSklad(uTo) And Not R2IsSklad(uFrom) Then
                ' ������ "���������" ��� "��������"
                If vIn > 0 Then qty = vIn Else qty = vOut
                If qty > 0 Then
                    If R2IsReturnToSklad(uFrom, docType, opType, dictInternal) Then
                        R2AddItemStat dictItemStat, dictSkladMeta, key, 2, qty, catTo, itemNote, item11, item12, True
                        R2AddUnitStat dictUnitStat, dictUnitMeta, uFrom, key, 1, qty, catFrom, itemNote, item11, item12, False
                    Else
                        R2AddItemStat dictItemStat, dictSkladMeta, key, 0, qty, catTo, itemNote, item11, item12, True
                    End If
                End If

            ElseIf Len(uFrom) > 0 And Len(uTo) > 0 And StrComp(uFrom, uTo, vbTextCompare) <> 0 Then
                ' �������� �� ����� ����������
                If vOut > 0 Then qty = vOut Else qty = vIn
                If qty > 0 Then
                    R2AddUnitStat dictUnitStat, dictUnitMeta, uFrom, key, 1, qty, catFrom, itemNote, item11, item12, False
                    R2AddUnitStat dictUnitStat, dictUnitMeta, uTo, key, 0, qty, catTo, itemNote, item11, item12, True
                End If
            End If
        End If

        If i Mod 500 = 0 Then
            pct = CSng(i / dataCount * 90)
            Call ProgressBar.Progress(pct)
        End If
    Next i

    ' ������ ����� ������ ������
    totalSlots = dictItemStat.count + 1
    For Each unitKey In dictUnitStat.keys
        Set d = dictUnitStat(unitKey)
        totalSlots = totalSlots + d.count
    Next unitKey

    ReDim out(1 To totalSlots, 1 To 14)
    n = 0

    ' 1) ������� �� �����: (�������� + ���������) - ������ > 0
    allKeys = dictItemStat.keys
    For k = 0 To dictItemStat.count - 1
        st = dictItemStat(allKeys(k))
        v = Round(CDbl(st(0)) + CDbl(st(2)) - CDbl(st(1)), 6)
        If v > 0 Then
            parts = Split(allKeys(k), "||")
            If dictSkladMeta.exists(allKeys(k)) Then
                meta = dictSkladMeta(allKeys(k))
            Else
                meta = Array("", "", "", "")
            End If
            n = n + 1
            out(n, 1) = n
            out(n, 2) = parts(1)
            out(n, 3) = R2SafeNum(parts(2))
            out(n, 4) = v
            out(n, 5) = meta(1)
            out(n, 6) = meta(0)
            out(n, 7) = parts(3)
            out(n, 8) = parts(0)
            out(n, 10) = meta(2)
            out(n, 11) = meta(3)
            out(n, 12) = skladName
            out(n, 13) = R2SafeNum(parts(2)) * v
            out(n, 14) = parts(1) & ", �. " & parts(2) & ", ���: " & _
                         v & " " & parts(3) & " " & skladName & ", �� " & meta(1) & _
                         ", ��� " & meta(0) & ", �.� " & parts(0)
        End If
    Next k

    ' 2) ������� �� ���������: max(0, ������ - ��������� - �������) > 0
    For Each unitKey In dictUnitStat.keys
        If Not R2IsWriteOff(CStr(unitKey)) And Not R2IsSklad(CStr(unitKey)) Then
            Set d = dictUnitStat(unitKey)
            allKeys = d.keys
            For k = 0 To d.count - 1
                uStat = d(allKeys(k))
                v = Round(CDbl(uStat(0)) - CDbl(uStat(1)) - CDbl(uStat(2)), 6)
                If v > 0 Then
                    parts = Split(allKeys(k), "||")
                    metaKey = CStr(unitKey) & "||" & CStr(allKeys(k))
                    If dictUnitMeta.exists(metaKey) Then
                        meta = dictUnitMeta(metaKey)
                    Else
                        meta = Array("", "", "", "")
                    End If

                    n = n + 1
                    out(n, 1) = n
                    out(n, 2) = parts(1)
                    out(n, 3) = R2SafeNum(parts(2))
                    out(n, 4) = v
                    out(n, 5) = meta(1)
                    out(n, 6) = meta(0)
                    out(n, 7) = parts(3)
                    out(n, 8) = parts(0)
                    out(n, 10) = meta(2)
                    out(n, 11) = meta(3)
                    out(n, 12) = CStr(unitKey)
                    out(n, 13) = R2SafeNum(parts(2)) * v
                    out(n, 14) = parts(1) & ", �. " & parts(2) & ", ���: " & _
                                 v & " " & parts(3) & " " & unitKey & ", �� " & meta(1) & _
                                 ", ��� " & meta(0) & ", �.� " & parts(0)
                End If
            Next k
        End If
    Next unitKey

    If wsOutput.AutoFilterMode Then wsOutput.AutoFilterMode = False
    wsOutput.Cells.ClearContents

    With wsOutput
        .Cells(2, 1).value = "�"
        .Cells(2, 2).value = "������������"
        .Cells(2, 3).value = "ֳ��"
        .Cells(2, 4).value = "�������"
        .Cells(2, 5).value = "�������"
        .Cells(2, 6).value = "��������"
        .Cells(2, 7).value = "������� �����"
        .Cells(2, 8).value = "��� ������������"
        .Cells(2, 9).value = "���� 10"
        .Cells(2, 10).value = "���� 11"
        .Cells(2, 11).value = "���� 12"
        .Cells(2, 12).value = "ϳ������"
        .Cells(2, 13).value = "���� (���� � �������)"
    End With

    If n > 0 Then
        wsOutput.Range("A3").Resize(n, 14).value = out
        lastRowRes = 2 + n
    Else
        lastRowRes = 3
    End If

    wsOutput.Range("A2:M" & lastRowRes).AutoFilter

    On Error Resume Next
    wsOutput.Range("RngSumRes").Formula = "=SUBTOTAL(9,M3:M" & lastRowRes & ")"
    wsOutput.Range("RngTotalRes").value = "������:"
    Err.Clear
    On Error GoTo ErrHandler

    pct = 100
    Call ProgressBar.Progress(pct)

CleanExit:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "��������� ������� ���������! �������: " & n, vbInformation, "������� �� ���������2"
    Exit Sub

ErrHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "������� " & Err.Number & ": " & Err.Description, vbCritical, "UpdateResiduseDetailedAll"
End Sub

Private Sub R2AddItemStat(ByRef dict As Object, ByRef dictMeta As Object, _
                          ByVal key As String, ByVal idx As Long, ByVal qty As Double, _
                          ByVal cat As String, ByVal note As String, ByVal p11 As String, ByVal p12 As String, _
                          ByVal preferOverwrite As Boolean)
    Dim a As Variant
    If Not dict.exists(key) Then
        dict.Add key, Array(0#, 0#, 0#)
        dictMeta.Add key, Array(cat, note, p11, p12)
    ElseIf preferOverwrite Then
        dictMeta(key) = Array(cat, note, p11, p12)
    End If
    a = dict(key)
    a(idx) = CDbl(a(idx)) + qty
    dict(key) = a
End Sub

Private Sub R2AddUnitStat(ByRef dictUnits As Object, ByRef dictMeta As Object, _
                          ByVal unitName As String, ByVal key As String, ByVal idx As Long, ByVal qty As Double, _
                          ByVal cat As String, ByVal note As String, ByVal p11 As String, ByVal p12 As String, _
                          ByVal preferOverwrite As Boolean)
    Dim d As Object
    Dim a As Variant
    Dim metaKey As String
    If Not dictUnits.exists(unitName) Then
        Set d = CreateObject("Scripting.Dictionary")
        d.CompareMode = vbTextCompare
        dictUnits.Add unitName, d
    Else
        Set d = dictUnits(unitName)
    End If
    If Not d.exists(key) Then d.Add key, Array(0#, 0#, 0#)
    a = d(key)
    a(idx) = CDbl(a(idx)) + qty
    d(key) = a

    metaKey = unitName & "||" & key
    If Not dictMeta.exists(metaKey) Or preferOverwrite Then
        dictMeta(metaKey) = Array(cat, note, p11, p12)
    End If
End Sub

Private Function R2IsSklad(ByVal u As String) As Boolean
    R2IsSklad = (Left$(LCase$(Trim$(u)), 5) = "�����")
End Function

Private Function R2IsWriteOff(ByVal u As String) As Boolean
    Dim t As String
    t = LCase$(Trim$(u))
    R2IsWriteOff = (Len(t) = 0 Or InStr(1, t, "������", vbTextCompare) > 0 Or InStr(1, t, "������", vbTextCompare) > 0)
End Function

Private Function R2IsReturnToSklad(ByVal uFrom As String, ByVal docType As String, ByVal opType As String, ByVal dictInternal As Object) As Boolean
    If Len(uFrom) = 0 Then Exit Function
    If R2IsSklad(uFrom) Then Exit Function
    If StrComp(uFrom, "�4219", vbTextCompare) = 0 Then Exit Function
    If InStr(1, docType, "��� ���������-�������", vbTextCompare) > 0 Then Exit Function
    If dictInternal.exists(uFrom) Or opType = "�������� ����������" Then
        R2IsReturnToSklad = True
    End If
End Function

Private Function R2Clean(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    s = Trim$(Replace(CStr(v), ChrW(160), " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    R2Clean = s
End Function

Private Function R2SafeNum(ByVal v As Variant) As Double
    Dim s As String, decSep As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
            R2SafeNum = CDbl(v)
            Exit Function
    End Select
    s = Trim$(Replace(Replace(CStr(v), ChrW(160), ""), " ", ""))
    If Len(s) = 0 Then Exit Function
    decSep = Application.DecimalSeparator
    s = Replace(Replace(s, ".", decSep), ",", decSep)
    If IsNumeric(s) Then R2SafeNum = CDbl(s)
End Function

