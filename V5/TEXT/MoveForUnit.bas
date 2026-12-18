Attribute VB_Name = "MoveForUnit"
Option Explicit

Private Const CLR_SKLAD As Long = 5287936           ' �����-�������
Private Const CLR_SKLAD_BG As Long = 14548957       ' �����-�������
Private Const CLR_VYDACHA As Long = 14120960        ' �����
Private Const CLR_VYDACHA_BG As Long = 16247774     ' �����-�����
Private Const CLR_POVERNENNYA As Long = 33023       ' ������������
Private Const CLR_POVERNENNYA_BG As Long = 14740991 ' �����-������������
Private Const CLR_ZNYSHCHENO As Long = 255          ' ��������
Private Const CLR_ZNYSHCHENO_BG As Long = 15132415  ' �����-��������

Sub MoveUnitGoods()

    Dim wbAllData As Workbook
    Dim wsAllData As Worksheet
    Dim wsMove As Worksheet
    Dim tbAllData As ListObject

    Set wbAllData = ThisWorkbook
    Set wsAllData = wbAllData.Worksheets("����")
    Set tbAllData = wsAllData.ListObjects("AllData")
    Set wsMove = wbAllData.Worksheets("��� �� ��������")

    If tbAllData.DataBodyRange Is Nothing Then
        MsgBox "� ������� AllData ���� �����.", vbExclamation, "��� �� ��������"
        Exit Sub
    End If

    Dim data As Variant
    Dim dataCount As Long, i As Long
    Dim colFrom As Long, colTo As Long, colOp As Long
    Dim colIn As Long, colOut As Long, colName As Long, colDocDate As Long
    Dim colCode As Long, colPrice As Long, colUnit As Long, colCat As Long, colCat3 As Long
    Dim colNote As Long, colDocType As Long, colDocNum As Long
    Dim colMvoFrom As Long, colMvoTo As Long, colBasis As Long, colField10 As Long

    With tbAllData
        colFrom = .ListColumns("�����").Index
        colTo = .ListColumns("����").Index
        colOp = .ListColumns("������� ����2").Index
        colIn = .ListColumns("�������").Index
        colOut = .ListColumns("������").Index
        colName = .ListColumns("������������").Index
        colDocDate = .ListColumns("���� ���������").Index
        colCode = .ListColumns("��� ������������").Index
        colPrice = .ListColumns("ֳ��").Index
        colUnit = .ListColumns("������� �����").Index
        colCat = .ListColumns("��������").Index
        colCat3 = .ListColumns("������� ����3").Index
        colNote = .ListColumns("�������").Index
        colDocType = .ListColumns("��� ���������").Index
        colDocNum = .ListColumns("� ���������").Index
        colMvoFrom = .ListColumns("��� �����").Index
        colMvoTo = .ListColumns("��� ����").Index
        colBasis = MvColIndex(tbAllData, "ϳ������", 12)
        colField10 = MvColIndex(tbAllData, "���� 10", 22)
    End With

    data = tbAllData.DataBodyRange.Value2
    dataCount = UBound(data, 1)

    ' ������ 1: ��������� �������� + �������� ��������
    Dim dictUnits As Object, dictInternal As Object
    Set dictUnits = CreateObject("Scripting.Dictionary")
    dictUnits.CompareMode = vbTextCompare
    Set dictInternal = CreateObject("Scripting.Dictionary")
    dictInternal.CompareMode = vbTextCompare

    Dim uFrom As String, uTo As String, vOut As Double
    For i = 1 To dataCount
        uFrom = MvClean(data(i, colFrom))
        uTo = MvClean(data(i, colTo))
        vOut = MvSafeNum(data(i, colOut))

        If Len(uFrom) > 0 And Not MvIsWriteOff(uFrom) Then
            If Not dictUnits.exists(uFrom) Then dictUnits.Add uFrom, Nothing
        End If
        If Len(uTo) > 0 And Not MvIsWriteOff(uTo) Then
            If Not dictUnits.exists(uTo) Then dictUnits.Add uTo, Nothing
        End If

        If MvIsSklad(uFrom) And vOut > 0 And Len(uTo) > 0 Then
            If Not MvIsSklad(uTo) And Not MvIsWriteOff(uTo) Then
                dictInternal(uTo) = True
            End If
        ElseIf MvIsWriteOff(uTo) And vOut > 0 And Len(uFrom) > 0 Then
            If Not MvIsSklad(uFrom) Then
                dictInternal(uFrom) = True
            End If
        End If
    Next i

    If dictUnits.count = 0 Then
        MsgBox "� ��� ���� ��������.", vbExclamation, "��� �� ��������"
        Exit Sub
    End If

    Dim unitArr() As Variant
    Dim unitKey As Variant
    ReDim unitArr(1 To dictUnits.count, 1 To 1)
    i = 1
    For Each unitKey In dictUnits.keys
        unitArr(i, 1) = unitKey
        i = i + 1
    Next unitKey

    Dim frm As UserForm1
    Set frm = New UserForm1
    frm.Caption = "������� �������"
    frm.ListData = unitArr
    frm.show

    Dim selectedUnit As String
    If frm.ListBox1.ListIndex <> -1 Then
        selectedUnit = MvClean(frm.ListBox1.value)
        Unload frm
    Else
        Unload frm
        MsgBox "ϳ������ �� �������!", vbExclamation, "��� �� ��������"
        Exit Sub
    End If

    Dim startDate As Date, endDate As Date
    On Error Resume Next
    startDate = CDate(InputBox("������ ���� ������� ������ � ������ ��.��.����", "���� � (�������)", Date))
    endDate = CDate(InputBox("������ ���� ���� ������ � ������ ��.��.����", "���� �� (�������)", Date))
    On Error GoTo 0

    wsMove.Range("moveUnit").value = selectedUnit
    wsMove.Range("CreateDate").value = Date
    wsMove.Range("periodMove").value = _
        IIf(startDate = 0, "� (�� ��������������)", "� " & Format$(startDate, "dd.mm.yyyy")) & " " & _
        IIf(endDate = 0, "�� (�� ��������������)", "�� " & Format$(endDate, "dd.mm.yyyy"))

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    If wsMove.AutoFilterMode Then wsMove.AutoFilterMode = False
    wsMove.Rows("4:" & wsMove.Rows.count).Clear

    With wsMove
        .Cells(4, 1).value = "����"
        .Cells(4, 2).value = "������������"
        .Cells(4, 3).value = "������"
        .Cells(4, 4).value = "��� ������������"
        .Cells(4, 5).value = "������� �����"
        .Cells(4, 6).value = "ֳ��"
        .Cells(4, 7).value = "��������"
        .Cells(4, 8).value = "�������"
        .Cells(4, 9).value = "������"
        .Cells(4, 10).value = "�����"
        .Cells(4, 11).value = "����"
        .Cells(4, 12).value = "��� �����"
        .Cells(4, 13).value = "��� ����"
        .Cells(4, 14).value = "��� ���������"
        .Cells(4, 15).value = "� ���������"
        .Cells(4, 16).value = "ϳ������"
        .Cells(4, 17).value = "�������"
    End With

    Dim out() As Variant
    ReDim out(1 To dataCount, 1 To 17)
    Dim n As Long
    n = 0

    Dim rowDate As Date, hasDate As Boolean
    Dim isFrom As Boolean, isTo As Boolean
    Dim statusText As String, catVal As String, docType As String, opType As String
    Dim vIn As Double

    For i = 1 To dataCount
        uFrom = MvClean(data(i, colFrom))
        uTo = MvClean(data(i, colTo))

        isFrom = (StrComp(uFrom, selectedUnit, vbTextCompare) = 0)
        isTo = (StrComp(uTo, selectedUnit, vbTextCompare) = 0)
        If Not (isFrom Or isTo) Then GoTo NextMoveRow

        hasDate = MvTryDate(data(i, colDocDate), rowDate)
        If hasDate Then
            If startDate <> 0 And rowDate < startDate Then GoTo NextMoveRow
            If endDate <> 0 And rowDate > endDate Then GoTo NextMoveRow
        End If

        docType = LCase$(MvClean(data(i, colDocType)))
        opType = LCase$(MvClean(data(i, colOp)))
        vIn = MvSafeNum(data(i, colIn))
        vOut = MvSafeNum(data(i, colOut))

        ' ����� ������-��������� ������������ �������
        If MvIsWriteOff(uTo) Then
            statusText = "�������"
        ElseIf MvIsSklad(uFrom) And Not MvIsSklad(uTo) Then
            statusText = "������"
        ElseIf MvIsSklad(uTo) And Not MvIsSklad(uFrom) Then
            If MvIsReturnToSklad(uFrom, docType, opType, dictInternal) Then
                statusText = "����������"
            Else
                statusText = "�����"
            End If
        Else
            statusText = IIf(isTo, "������", "����������")
        End If

        If isTo Then
            catVal = MvClean(data(i, colCat3))
            If Len(catVal) = 0 Then catVal = MvClean(data(i, colCat))
        Else
            catVal = MvClean(data(i, colCat))
        End If

        n = n + 1
        If hasDate Then
            out(n, 1) = rowDate
        Else
            out(n, 1) = data(i, colDocDate)
        End If
        out(n, 2) = MvClean(data(i, colName))
        out(n, 3) = statusText
        out(n, 4) = MvClean(data(i, colCode))
        out(n, 5) = MvClean(data(i, colUnit))
        out(n, 6) = MvSafeNum(data(i, colPrice))
        out(n, 7) = catVal
        If vIn <> 0 Then out(n, 8) = vIn
        If vOut <> 0 Then out(n, 9) = vOut
        out(n, 10) = uFrom
        out(n, 11) = uTo
        out(n, 12) = MvClean(data(i, colMvoFrom))
        out(n, 13) = MvClean(data(i, colMvoTo))
        out(n, 14) = MvClean(data(i, colDocType))
        out(n, 15) = MvClean(data(i, colDocNum))
        out(n, 16) = MvClean(data(i, colBasis))
        out(n, 17) = MvClean(data(i, colField10))  ' ���� 10 (������� V) � ������� Q
NextMoveRow:
    Next i

    Dim lastRow As Long, lastCol As Long, r As Long
    Dim cellStatus As String
    Dim rowRange As Range
    lastCol = 17
    lastRow = 4 + n

    If n > 0 Then
        wsMove.Range("A5").Resize(n, lastCol).value = out
        wsMove.Range(wsMove.Cells(5, 1), wsMove.Cells(lastRow, 1)).NumberFormat = "dd.mm.yyyy"
    End If

    FormatMoveTable wsMove, lastRow, lastCol

    For r = 5 To lastRow
        cellStatus = CStr(wsMove.Cells(r, 3).value)
        Set rowRange = wsMove.Range(wsMove.Cells(r, 1), wsMove.Cells(r, lastCol))

        Select Case cellStatus
            Case "�����"
                rowRange.Interior.Color = CLR_SKLAD_BG
                wsMove.Cells(r, 3).Font.Color = CLR_SKLAD
                wsMove.Cells(r, 3).Font.Bold = True
            Case "������"
                rowRange.Interior.Color = CLR_VYDACHA_BG
                wsMove.Cells(r, 3).Font.Color = CLR_VYDACHA
                wsMove.Cells(r, 3).Font.Bold = True
            Case "����������"
                rowRange.Interior.Color = CLR_POVERNENNYA_BG
                wsMove.Cells(r, 3).Font.Color = CLR_POVERNENNYA
                wsMove.Cells(r, 3).Font.Bold = True
            Case "�������"
                rowRange.Interior.Color = CLR_ZNYSHCHENO_BG
                wsMove.Cells(r, 3).Font.Color = CLR_ZNYSHCHENO
                wsMove.Cells(r, 3).Font.Bold = True
        End Select
    Next r

    wsMove.Range(wsMove.Cells(4, 1), wsMove.Cells(lastRow, lastCol)).AutoFilter

CleanExit:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "������� " & Err.Number & ": " & Err.Description, vbCritical, "MoveUnitGoods"
End Sub

Private Sub FormatMoveTable(ByVal ws As Worksheet, ByVal lastRow As Long, ByVal lastCol As Long)
    Dim rngHeader As Range, rngData As Range, rngAll As Range
    Dim c As Long

    Set rngHeader = ws.Range(ws.Cells(4, 1), ws.Cells(4, lastCol))
    If lastRow >= 5 Then
        Set rngData = ws.Range(ws.Cells(5, 1), ws.Cells(lastRow, lastCol))
        Set rngAll = ws.Range(ws.Cells(4, 1), ws.Cells(lastRow, lastCol))
    Else
        Set rngAll = rngHeader
    End If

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

    If lastRow >= 5 Then
        With rngData
            .Font.name = "Calibri"
            .Font.Size = 10
            .VerticalAlignment = xlCenter
        End With
        ws.Range(ws.Cells(5, 6), ws.Cells(lastRow, 6)).NumberFormat = "#,##0.00"
        ws.Range(ws.Cells(5, 8), ws.Cells(lastRow, 9)).NumberFormat = "#,##0.###"
    End If

    With rngAll.Borders
        .LineStyle = xlContinuous
        .Color = RGB(191, 191, 191)
        .Weight = xlThin
    End With
    rngHeader.Borders(xlEdgeBottom).Weight = xlMedium
    rngHeader.Borders(xlEdgeBottom).Color = RGB(31, 78, 120)

    For c = 1 To lastCol
        ws.Columns(c).AutoFit
        If ws.Columns(c).ColumnWidth < 10 Then ws.Columns(c).ColumnWidth = 10
        If ws.Columns(c).ColumnWidth > 30 Then ws.Columns(c).ColumnWidth = 30
    Next c
    ws.Columns(2).ColumnWidth = 35
End Sub

Private Function MvIsSklad(ByVal u As String) As Boolean
    MvIsSklad = (Left$(LCase$(Trim$(u)), 5) = "�����")
End Function

Private Function MvIsWriteOff(ByVal u As String) As Boolean
    Dim t As String
    t = LCase$(Trim$(u))
    MvIsWriteOff = (InStr(1, t, "������", vbTextCompare) > 0 Or InStr(1, t, "������", vbTextCompare) > 0)
End Function

Private Function MvIsReturnToSklad(ByVal uFrom As String, ByVal docType As String, ByVal opType As String, ByVal dictInternal As Object) As Boolean
    If Len(uFrom) = 0 Then Exit Function
    If MvIsSklad(uFrom) Then Exit Function
    If StrComp(uFrom, "�4219", vbTextCompare) = 0 Then Exit Function
    If InStr(1, docType, "��� ���������-�������", vbTextCompare) > 0 Then Exit Function
    If dictInternal.exists(uFrom) Or opType = "�������� ����������" Then
        MvIsReturnToSklad = True
    End If
End Function

Private Function MvColIndex(ByVal tb As ListObject, ByVal colName As String, ByVal fallbackIdx As Long) As Long
    Dim lc As ListColumn
    On Error Resume Next
    MvColIndex = tb.ListColumns(colName).Index
    On Error GoTo 0
    If MvColIndex > 0 Then Exit Function

    For Each lc In tb.ListColumns
        If InStr(1, lc.name, colName, vbTextCompare) > 0 Then
            MvColIndex = lc.Index
            Exit Function
        End If
    Next lc

    MvColIndex = fallbackIdx
End Function

Private Function MvClean(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    s = Trim$(Replace(CStr(v), ChrW(160), " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    MvClean = s
End Function

Private Function MvSafeNum(ByVal v As Variant) As Double
    Dim s As String, decSep As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
            MvSafeNum = CDbl(v)
            Exit Function
    End Select
    s = Trim$(Replace(Replace(CStr(v), ChrW(160), ""), " ", ""))
    If Len(s) = 0 Then Exit Function
    decSep = Application.DecimalSeparator
    s = Replace(Replace(s, ".", decSep), ",", decSep)
    If IsNumeric(s) Then MvSafeNum = CDbl(s)
End Function

Private Function MvTryDate(ByVal v As Variant, ByRef d As Date) As Boolean
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        d = CDate(v)
        MvTryDate = True
    ElseIf IsNumeric(v) Then
        If CDbl(v) > 0 And CDbl(v) < 2958466 Then
            d = CDate(CDbl(v))
            MvTryDate = True
        End If
    ElseIf IsDate(v) Then
        d = CDate(v)
        MvTryDate = True
    End If
End Function

Sub SaveMoveUnitGoods()
    ThisWorkbook.Sheets("��� �� ��������").Copy
    Dim wbNew As Workbook
    Dim shp As Shape
    Dim fileName As String

    Set wbNew = ActiveWorkbook
    For Each shp In wbNew.Worksheets(1).Shapes
        shp.Delete
    Next shp

    fileName = ", ��� ����� ������ �� " & wbNew.Worksheets(1).Range("CreateDate").value

    Application.DisplayAlerts = False
    wbNew.SaveAs fileName:=ThisWorkbook.Path & Application.PathSeparator & _
        CleanFileName(wbNew.Worksheets(1).Range("moveUnit").value & _
        fileName & ".xlsx"), FileFormat:=xlOpenXMLWorkbook
    Application.DisplayAlerts = True

    MsgBox "���� �� ����� ����� ��������� � ����� � ������.", vbInformation, ThisWorkbook.Path
End Sub

