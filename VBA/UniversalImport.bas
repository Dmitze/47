Attribute VB_Name = "UniversalImport"
Option Explicit

'===============================================================================
' ������: UniversalImport
' �����������: ������������� �������� ������ ��������� ��������� (.xls*)
'              �� ������������ ������� "����" (������� AllData) �� "���� ������".
' ���������: Windows-1251 (CP1251)
'===============================================================================

Public Sub UnivImport()
    Dim sFolder As String

    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "������ ����� � ����������� ��� �������"
        .AllowMultiSelect = False
        If .show = False Then Exit Sub
        sFolder = .SelectedItems(1)
    End With

    Call UnivImportFolder(sFolder, False)
End Sub

Public Function UnivImportFolder(ByVal sFolder As String, Optional ByVal silent As Boolean = False) As Long
    Dim wbAllData As Workbook
    Dim wsAllData As Worksheet
    Dim tbAllData As ListObject
    Dim wbActualDoc As Workbook
    Dim wsActualDoc As Worksheet

    Dim sFiles As String
    Dim importedCount As Long
    Dim prevAskLinks As Boolean
    Dim prevAlerts As Boolean
    Dim prevScreen As Boolean

    Dim Executor As String, FromUnit As String, fromMRP As String, toMRP As String, toUnit As String
    Dim Number As String, NumberClear As String, DateDoc As Date, NumberBasis As String
    Dim NameThings As String, MensureThings As String, QuantityThings As Double
    Dim CategoryThings As String, CategoryThingsTo As String, ItemNumber As String
    Dim note As String, Note1 As String, Note2 As String, Note3 As String
    Dim TimeInv As Variant, price As Double, Service As String, Content As String
    Dim ContentAdd As String, InputDate As Date, typeDoc As String

    Dim RangeToSearch As Range
    Dim ArrDoc() As Variant
    Dim ArrSizeX As Long, ArrSizeY As Long
    Dim arrRow As Long
    Dim structureDoc As String
    Dim tbActual As ListObject
    Dim DocRow As Range, WOffRow As Range, InvRow As Range, cell As Range
    Dim InvFields As Range
    Dim opKindInv As String, legacyOp As String
    Dim sTmpNum As String, chPos As Long, bufNum As String

    Dim wsAllRequest As Worksheet
    Dim tbAllRequests As ListObject
    Dim signerRequest As String
    Dim isRequestDoc As Boolean

    Dim OldName As String, oldPath As String

    Set wbAllData = ThisWorkbook
    Set wsAllData = wbAllData.Worksheets("����")
    Set tbAllData = wsAllData.ListObjects("AllData")

    If Len(Trim$(sFolder)) = 0 Then Exit Function
    If Right$(sFolder, 1) <> Application.PathSeparator Then
        sFolder = sFolder & Application.PathSeparator
    End If

    prevAskLinks = Application.AskToUpdateLinks
    prevAlerts = Application.DisplayAlerts
    prevScreen = Application.ScreenUpdating

    On Error GoTo ErrHandler
    Application.AskToUpdateLinks = False
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False

    On Error Resume Next
    If wsAllData.FilterMode Then wsAllData.ShowAllData
    On Error GoTo ErrHandler

    sFiles = Dir(sFolder & "*.xls*")

    Do While sFiles <> vbNullString
        If Left$(sFiles, 2) = "+ " Or Left$(sFiles, 2) = "~$" Then GoTo nextFile

        Set wbActualDoc = Workbooks.Open(fileName:=sFolder & sFiles, UpdateLinks:=0, ReadOnly:=False)
        Set wsActualDoc = wbActualDoc.Worksheets(1)

        Executor = vbNullString: FromUnit = vbNullString: fromMRP = vbNullString
        toMRP = vbNullString: toUnit = vbNullString: Number = vbNullString
        NumberClear = vbNullString: DateDoc = Date: NumberBasis = vbNullString
        NameThings = vbNullString: MensureThings = vbNullString: QuantityThings = 0#
        CategoryThings = vbNullString: CategoryThingsTo = vbNullString: ItemNumber = vbNullString
        note = vbNullString: Note1 = vbNullString: Note2 = vbNullString: Note3 = vbNullString
        TimeInv = vbNullString: price = 0#: Service = vbNullString
        Content = vbNullString: ContentAdd = vbNullString: InputDate = Date: typeDoc = vbNullString
        ArrSizeX = 0: ArrSizeY = 0: isRequestDoc = False

        If tbAllData.DataBodyRange Is Nothing Then
            Set RangeToSearch = Nothing
        Else
            Set RangeToSearch = tbAllData.ListColumns(14).DataBodyRange
        End If

        structureDoc = UICleanStr(wsActualDoc.Range("Z1").value)

        Select Case structureDoc
            '*******************************************************************
            Case "WriteOff431"
                Number = UIReadText(wsActualDoc, "numberWOff")
                If UIConfirmSkipDuplicate(Number, RangeToSearch, "�������� ����", "��������", silent) Then GoTo nextDoc

                NumberClear = UIReadText(wsActualDoc, "clearNumberWOff")
                Service = UIReadText(wsActualDoc, "Service")
                typeDoc = UIReadText(wsActualDoc, "typeDoc")
                InputDate = Date
                Executor = UIReadText(wsActualDoc, "executor")
                toUnit = UIReadText(wsActualDoc, "WriteOff")
                Content = UIReadText(wsActualDoc, "rngTypeOperation")
                ContentAdd = UIReadText(wsActualDoc, "ContentInvAdd431_WO")
                fromMRP = UIReadText(wsActualDoc, "MRP")
                toMRP = toUnit
                FromUnit = UIReadText(wsActualDoc, "fromUnit")
                DateDoc = UIReadDate(wsActualDoc, "DateWOff")

                Set tbActual = wsActualDoc.ListObjects("tbWriteOff")
                If tbActual.DataBodyRange Is Nothing Then GoTo nextDoc
                ArrSizeX = tbAllData.ListColumns.count
                ArrSizeY = 0
                For Each WOffRow In tbActual.DataBodyRange.Rows
                    If Len(UICleanStr(wsActualDoc.Cells(WOffRow.Row, 2).value)) > 0 Then ArrSizeY = ArrSizeY + 1
                Next WOffRow
                If ArrSizeY = 0 Then GoTo nextDoc
                ReDim ArrDoc(1 To ArrSizeY, 1 To ArrSizeX)

                arrRow = 1
                For Each WOffRow In tbActual.DataBodyRange.Rows
                    NameThings = UICleanStr(wsActualDoc.Cells(WOffRow.Row, 2).value)
                    If Len(NameThings) > 0 Then
                        MensureThings = UICleanStr(wsActualDoc.Cells(WOffRow.Row, 4).value)
                        QuantityThings = UISafeNum(wsActualDoc.Cells(WOffRow.Row, 5).value)
                        ItemNumber = UICleanStr(wsActualDoc.Cells(WOffRow.Row, 3).value)
                        NumberBasis = UICleanStr(wsActualDoc.Cells(WOffRow.Row, 8).value)
                        price = UISafeNum(wsActualDoc.Cells(WOffRow.Row, 6).value)
                        note = UICleanStr(wsActualDoc.Cells(WOffRow.Row, 10).value)
                        CategoryThings = UICleanStr(wsActualDoc.Cells(WOffRow.Row, 11).value)
                        CategoryThingsTo = UICleanStr(wsActualDoc.Cells(WOffRow.Row, 12).value)
                        Note1 = ContentAdd
                        Note2 = UICleanStr(wsActualDoc.Cells(WOffRow.Row, 14).value)
                        Note3 = UICleanStr(wsActualDoc.Cells(WOffRow.Row, 15).value)

                        UIFillAllDataRow ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                            0#, QuantityThings, False, True, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, _
                            DateDoc, Number, NumberClear, note, Executor, ItemNumber, vbNullString, price, _
                            Service, Note1, Note2, Note3, typeDoc, Content, CategoryThingsTo
                        arrRow = arrRow + 1
                    End If
                Next WOffRow

            '*******************************************************************
            Case "WriteOff81"
                Number = UIReadText(wsActualDoc, "NumberWOff81")
                If UIConfirmSkipDuplicate(Number, RangeToSearch, "�������� � ����� ������� � � ���", "��������", silent) Then GoTo nextDoc

                Service = UIReadText(wsActualDoc, "ServiceWOff81")
                Content = UIReadText(wsActualDoc, "ContentWOff81")
                ContentAdd = UIReadText(wsActualDoc, "ContentInvAdd81_WO")
                typeDoc = UIReadText(wsActualDoc, "typeDoc81")
                InputDate = Date
                Executor = UIReadText(wsActualDoc, "ExecutorWOff81")
                FromUnit = UIReadText(wsActualDoc, "FromUnitWOff81")
                toUnit = UIReadText(wsActualDoc, "toUnitWOff81")
                fromMRP = UIReadText(wsActualDoc, "MRPWOff81")
                toMRP = toUnit
                DateDoc = UIReadDate(wsActualDoc, "DateWOff81")
                NumberBasis = UIReadText(wsActualDoc, "basisWOff81")

                Set tbActual = wsActualDoc.ListObjects("tbWriteOff81")
                If tbActual.DataBodyRange Is Nothing Then GoTo nextDoc
                ArrSizeX = tbAllData.ListColumns.count
                ArrSizeY = 0
                For Each DocRow In tbActual.DataBodyRange.Rows
                    If Len(UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)) > 0 Then ArrSizeY = ArrSizeY + 1
                Next DocRow
                If ArrSizeY = 0 Then GoTo nextDoc
                ReDim ArrDoc(1 To ArrSizeY, 1 To ArrSizeX)

                arrRow = 1
                For Each DocRow In tbActual.DataBodyRange.Rows
                    NameThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)
                    If Len(NameThings) > 0 Then
                        MensureThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 4).value)
                        QuantityThings = UISafeNum(wsActualDoc.Cells(DocRow.Row, 5).value)
                        ItemNumber = UICleanStr(wsActualDoc.Cells(DocRow.Row, 3).value)
                        price = UISafeNum(wsActualDoc.Cells(DocRow.Row, 6).value)
                        note = UICleanStr(wsActualDoc.Cells(DocRow.Row, 9).value)
                        Note1 = ContentAdd
                        Note2 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 13).value)
                        Note3 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 14).value)
                        CategoryThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 10).value)
                        CategoryThingsTo = UICleanStr(wsActualDoc.Cells(DocRow.Row, 11).value)

                        UIFillByContent ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                            QuantityThings, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, DateDoc, Number, _
                            NumberClear, note, Executor, ItemNumber, vbNullString, price, Service, Note1, Note2, Note3, _
                            typeDoc, Content, CategoryThingsTo
                        arrRow = arrRow + 1
                    End If
                Next DocRow

            '*******************************************************************
            Case "Inv431"
                Number = UIReadText(wsActualDoc, "NumberInv431")
                If UIConfirmSkipDuplicate(Number, RangeToSearch, "�������� � ����� ������� � � ���", "��������", silent) Then GoTo nextDoc

                Service = UIReadText(wsActualDoc, "ServiceInv431")
                Content = UIReadText(wsActualDoc, "ContentInv431")
                ContentAdd = UIReadText(wsActualDoc, "ContentInvAdd431")
                typeDoc = UIReadText(wsActualDoc, "typeDocInv431")
                InputDate = Date
                Executor = UIReadText(wsActualDoc, "ExecutorInv431")
                FromUnit = UIReadText(wsActualDoc, "FromUnitInv431")
                toUnit = UIReadText(wsActualDoc, "toUnitInv431")
                fromMRP = UIReadText(wsActualDoc, "MRPInv431")
                toMRP = UIReadText(wsActualDoc, "MRPToInv431")
                DateDoc = UIReadDate(wsActualDoc, "DateInv431")
                NumberBasis = UIReadText(wsActualDoc, "basis431")

                Set tbActual = wsActualDoc.ListObjects("tbInv431")
                If tbActual.DataBodyRange Is Nothing Then GoTo nextDoc
                ArrSizeX = tbAllData.ListColumns.count
                ArrSizeY = 0
                For Each DocRow In tbActual.DataBodyRange.Rows
                    If Len(UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)) > 0 Then ArrSizeY = ArrSizeY + 1
                Next DocRow
                If ArrSizeY = 0 Then GoTo nextDoc
                ReDim ArrDoc(1 To ArrSizeY, 1 To ArrSizeX)

                arrRow = 1
                For Each DocRow In tbActual.DataBodyRange.Rows
                    NameThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)
                    If Len(NameThings) > 0 Then
                        MensureThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 4).value)
                        QuantityThings = UISafeNum(wsActualDoc.Cells(DocRow.Row, 5).value)
                        ItemNumber = UICleanStr(wsActualDoc.Cells(DocRow.Row, 3).value)
                        price = UISafeNum(wsActualDoc.Cells(DocRow.Row, 7).value)
                        note = UICleanStr(wsActualDoc.Cells(DocRow.Row, 12).value)
                        Note1 = ContentAdd
                        Note2 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 15).value)
                        Note3 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 16).value)
                        CategoryThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 10).value)
                        CategoryThingsTo = UICleanStr(wsActualDoc.Cells(DocRow.Row, 11).value)

                        UIFillByContent ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                            QuantityThings, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, DateDoc, Number, _
                            NumberClear, note, Executor, ItemNumber, vbNullString, price, Service, Note1, Note2, Note3, _
                            typeDoc, Content, CategoryThingsTo
                        arrRow = arrRow + 1
                    End If
                Next DocRow

            '*******************************************************************
            Case "Inv440"
                Number = UIReadText(wsActualDoc, "NumberInv")
                If UIConfirmSkipDuplicate(Number, RangeToSearch, "�������� ����", "��������", silent) Then GoTo nextDoc

                NumberClear = UIReadText(wsActualDoc, "NumberInvClear")
                Service = UIReadText(wsActualDoc, "Service")
                Content = UIReadText(wsActualDoc, "Content")
                ContentAdd = UIReadText(wsActualDoc, "ContentInvAdd431")
                typeDoc = UIReadText(wsActualDoc, "TypeDoc")
                InputDate = Date
                Executor = UIReadText(wsActualDoc, "Executor")
                FromUnit = UIReadText(wsActualDoc, "FromUnit")
                toUnit = UIReadText(wsActualDoc, "ToUnit")
                fromMRP = UIReadText(wsActualDoc, "FromMRP")
                toMRP = UIReadText(wsActualDoc, "ToMRP")
                DateDoc = UIReadDate(wsActualDoc, "DateInv")
                TimeInv = UIReadText(wsActualDoc, "TimeInv")
                NumberBasis = UIReadText(wsActualDoc, "NumberDemand")

                Set InvFields = wsActualDoc.Range("InvFields")
                ArrSizeX = tbAllData.ListColumns.count
                ArrSizeY = 0
                For Each InvRow In InvFields.Columns(1).Cells
                    If Len(UICleanStr(InvRow.value)) > 0 Then ArrSizeY = ArrSizeY + 1
                Next InvRow
                If ArrSizeY = 0 Then GoTo nextDoc
                ReDim ArrDoc(1 To ArrSizeY, 1 To ArrSizeX)

                arrRow = 1
                For Each InvRow In InvFields.Columns(1).Cells
                    If Len(UICleanStr(InvRow.value)) > 0 Then
                        NameThings = UICleanStr(wsActualDoc.Cells(InvRow.Row, 2).value)
                        MensureThings = UICleanStr(wsActualDoc.Cells(InvRow.Row, 4).value)
                        CategoryThings = UICleanStr(wsActualDoc.Cells(InvRow.Row, 5).value)
                        CategoryThingsTo = UICleanStr(wsActualDoc.Cells(InvRow.Row, 13).value)
                        QuantityThings = UISafeNum(wsActualDoc.Cells(InvRow.Row, 6).value)
                        ItemNumber = UICleanStr(wsActualDoc.Cells(InvRow.Row, 3).value)
                        note = UICleanStr(wsActualDoc.Cells(InvRow.Row, 8).value)
                        price = UISafeNum(wsActualDoc.Cells(InvRow.Row, 9).value)
                        Note1 = UICleanStr(wsActualDoc.Cells(InvRow.Row, 10).value)
                        Note2 = UICleanStr(wsActualDoc.Cells(InvRow.Row, 11).value)
                        Note3 = UICleanStr(wsActualDoc.Cells(InvRow.Row, 12).value)

                        UIFillByContent ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                            QuantityThings, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, DateDoc, Number, _
                            NumberClear, note, Executor, ItemNumber, TimeInv, price, Service, Note1, Note2, Note3, _
                            typeDoc, Content, CategoryThingsTo
                        arrRow = arrRow + 1
                    End If
                Next InvRow

            '*******************************************************************
            Case "Inv440_25"
                Number = UIReadText(wsActualDoc, "NumberInv440_25")
                If UIConfirmSkipDuplicate(Number, RangeToSearch, "�������� � ����� ������� � � ���", "��������", silent) Then GoTo nextDoc

                NumberClear = UIReadText(wsActualDoc, "clearNumberInv440_25")
                If Len(NumberClear) = 0 Then
                    sTmpNum = Trim$(Number)
                    bufNum = vbNullString
                    For chPos = 1 To Len(sTmpNum)
                        If Mid$(sTmpNum, chPos, 1) Like "#" Then
                            bufNum = bufNum & Mid$(sTmpNum, chPos, 1)
                        ElseIf Len(bufNum) > 0 Then
                            Exit For
                        End If
                    Next chPos
                    NumberClear = bufNum
                End If

                Service = UIReadText(wsActualDoc, "ServiceInv440_25")
                opKindInv = LCase$(UICleanStr(wsActualDoc.Range("C13").value))
                Content = UIReadText(wsActualDoc, "ContentInv440_25")
                ContentAdd = UIReadText(wsActualDoc, "ContentInvAdd440_25")
                typeDoc = UIReadText(wsActualDoc, "typeDocInv440_25")
                If Len(typeDoc) = 0 Then typeDoc = "��������"

                InputDate = Date
                Executor = UIReadText(wsActualDoc, "ExecutorInv440_25")
                FromUnit = UIReadText(wsActualDoc, "FromUnitInv440_25")
                toUnit = UIReadText(wsActualDoc, "toUnitInv440_25")
                fromMRP = UIReadText(wsActualDoc, "MRPInv440_25")
                toMRP = UIReadText(wsActualDoc, "MRPToInv440_25")
                DateDoc = UIReadDate(wsActualDoc, "DateInv440_25")
                NumberBasis = UIReadText(wsActualDoc, "basis440_25")

                Set tbActual = wsActualDoc.ListObjects("tbInv440_25")
                If tbActual.DataBodyRange Is Nothing Then GoTo nextDoc

                ArrSizeX = tbAllData.ListColumns.count
                ArrSizeY = 0
                For Each DocRow In tbActual.DataBodyRange.Rows
                    If Len(UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)) > 0 Then
                        ArrSizeY = ArrSizeY + 1
                    End If
                Next DocRow
                If ArrSizeY = 0 Then GoTo nextDoc

                ReDim ArrDoc(1 To ArrSizeY, 1 To ArrSizeX)

                arrRow = 1
                For Each DocRow In tbActual.DataBodyRange.Rows
                    NameThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)
                    If Len(NameThings) > 0 Then
                        ItemNumber = UICleanStr(wsActualDoc.Cells(DocRow.Row, 3).value)
                        MensureThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 4).value)
                        CategoryThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 5).value)
                        price = UISafeNum(wsActualDoc.Cells(DocRow.Row, 6).value)
                        QuantityThings = UISafeNum(wsActualDoc.Cells(DocRow.Row, 7).value)
                        note = UICleanStr(wsActualDoc.Cells(DocRow.Row, 10).value)
                        CategoryThingsTo = UICleanStr(wsActualDoc.Cells(DocRow.Row, 11).value)
                        Note2 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 13).value)
                        Note3 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 14).value)

                        If opKindInv = "����������" Or opKindInv = "����������" Then
                            ' ���������� � �������� �� �����: ������� � ������� (F, col 6), G �������
                            UIFillAllDataRow ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                                QuantityThings, 0#, True, False, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, _
                                DateDoc, Number, NumberClear, note, Executor, ItemNumber, vbNullString, price, _
                                Service, "������� � ����� �/� (��������)", Note2, Note3, typeDoc, "�����������", CategoryThingsTo
                        ElseIf opKindInv = "�������� ����������" Then
                            ' ������ � ������ �� �������: F �������, ������� � ������ (G, col 7)
                            UIFillAllDataRow ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                                0#, QuantityThings, False, True, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, _
                                DateDoc, Number, NumberClear, note, Executor, ItemNumber, vbNullString, price, _
                                Service, "�������� �� ����� �/� (��������)", Note2, Note3, typeDoc, "�������� ����������", CategoryThingsTo
                        Else
                            legacyOp = Content
                            If LCase$(legacyOp) = "����������" Then legacyOp = "�����������"
                            UIFillByContent ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                                QuantityThings, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, DateDoc, Number, _
                                NumberClear, note, Executor, ItemNumber, vbNullString, price, Service, ContentAdd, Note2, Note3, _
                                typeDoc, legacyOp, CategoryThingsTo
                        End If

                        arrRow = arrRow + 1
                    End If
                Next DocRow

            '*******************************************************************
            Case "FA440_23"
                Number = UIReadText(wsActualDoc, "NumberFA440_23")
                If UIConfirmSkipDuplicate(Number, RangeToSearch, "�������� ����", "��������", silent) Then GoTo nextDoc

                Service = UIReadText(wsActualDoc, "ServiceFA440_23")
                Content = UIReadText(wsActualDoc, "ContentFA440_23")
                If Len(Content) = 0 Then Content = "надходження"
                ContentAdd = UIReadText(wsActualDoc, "ContentInvAdd440_23")
                typeDoc = UIReadText(wsActualDoc, "typeDocFA440_23")
                InputDate = Date
                Executor = UIReadText(wsActualDoc, "ExecutorFA440_23")
                FromUnit = UIReadText(wsActualDoc, "FromUnitFA440_23")
                toUnit = UIReadText(wsActualDoc, "toUnitFA440_23")
                fromMRP = UIReadText(wsActualDoc, "MRPFromFA440_23")
                toMRP = UIReadText(wsActualDoc, "MRPToFA440_23")
                DateDoc = UIReadDate(wsActualDoc, "DateFA440_23")
                NumberBasis = UIReadText(wsActualDoc, "basisFA440_23")

                Set tbActual = wsActualDoc.ListObjects("tbFA440_23")
                If tbActual.DataBodyRange Is Nothing Then GoTo nextDoc
                ArrSizeX = tbAllData.ListColumns.count
                ArrSizeY = 0
                For Each DocRow In tbActual.DataBodyRange.Rows
                    If Len(UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)) > 0 Then ArrSizeY = ArrSizeY + 1
                Next DocRow
                If ArrSizeY = 0 Then GoTo nextDoc
                ReDim ArrDoc(1 To ArrSizeY, 1 To ArrSizeX)

                arrRow = 1
                For Each DocRow In tbActual.DataBodyRange.Rows
                    NameThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)
                    If Len(NameThings) > 0 Then
                        MensureThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 16).value)
                        QuantityThings = UISafeNum(wsActualDoc.Cells(DocRow.Row, 8).value)
                        ItemNumber = UICleanStr(wsActualDoc.Cells(DocRow.Row, 3).value)
                        price = UISafeNum(wsActualDoc.Cells(DocRow.Row, 5).value)
                        note = UICleanStr(wsActualDoc.Cells(DocRow.Row, 14).value)
                        Note1 = ContentAdd
                        Note2 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 18).value)
                        Note3 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 19).value)
                        CategoryThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 7).value)
                        CategoryThingsTo = UICleanStr(wsActualDoc.Cells(DocRow.Row, 9).value)

                        UIFillByContent ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                            QuantityThings, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, DateDoc, Number, _
                            NumberClear, note, Executor, ItemNumber, vbNullString, price, Service, Note1, Note2, Note3, _
                            typeDoc, Content, CategoryThingsTo
                        arrRow = arrRow + 1
                    End If
                Next DocRow

            '*******************************************************************
            Case "FA440_24"
                Number = UIReadText(wsActualDoc, "NumberFA440_24")
                If UIConfirmSkipDuplicate(Number, RangeToSearch, "�������� ����", "��������", silent) Then GoTo nextDoc

                Service = UIReadText(wsActualDoc, "ServiceFA440_24")
                Content = UIReadText(wsActualDoc, "ContentFA440_24")
                If Len(Content) = 0 Then Content = "надходження"
                ContentAdd = UIReadText(wsActualDoc, "ContentInvAdd440_24")
                typeDoc = UIReadText(wsActualDoc, "typeDocFA440_24")
                InputDate = Date
                Executor = UIReadText(wsActualDoc, "ExecutorFA440_24")
                FromUnit = UIReadText(wsActualDoc, "FromUnitFA440_24")
                toUnit = UIReadText(wsActualDoc, "toUnitFA440_24")
                fromMRP = UIReadText(wsActualDoc, "MRPFromFA440_24")
                toMRP = UIReadText(wsActualDoc, "MRPToFA440_24")
                DateDoc = UIReadDate(wsActualDoc, "DateFA440_24")
                NumberBasis = UIReadText(wsActualDoc, "basisFA440_24")

                Set tbActual = wsActualDoc.ListObjects("tbFA440_24")
                If tbActual.DataBodyRange Is Nothing Then GoTo nextDoc
                ArrSizeX = tbAllData.ListColumns.count
                ArrSizeY = 0
                For Each DocRow In tbActual.DataBodyRange.Rows
                    If Len(UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)) > 0 Then ArrSizeY = ArrSizeY + 1
                Next DocRow
                If ArrSizeY = 0 Then GoTo nextDoc
                ReDim ArrDoc(1 To ArrSizeY, 1 To ArrSizeX)

                arrRow = 1
                For Each DocRow In tbActual.DataBodyRange.Rows
                    NameThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)
                    If Len(NameThings) > 0 Then
                        MensureThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 16).value)
                        QuantityThings = UISafeNum(wsActualDoc.Cells(DocRow.Row, 8).value)
                        ItemNumber = UICleanStr(wsActualDoc.Cells(DocRow.Row, 3).value)
                        price = UISafeNum(wsActualDoc.Cells(DocRow.Row, 5).value)
                        note = UICleanStr(wsActualDoc.Cells(DocRow.Row, 14).value)
                        Note1 = ContentAdd
                        Note2 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 18).value)
                        Note3 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 19).value)
                        CategoryThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 7).value)
                        CategoryThingsTo = UICleanStr(wsActualDoc.Cells(DocRow.Row, 9).value)

                        UIFillByContent ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                            QuantityThings, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, DateDoc, Number, _
                            NumberClear, note, Executor, ItemNumber, vbNullString, price, Service, Note1, Note2, Note3, _
                            typeDoc, Content, CategoryThingsTo
                        arrRow = arrRow + 1
                    End If
                Next DocRow

            '*******************************************************************
            Case "InvFA440_23", "InvFA440_24"
                ' ������ ���� ��� ����������� ���� ���������, ���� "надходження"
                If structureDoc = "InvFA440_23" Then
                    Number = UIReadText(wsActualDoc, "NumberFA440_23")
                    Service = UIReadText(wsActualDoc, "ServiceFA440_23")
                    ContentAdd = UIReadText(wsActualDoc, "ContentInvAdd440_23")
                    typeDoc = UIReadText(wsActualDoc, "typeDocFA440_23")
                    Executor = UIReadText(wsActualDoc, "ExecutorFA440_23")
                    FromUnit = UIReadText(wsActualDoc, "FromUnitFA440_23")
                    toUnit = UIReadText(wsActualDoc, "toUnitFA440_23")
                    fromMRP = UIReadText(wsActualDoc, "MRPFromFA440_23")
                    toMRP = UIReadText(wsActualDoc, "MRPToFA440_23")
                    DateDoc = UIReadDate(wsActualDoc, "DateFA440_23")
                    NumberBasis = UIReadText(wsActualDoc, "basisFA440_23")
                    Set tbActual = wsActualDoc.ListObjects("tbFA440_23")
                Else
                    Number = UIReadText(wsActualDoc, "NumberFA440_24")
                    Service = UIReadText(wsActualDoc, "ServiceFA440_24")
                    ContentAdd = UIReadText(wsActualDoc, "ContentInvAdd440_24")
                    typeDoc = UIReadText(wsActualDoc, "typeDocFA440_24")
                    Executor = UIReadText(wsActualDoc, "ExecutorFA440_24")
                    FromUnit = UIReadText(wsActualDoc, "FromUnitFA440_24")
                    toUnit = UIReadText(wsActualDoc, "toUnitFA440_24")
                    fromMRP = UIReadText(wsActualDoc, "MRPFromFA440_24")
                    toMRP = UIReadText(wsActualDoc, "MRPToFA440_24")
                    DateDoc = UIReadDate(wsActualDoc, "DateFA440_24")
                    NumberBasis = UIReadText(wsActualDoc, "basisFA440_24")
                    Set tbActual = wsActualDoc.ListObjects("tbFA440_24")
                End If

                If UIConfirmSkipDuplicate(Number, RangeToSearch, "�������� ����", "��������", silent) Then GoTo nextDoc

                Content = "надходження"  ' ������: ����������
                InputDate = Date

                If tbActual.DataBodyRange Is Nothing Then GoTo nextDoc
                ArrSizeX = tbAllData.ListColumns.count
                ArrSizeY = 0
                For Each DocRow In tbActual.DataBodyRange.Rows
                    If Len(UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)) > 0 Then ArrSizeY = ArrSizeY + 1
                Next DocRow
                If ArrSizeY = 0 Then GoTo nextDoc
                ReDim ArrDoc(1 To ArrSizeY, 1 To ArrSizeX)

                arrRow = 1
                For Each DocRow In tbActual.DataBodyRange.Rows
                    NameThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)
                    If Len(NameThings) > 0 Then
                        MensureThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 16).value)
                        QuantityThings = UISafeNum(wsActualDoc.Cells(DocRow.Row, 8).value)
                        ItemNumber = UICleanStr(wsActualDoc.Cells(DocRow.Row, 3).value)
                        price = UISafeNum(wsActualDoc.Cells(DocRow.Row, 5).value)
                        note = UICleanStr(wsActualDoc.Cells(DocRow.Row, 14).value)
                        Note1 = ContentAdd
                        Note2 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 18).value)
                        Note3 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 19).value)
                        CategoryThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 7).value)
                        CategoryThingsTo = UICleanStr(wsActualDoc.Cells(DocRow.Row, 9).value)

                        UIFillByContent ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                            QuantityThings, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, DateDoc, Number, _
                            NumberClear, note, Executor, ItemNumber, vbNullString, price, Service, Note1, Note2, Note3, _
                            typeDoc, Content, CategoryThingsTo
                        arrRow = arrRow + 1
                    End If
                Next DocRow

            '*******************************************************************
            Case "FA818"
                Number = UIReadText(wsActualDoc, "NumberInvFA818")
                If UIConfirmSkipDuplicate(Number, RangeToSearch, "�������� ����", "��������", silent) Then GoTo nextDoc

                Service = UIReadText(wsActualDoc, "ServiceInvFA818")
                Content = UIReadText(wsActualDoc, "ContentInvFA818")
                ContentAdd = UIReadText(wsActualDoc, "ContentInvAdd818")
                typeDoc = UIReadText(wsActualDoc, "typeDocInvFA818")
                InputDate = Date
                Executor = UIReadText(wsActualDoc, "ExecutorInvFA818")
                FromUnit = UIReadText(wsActualDoc, "FromUnitInvFA818")
                toUnit = UIReadText(wsActualDoc, "toUnitInvFA818")
                fromMRP = UIReadText(wsActualDoc, "MRPInvFromFA818")
                toMRP = UIReadText(wsActualDoc, "MRPToInvFA818")
                DateDoc = UIReadDate(wsActualDoc, "DateInvFA818")
                NumberBasis = UIReadText(wsActualDoc, "basisFA818")

                Set tbActual = wsActualDoc.ListObjects("tbInvFA818")
                If tbActual.DataBodyRange Is Nothing Then GoTo nextDoc
                ArrSizeX = tbAllData.ListColumns.count
                ArrSizeY = 0
                For Each DocRow In tbActual.DataBodyRange.Rows
                    If Len(UICleanStr(wsActualDoc.Cells(DocRow.Row, 1).value)) > 0 Then ArrSizeY = ArrSizeY + 1
                Next DocRow
                If ArrSizeY = 0 Then GoTo nextDoc
                ReDim ArrDoc(1 To ArrSizeY, 1 To ArrSizeX)

                arrRow = 1
                For Each DocRow In tbActual.DataBodyRange.Rows
                    NameThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 1).value)
                    If Len(NameThings) > 0 Then
                        MensureThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 3).value)
                        QuantityThings = UISafeNum(wsActualDoc.Cells(DocRow.Row, 4).value)
                        ItemNumber = UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)
                        price = UISafeNum(wsActualDoc.Cells(DocRow.Row, 5).value)
                        note = UICleanStr(wsActualDoc.Cells(DocRow.Row, 7).value)
                        Note1 = ContentAdd
                        Note2 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 11).value)
                        Note3 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 12).value)
                        CategoryThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 8).value)
                        CategoryThingsTo = UICleanStr(wsActualDoc.Cells(DocRow.Row, 9).value)

                        UIFillByContent ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                            QuantityThings, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, DateDoc, Number, _
                            NumberClear, note, Executor, ItemNumber, vbNullString, price, Service, Note1, Note2, Note3, _
                            typeDoc, Content, CategoryThingsTo
                        arrRow = arrRow + 1
                    End If
                Next DocRow

            '*******************************************************************
            Case "payroll440_57"
                Number = UIReadText(wsActualDoc, "NumberInv440_57")
                If UIConfirmSkipDuplicate(Number, RangeToSearch, "�������� ����", "��������", silent) Then GoTo nextDoc

                Service = UIReadText(wsActualDoc, "ServiceInv440_57")
                Content = UIReadText(wsActualDoc, "ContentInv440_57")
                ContentAdd = UIReadText(wsActualDoc, "ContentInvAdd440_57")
                typeDoc = UIReadText(wsActualDoc, "typeDocInv440_57")
                InputDate = Date
                Executor = UIReadText(wsActualDoc, "ExecutorInv440_57")
                FromUnit = UIReadText(wsActualDoc, "FromUnitInv440_57")
                toUnit = UIReadText(wsActualDoc, "toUnitInv440_57")
                DateDoc = UIReadDate(wsActualDoc, "DateInv440_57")
                NumberBasis = UIReadText(wsActualDoc, "basis440_57")

                Set tbActual = wsActualDoc.ListObjects("tbInv440_57")
                If tbActual.DataBodyRange Is Nothing Then GoTo nextDoc
                ArrSizeX = tbAllData.ListColumns.count
                ArrSizeY = 0
                For Each DocRow In tbActual.DataBodyRange.Rows
                    For Each cell In DocRow.Cells
                        If Not IsEmpty(cell.value) And cell.Column > 2 And cell.Column < 22 Then
                            If UISafeNum(cell.value) <> 0 Then ArrSizeY = ArrSizeY + 1
                        End If
                    Next cell
                Next DocRow
                If ArrSizeY = 0 Then GoTo nextDoc
                ReDim ArrDoc(1 To ArrSizeY, 1 To ArrSizeX)

                arrRow = 1
                For Each DocRow In tbActual.DataBodyRange.Rows
                    For Each cell In DocRow.Cells
                        If Not IsEmpty(cell.value) And cell.Column > 2 And cell.Column < 22 Then
                            QuantityThings = UISafeNum(wsActualDoc.Cells(cell.Row, cell.Column).value)
                            If QuantityThings <> 0 Then
                                NameThings = UICleanStr(wsActualDoc.Cells(12, cell.Column).value)
                                ItemNumber = UICleanStr(wsActualDoc.Cells(14, cell.Column).value)
                                MensureThings = UICleanStr(wsActualDoc.Cells(16, cell.Column).value)
                                CategoryThings = UICleanStr(wsActualDoc.Cells(18, cell.Column).value)
                                price = UISafeNum(wsActualDoc.Cells(20, cell.Column).value)
                                CategoryThingsTo = UICleanStr(wsActualDoc.Cells(22, cell.Column).value)
                                note = UICleanStr(wsActualDoc.Cells(24, cell.Column).value)
                                Note1 = ContentAdd
                                Note2 = UICleanStr(wsActualDoc.Cells(28, cell.Column).value)
                                Note3 = UICleanStr(wsActualDoc.Cells(30, cell.Column).value)

                                If Content = "�������" Or Content = "�������� ����������" Then
                                    fromMRP = UIReadText(wsActualDoc, "MRP_57")
                                    toMRP = UICleanStr(wsActualDoc.Cells(cell.Row, 2).value)
                                Else
                                    fromMRP = UICleanStr(wsActualDoc.Cells(cell.Row, 2).value)
                                    toMRP = UIReadText(wsActualDoc, "MRP_57")
                                End If

                                UIFillByContent ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                                    QuantityThings, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, DateDoc, Number, _
                                    NumberClear, note, Executor, ItemNumber, vbNullString, price, Service, Note1, Note2, Note3, _
                                    typeDoc, Content, CategoryThingsTo
                                arrRow = arrRow + 1
                            End If
                        End If
                    Next cell
                Next DocRow

            '*******************************************************************
            Case "WOffLaunch81_19"
                Number = UIReadText(wsActualDoc, "NumberWOffLaunch81_19")
                If UIConfirmSkipDuplicate(Number, RangeToSearch, "�������� ����", "��������", silent) Then GoTo nextDoc

                Service = UIReadText(wsActualDoc, "ServiceWOffLaunch81_19")
                Content = UIReadText(wsActualDoc, "ContentWOffLaunch81_19")
                ContentAdd = UIReadText(wsActualDoc, "ContentAddWOffLaunch81_19")
                typeDoc = UIReadText(wsActualDoc, "typeDocWOffLaunch81_19")
                InputDate = Date
                Executor = UIReadText(wsActualDoc, "ExecutorWOffLaunch81_19")
                FromUnit = UIReadText(wsActualDoc, "FromUnitWOffLaunch81_19")
                toUnit = UIReadText(wsActualDoc, "toUnitWOffLaunch81_19")
                fromMRP = UIReadText(wsActualDoc, "MRPFromWOffLaunch81_19")
                toMRP = toUnit
                DateDoc = UIReadDate(wsActualDoc, "DateWOffLaunch81_19")
                NumberBasis = UIReadText(wsActualDoc, "basisWOffLaunch81_19")

                Set tbActual = wsActualDoc.ListObjects("tbWOffLaunch81_19")
                If tbActual.DataBodyRange Is Nothing Then GoTo nextDoc
                ArrSizeX = tbAllData.ListColumns.count
                ArrSizeY = 0
                For Each DocRow In tbActual.DataBodyRange.Rows
                    If Len(UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)) > 0 Then ArrSizeY = ArrSizeY + 1
                Next DocRow
                If ArrSizeY = 0 Then GoTo nextDoc
                ReDim ArrDoc(1 To ArrSizeY, 1 To ArrSizeX)

                arrRow = 1
                For Each DocRow In tbActual.DataBodyRange.Rows
                    NameThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)
                    If Len(NameThings) > 0 Then
                        MensureThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 5).value)
                        QuantityThings = UISafeNum(wsActualDoc.Cells(DocRow.Row, 7).value)
                        ItemNumber = UICleanStr(wsActualDoc.Cells(DocRow.Row, 4).value)
                        price = UISafeNum(wsActualDoc.Cells(DocRow.Row, 8).value)
                        note = UICleanStr(wsActualDoc.Cells(DocRow.Row, 3).value)
                        Note1 = ContentAdd
                        Note2 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 11).value)
                        Note3 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 12).value)
                        CategoryThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 6).value)
                        CategoryThingsTo = UICleanStr(wsActualDoc.Cells(DocRow.Row, 10).value)

                        UIFillByContent ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                            QuantityThings, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, DateDoc, Number, _
                            NumberClear, note, Executor, ItemNumber, vbNullString, price, Service, Note1, Note2, Note3, _
                            typeDoc, Content, CategoryThingsTo
                        arrRow = arrRow + 1
                    End If
                Next DocRow

            '*******************************************************************
            Case "ActChangeState81_14"
                Number = UIReadText(wsActualDoc, "NumberActChangeState81_14")
                If UIConfirmSkipDuplicate(Number, RangeToSearch, "�������� � ����� ������� � � ���", "��������", silent) Then GoTo nextDoc

                typeDoc = UIReadText(wsActualDoc, "typeDocActChangeState81_14")
                InputDate = Date
                Executor = UIReadText(wsActualDoc, "ExecutorActChangeState81_14")
                fromMRP = UIReadText(wsActualDoc, "MRPActChangeState81_14")
                toMRP = fromMRP
                DateDoc = UIReadDate(wsActualDoc, "DateActChangeState81_14")
                NumberBasis = UIReadText(wsActualDoc, "basisActChangeState81_14")

                Set tbActual = wsActualDoc.ListObjects("tbActChangeState81_14")
                If tbActual.DataBodyRange Is Nothing Then GoTo nextDoc
                ArrSizeX = tbAllData.ListColumns.count
                ArrSizeY = 0
                For Each DocRow In tbActual.DataBodyRange.Rows
                    If Len(UICleanStr(wsActualDoc.Cells(DocRow.Row, 18).value)) > 0 Then ArrSizeY = ArrSizeY + 1
                    If Len(UICleanStr(wsActualDoc.Cells(DocRow.Row, 11).value)) > 0 Then ArrSizeY = ArrSizeY + 1
                Next DocRow
                If ArrSizeY = 0 Then GoTo nextDoc
                ReDim ArrDoc(1 To ArrSizeY, 1 To ArrSizeX)

                arrRow = 1
                Service = UIReadText(wsActualDoc, "ServiceActChangeState81_14")
                Content = UIReadText(wsActualDoc, "ContentActChangeState81_14")
                ContentAdd = UIReadText(wsActualDoc, "ContentAddActChangeState81_14")
                FromUnit = UIReadText(wsActualDoc, "FromUnitActChangeState81_14")
                toUnit = UIReadText(wsActualDoc, "toUnitActChangeState81_14")
                For Each DocRow In tbActual.DataBodyRange.Rows
                    NameThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 18).value)
                    If Len(NameThings) > 0 Then
                        MensureThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 4).value)
                        QuantityThings = UISafeNum(wsActualDoc.Cells(DocRow.Row, 6).value)
                        ItemNumber = UICleanStr(wsActualDoc.Cells(DocRow.Row, 3).value)
                        price = UISafeNum(wsActualDoc.Cells(DocRow.Row, 7).value)
                        note = UICleanStr(wsActualDoc.Cells(DocRow.Row, 19).value)
                        Note1 = ContentAdd
                        Note2 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 23).value)
                        Note3 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 24).value)
                        CategoryThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 5).value)
                        CategoryThingsTo = UICleanStr(wsActualDoc.Cells(DocRow.Row, 21).value)

                        UIFillByContent ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                            QuantityThings, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, DateDoc, Number, _
                            NumberClear, note, Executor, ItemNumber, vbNullString, price, Service, Note1, Note2, Note3, _
                            typeDoc, Content, CategoryThingsTo
                        arrRow = arrRow + 1
                    End If
                Next DocRow

                Service = UIReadText(wsActualDoc, "ServiceInActChangeState81_14")
                Content = UIReadText(wsActualDoc, "ContentInActChangeState81_14")
                ContentAdd = UIReadText(wsActualDoc, "ContentAddInActChangeState81_14")
                FromUnit = UIReadText(wsActualDoc, "FromUnitInActChangeState81_14")
                toUnit = UIReadText(wsActualDoc, "FromUnitActChangeState81_14")
                For Each DocRow In tbActual.DataBodyRange.Rows
                    NameThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 11).value)
                    If Len(NameThings) > 0 Then
                        MensureThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 13).value)
                        QuantityThings = UISafeNum(wsActualDoc.Cells(DocRow.Row, 15).value)
                        ItemNumber = UICleanStr(wsActualDoc.Cells(DocRow.Row, 12).value)
                        price = UISafeNum(wsActualDoc.Cells(DocRow.Row, 16).value)
                        note = UICleanStr(wsActualDoc.Cells(DocRow.Row, 20).value)
                        Note1 = ContentAdd
                        Note2 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 25).value)
                        Note3 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 26).value)
                        CategoryThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 14).value)
                        CategoryThingsTo = UICleanStr(wsActualDoc.Cells(DocRow.Row, 22).value)

                        UIFillByContent ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                            QuantityThings, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, DateDoc, Number, _
                            NumberClear, note, Executor, ItemNumber, vbNullString, price, Service, Note1, Note2, Note3, _
                            typeDoc, Content, CategoryThingsTo
                        arrRow = arrRow + 1
                    End If
                Next DocRow

            '*******************************************************************
            Case "ActQState81_1"
                Number = UIReadText(wsActualDoc, "NumberActQState81_1")
                If UIConfirmSkipDuplicate(Number, RangeToSearch, "�������� � ����� ������� � � ���", "��������", silent) Then GoTo nextDoc

                typeDoc = UIReadText(wsActualDoc, "typeDocActQState81_1")
                InputDate = Date
                Executor = UIReadText(wsActualDoc, "ExecutorActQState81_1")
                fromMRP = UIReadText(wsActualDoc, "MRPActQState81_1")
                toMRP = fromMRP
                DateDoc = UIReadDate(wsActualDoc, "DateActQState81_1")
                NumberBasis = UIReadText(wsActualDoc, "basisActQState81_1")

                Set tbActual = wsActualDoc.ListObjects("tbActQState81_1")
                If tbActual.DataBodyRange Is Nothing Then GoTo nextDoc
                ArrSizeX = tbAllData.ListColumns.count
                ArrSizeY = 0
                For Each DocRow In tbActual.DataBodyRange.Rows
                    If Len(UICleanStr(wsActualDoc.Cells(DocRow.Row, 18).value)) > 0 Then ArrSizeY = ArrSizeY + 1
                    If Len(UICleanStr(wsActualDoc.Cells(DocRow.Row, 11).value)) > 0 Then ArrSizeY = ArrSizeY + 1
                Next DocRow
                If ArrSizeY = 0 Then GoTo nextDoc
                ReDim ArrDoc(1 To ArrSizeY, 1 To ArrSizeX)

                arrRow = 1
                Service = UIReadText(wsActualDoc, "ServiceActQState81_1")
                Content = UIReadText(wsActualDoc, "ContentActQState81_1")
                ContentAdd = UIReadText(wsActualDoc, "ContentAddActQState81_1")
                FromUnit = UIReadText(wsActualDoc, "FromUnitActQState81_1")
                toUnit = UIReadText(wsActualDoc, "toUnitActQState81_1")
                For Each DocRow In tbActual.DataBodyRange.Rows
                    NameThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 18).value)
                    If Len(NameThings) > 0 Then
                        MensureThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 4).value)
                        QuantityThings = UISafeNum(wsActualDoc.Cells(DocRow.Row, 6).value)
                        ItemNumber = UICleanStr(wsActualDoc.Cells(DocRow.Row, 3).value)
                        price = UISafeNum(wsActualDoc.Cells(DocRow.Row, 7).value)
                        note = UICleanStr(wsActualDoc.Cells(DocRow.Row, 19).value)
                        Note1 = ContentAdd
                        Note2 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 23).value)
                        Note3 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 24).value)
                        CategoryThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 5).value)
                        CategoryThingsTo = UICleanStr(wsActualDoc.Cells(DocRow.Row, 21).value)

                        UIFillByContent ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                            QuantityThings, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, DateDoc, Number, _
                            NumberClear, note, Executor, ItemNumber, vbNullString, price, Service, Note1, Note2, Note3, _
                            typeDoc, Content, CategoryThingsTo
                        arrRow = arrRow + 1
                    End If
                Next DocRow

                Service = UIReadText(wsActualDoc, "ServiceInActQState81_1")
                Content = UIReadText(wsActualDoc, "ContentInActQState81_1")
                ContentAdd = UIReadText(wsActualDoc, "ContentAddInActQState81_1")
                FromUnit = UIReadText(wsActualDoc, "FromUnitInActQState81_1")
                toUnit = UIReadText(wsActualDoc, "FromUnitActQState81_1")
                For Each DocRow In tbActual.DataBodyRange.Rows
                    NameThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 11).value)
                    If Len(NameThings) > 0 Then
                        MensureThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 13).value)
                        QuantityThings = UISafeNum(wsActualDoc.Cells(DocRow.Row, 15).value)
                        ItemNumber = UICleanStr(wsActualDoc.Cells(DocRow.Row, 12).value)
                        price = UISafeNum(wsActualDoc.Cells(DocRow.Row, 16).value)
                        note = UICleanStr(wsActualDoc.Cells(DocRow.Row, 20).value)
                        Note1 = ContentAdd
                        Note2 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 25).value)
                        Note3 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 26).value)
                        CategoryThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 14).value)
                        CategoryThingsTo = UICleanStr(wsActualDoc.Cells(DocRow.Row, 22).value)

                        UIFillByContent ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                            QuantityThings, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, DateDoc, Number, _
                            NumberClear, note, Executor, ItemNumber, vbNullString, price, Service, Note1, Note2, Note3, _
                            typeDoc, Content, CategoryThingsTo
                        arrRow = arrRow + 1
                    End If
                Next DocRow

            '*******************************************************************
            Case "ActPlacement440_45"
                Number = UIReadText(wsActualDoc, "NumberActPlacement440_45")
                If UIConfirmSkipDuplicate(Number, RangeToSearch, "�������� � ����� ������� � � ���", "��������", silent) Then GoTo nextDoc

                Service = UIReadText(wsActualDoc, "ServiceActPlacement440_45")
                typeDoc = UIReadText(wsActualDoc, "typeDocActPlacement440_45")
                InputDate = Date
                Executor = UIReadText(wsActualDoc, "ExecutorActPlacement440_45")
                fromMRP = UIReadText(wsActualDoc, "MRPActPlacement440_45")
                toMRP = fromMRP
                DateDoc = UIReadDate(wsActualDoc, "DateActPlacement440_45")
                NumberBasis = UIReadText(wsActualDoc, "basisActPlacement440_45")

                Set tbActual = wsActualDoc.ListObjects("tbActPlacement440_45")
                If tbActual.DataBodyRange Is Nothing Then GoTo nextDoc
                ArrSizeX = tbAllData.ListColumns.count
                ArrSizeY = 0
                For Each DocRow In tbActual.DataBodyRange.Rows
                    If Len(UICleanStr(wsActualDoc.Cells(DocRow.Row, 6).value)) > 0 Then ArrSizeY = ArrSizeY + 1
                    If Len(UICleanStr(wsActualDoc.Cells(DocRow.Row, 12).value)) > 0 Then ArrSizeY = ArrSizeY + 1
                Next DocRow
                If ArrSizeY = 0 Then GoTo nextDoc
                ReDim ArrDoc(1 To ArrSizeY, 1 To ArrSizeX)

                arrRow = 1
                Content = UIReadText(wsActualDoc, "ContentActPlacement440_45")
                ContentAdd = UIReadText(wsActualDoc, "ContentAddActPlacement440_45")
                FromUnit = UIReadText(wsActualDoc, "FromUnitActPlacement440_45")
                toUnit = UIReadText(wsActualDoc, "toUnitActPlacement440_45")
                For Each DocRow In tbActual.DataBodyRange.Rows
                    If Len(UICleanStr(wsActualDoc.Cells(DocRow.Row, 6).value)) > 0 Then
                        NameThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)
                        MensureThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 4).value)
                        ItemNumber = UICleanStr(wsActualDoc.Cells(DocRow.Row, 3).value)
                        QuantityThings = UISafeNum(wsActualDoc.Cells(DocRow.Row, 6).value)
                        price = UISafeNum(wsActualDoc.Cells(DocRow.Row, 7).value)
                        note = UICleanStr(wsActualDoc.Cells(DocRow.Row, 10).value)
                        Note1 = ContentAdd
                        Note2 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 19).value)
                        Note3 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 20).value)
                        CategoryThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 5).value)
                        CategoryThingsTo = UICleanStr(wsActualDoc.Cells(DocRow.Row, 18).value)

                        UIFillByContent ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                            QuantityThings, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, DateDoc, Number, _
                            NumberClear, note, Executor, ItemNumber, vbNullString, price, Service, Note1, Note2, Note3, _
                            typeDoc, Content, CategoryThingsTo
                        arrRow = arrRow + 1
                    End If
                Next DocRow

                Content = UIReadText(wsActualDoc, "ContentInActPlacement440_45")
                ContentAdd = UIReadText(wsActualDoc, "ContentAddInActPlacement440_45")
                FromUnit = UIReadText(wsActualDoc, "FromUnitInActPlacement440_45")
                toUnit = UIReadText(wsActualDoc, "FromUnitActPlacement440_45")
                For Each DocRow In tbActual.DataBodyRange.Rows
                    If Len(UICleanStr(wsActualDoc.Cells(DocRow.Row, 12).value)) > 0 Then
                        NameThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)
                        MensureThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 4).value)
                        ItemNumber = UICleanStr(wsActualDoc.Cells(DocRow.Row, 3).value)
                        QuantityThings = UISafeNum(wsActualDoc.Cells(DocRow.Row, 12).value)
                        price = UISafeNum(wsActualDoc.Cells(DocRow.Row, 13).value)
                        note = UICleanStr(wsActualDoc.Cells(DocRow.Row, 16).value)
                        Note1 = ContentAdd
                        Note2 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 22).value)
                        Note3 = UICleanStr(wsActualDoc.Cells(DocRow.Row, 23).value)
                        CategoryThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 11).value)
                        CategoryThingsTo = UICleanStr(wsActualDoc.Cells(DocRow.Row, 21).value)

                        UIFillByContent ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
                            QuantityThings, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, DateDoc, Number, _
                            NumberClear, note, Executor, ItemNumber, vbNullString, price, Service, Note1, Note2, Note3, _
                            typeDoc, Content, CategoryThingsTo
                        arrRow = arrRow + 1
                    End If
                Next DocRow

            '*******************************************************************
            Case "Request"
                Set wsAllRequest = Nothing
                On Error Resume Next
                Set wsAllRequest = wbAllData.Worksheets("���� ������")
                On Error GoTo ErrHandler
                If wsAllRequest Is Nothing Then GoTo nextDoc

                Set tbAllRequests = wsAllRequest.ListObjects("tbAllRequests")
                If tbAllRequests.DataBodyRange Is Nothing Then
                    Set RangeToSearch = Nothing
                Else
                    Set RangeToSearch = tbAllRequests.ListColumns(8).DataBodyRange
                End If

                On Error Resume Next
                If wsAllRequest.FilterMode Then wsAllRequest.ShowAllData
                On Error GoTo ErrHandler

                Number = UIReadText(wsActualDoc, "NumberRequest")
                If UIConfirmSkipDuplicate(Number, RangeToSearch, "�������� � ����� ������� � � ���", "��������", silent) Then GoTo nextDoc

                typeDoc = UIReadText(wsActualDoc, "typeDocRequest")
                InputDate = Date
                Executor = UIReadText(wsActualDoc, "ExecutorRequest")
                FromUnit = UIReadText(wsActualDoc, "FromUnitRequest")
                toUnit = UIReadText(wsActualDoc, "toUnitRequest")
                toMRP = UIReadText(wsActualDoc, "MRPRequest")
                DateDoc = UIReadDate(wsActualDoc, "DateRequest")
                signerRequest = UIReadText(wsActualDoc, "signerRequest")

                Set tbActual = wsActualDoc.ListObjects("tbRequest")
                If tbActual.DataBodyRange Is Nothing Then GoTo nextDoc
                ArrSizeX = tbAllRequests.ListColumns.count
                ArrSizeY = 0
                For Each DocRow In tbActual.DataBodyRange.Rows
                    If Len(UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)) > 0 Then ArrSizeY = ArrSizeY + 1
                Next DocRow
                If ArrSizeY = 0 Then GoTo nextDoc
                ReDim ArrDoc(1 To ArrSizeY, 1 To ArrSizeX)

                arrRow = 1
                For Each DocRow In tbActual.DataBodyRange.Rows
                    NameThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 2).value)
                    If Len(NameThings) > 0 Then
                        Service = UICleanStr(wsActualDoc.Cells(DocRow.Row, 6).value)
                        MensureThings = UICleanStr(wsActualDoc.Cells(DocRow.Row, 3).value)
                        QuantityThings = UISafeNum(wsActualDoc.Cells(DocRow.Row, 4).value)
                        note = UICleanStr(wsActualDoc.Cells(DocRow.Row, 5).value)

                        ArrDoc(arrRow, 1) = InputDate
                        ArrDoc(arrRow, 2) = NameThings
                        ArrDoc(arrRow, 3) = MensureThings
                        ArrDoc(arrRow, 4) = QuantityThings
                        ArrDoc(arrRow, 6) = FromUnit
                        ArrDoc(arrRow, 7) = toUnit
                        ArrDoc(arrRow, 8) = Number
                        ArrDoc(arrRow, 9) = DateDoc
                        ArrDoc(arrRow, 11) = toMRP
                        ArrDoc(arrRow, 12) = Executor
                        ArrDoc(arrRow, 16) = signerRequest
                        ArrDoc(arrRow, 17) = note
                        ArrDoc(arrRow, 18) = Service
                        ArrDoc(arrRow, 19) = typeDoc
                        arrRow = arrRow + 1
                    End If
                Next DocRow

                UIAppendArrayToTable wsAllRequest, tbAllRequests, ArrDoc, ArrSizeX, 2, 8
                isRequestDoc = True
                importedCount = importedCount + 1
                GoTo nextDoc

            '*******************************************************************
            Case Else
                GoTo nextDoc
        End Select

        If Not isRequestDoc And ArrSizeY > 0 Then
            UIAppendArrayToTable wsAllData, tbAllData, ArrDoc, ArrSizeX, 2, 14
            importedCount = importedCount + 1

            oldPath = wbActualDoc.Path & Application.PathSeparator
            OldName = wbActualDoc.name
            wbActualDoc.SaveAs fileName:=oldPath & "+ " & OldName
            wbActualDoc.Close SaveChanges:=False
            Set wbActualDoc = Nothing
            On Error Resume Next
            Kill oldPath & OldName
            On Error GoTo ErrHandler
        End If

nextDoc:
        If Not wbActualDoc Is Nothing Then
            wbActualDoc.Close SaveChanges:=False
            Set wbActualDoc = Nothing
        End If

nextFile:
        sFiles = Dir
    Loop

    Application.AskToUpdateLinks = True
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    If Not silent Then
        MsgBox "��������� ������� � ����! �����������: " & importedCount & ". ������������� ������� �������", vbInformation, "�����������"
        Call UpdateResiduseDetailedAll
    End If

    UnivImportFolder = importedCount
    Exit Function

ErrHandler:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    If Not wbActualDoc Is Nothing Then
        wbActualDoc.Close SaveChanges:=False
        Set wbActualDoc = Nothing
    End If
    Application.AskToUpdateLinks = True
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    If Not silent Then
        MsgBox "������� �� ��� ������� ����� (" & errNum & "): " & errDesc, vbCritical, "������� �������"
    Else
        Err.Raise errNum, "UniversalImport", errDesc
    End If
End Function

'-------------------------------------------------------------------------------
' ����� 27-����������� ����� � ����� AllData
'-------------------------------------------------------------------------------
Private Sub UIFillAllDataRow( _
    ByRef ArrDoc() As Variant, ByVal arrRow As Long, _
    ByVal InputDate As Date, ByVal NameThings As String, ByVal MensureThings As String, _
    ByVal CategoryThings As String, ByVal qtyIn As Double, ByVal qtyOut As Double, _
    ByVal hasIn As Boolean, ByVal hasOut As Boolean, _
    ByVal FromUnit As String, ByVal toUnit As String, _
    ByVal fromMRP As String, ByVal toMRP As String, _
    ByVal NumberBasis As String, ByVal DateDoc As Date, _
    ByVal Number As String, ByVal NumberClear As String, _
    ByVal note As String, ByVal Executor As String, _
    ByVal ItemNumber As String, ByVal TimeInv As Variant, _
    ByVal price As Double, ByVal Service As String, _
    ByVal Note1 As String, ByVal Note2 As String, ByVal Note3 As String, _
    ByVal typeDoc As String, ByVal Content As String, ByVal CategoryThingsTo As String)

    ArrDoc(arrRow, 1) = InputDate
    ArrDoc(arrRow, 2) = NameThings
    ArrDoc(arrRow, 3) = vbNullString
    ArrDoc(arrRow, 4) = MensureThings
    ArrDoc(arrRow, 5) = CategoryThings
    If hasIn Then ArrDoc(arrRow, 6) = qtyIn Else ArrDoc(arrRow, 6) = vbNullString
    If hasOut Then ArrDoc(arrRow, 7) = qtyOut Else ArrDoc(arrRow, 7) = vbNullString
    ArrDoc(arrRow, 8) = FromUnit
    ArrDoc(arrRow, 9) = toUnit
    ArrDoc(arrRow, 10) = fromMRP
    ArrDoc(arrRow, 11) = toMRP
    ArrDoc(arrRow, 12) = NumberBasis
    ArrDoc(arrRow, 13) = DateDoc
    ArrDoc(arrRow, 14) = Number
    ArrDoc(arrRow, 15) = NumberClear
    ArrDoc(arrRow, 16) = note
    ArrDoc(arrRow, 17) = Executor
    ArrDoc(arrRow, 18) = ItemNumber
    ArrDoc(arrRow, 19) = TimeInv
    ArrDoc(arrRow, 20) = price
    ArrDoc(arrRow, 21) = Service
    ArrDoc(arrRow, 22) = Note1
    ArrDoc(arrRow, 23) = Note2
    ArrDoc(arrRow, 24) = Note3
    ArrDoc(arrRow, 25) = typeDoc
    ArrDoc(arrRow, 26) = Content
    ArrDoc(arrRow, 27) = CategoryThingsTo
End Sub

Private Sub UIFillByContent( _
    ByRef ArrDoc() As Variant, ByVal arrRow As Long, _
    ByVal InputDate As Date, ByVal NameThings As String, ByVal MensureThings As String, _
    ByVal CategoryThings As String, ByVal qty As Double, _
    ByVal FromUnit As String, ByVal toUnit As String, _
    ByVal fromMRP As String, ByVal toMRP As String, _
    ByVal NumberBasis As String, ByVal DateDoc As Date, _
    ByVal Number As String, ByVal NumberClear As String, _
    ByVal note As String, ByVal Executor As String, _
    ByVal ItemNumber As String, ByVal TimeInv As Variant, _
    ByVal price As Double, ByVal Service As String, _
    ByVal Note1 As String, ByVal Note2 As String, ByVal Note3 As String, _
    ByVal typeDoc As String, ByVal Content As String, ByVal CategoryThingsTo As String)

    Dim isOutOp As Boolean
    isOutOp = (LCase$(Trim$(Content)) = "�������" Or LCase$(Trim$(Content)) = "�������� ����������")
    If isOutOp Then
        UIFillAllDataRow ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
            0#, qty, False, True, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, DateDoc, Number, _
            NumberClear, note, Executor, ItemNumber, TimeInv, price, Service, Note1, Note2, Note3, _
            typeDoc, Content, CategoryThingsTo
    Else
        UIFillAllDataRow ArrDoc, arrRow, InputDate, NameThings, MensureThings, CategoryThings, _
            qty, 0#, True, False, FromUnit, toUnit, fromMRP, toMRP, NumberBasis, DateDoc, Number, _
            NumberClear, note, Executor, ItemNumber, TimeInv, price, Service, Note1, Note2, Note3, _
            typeDoc, Content, CategoryThingsTo
    End If
End Sub

'-------------------------------------------------------------------------------
' �������� ��������� ������ � ListObject � ����� ������������ ������ �� Resize
'-------------------------------------------------------------------------------
Private Sub UIAppendArrayToTable( _
    ByVal wsTarget As Worksheet, ByVal tbTarget As ListObject, _
    ByRef ArrDoc() As Variant, ByVal ArrSizeX As Long, _
    ByVal checkColA As Long, ByVal checkColB As Long)

    Dim nAdd As Long
    Dim startRow As Long
    Dim loObj As Object

    nAdd = UBound(ArrDoc, 1) - LBound(ArrDoc, 1) + 1
    If nAdd <= 0 Then Exit Sub

    If tbTarget.DataBodyRange Is Nothing Then
        startRow = tbTarget.HeaderRowRange.Row + 1
    ElseIf tbTarget.ListRows.count = 1 _
           And Len(UICleanStr(tbTarget.DataBodyRange.Cells(1, checkColA).Value2)) = 0 _
           And Len(UICleanStr(tbTarget.DataBodyRange.Cells(1, checkColB).Value2)) = 0 Then
        startRow = tbTarget.DataBodyRange.Row
    Else
        startRow = tbTarget.DataBodyRange.Row + tbTarget.ListRows.count
    End If

    wsTarget.Range(wsTarget.Cells(startRow, 1), wsTarget.Cells(startRow + nAdd - 1, ArrSizeX)).value = ArrDoc

    If tbTarget.DataBodyRange Is Nothing Or (startRow + nAdd - 1) > (tbTarget.HeaderRowRange.Row + tbTarget.ListRows.count) Then
        Set loObj = tbTarget
        loObj.Resize wsTarget.Range(wsTarget.Cells(tbTarget.HeaderRowRange.Row, 1), _
                                    wsTarget.Cells(startRow + nAdd - 1, tbTarget.ListColumns.count))
    End If
End Sub

Private Function UIConfirmSkipDuplicate( _
    ByVal Number As String, ByVal RangeToSearch As Range, _
    ByVal dlgTitle As String, ByVal docWord As String, ByVal silent As Boolean) As Boolean

    Dim docExist As Boolean
    Dim msgExist As VbMsgBoxResult

    If Len(Number) = 0 Or RangeToSearch Is Nothing Then Exit Function
    On Error Resume Next
    docExist = FindValue(Number, RangeToSearch)
    On Error GoTo 0

    If docExist Then
        If silent Then
            UIConfirmSkipDuplicate = True
        Else
            msgExist = MsgBox(docWord & ": " & Number & " ��� ���������� � �������. ��� ���� ��������?", vbYesNo, dlgTitle)
            UIConfirmSkipDuplicate = (msgExist = vbNo)
        End If
    End If
End Function

Private Function UIReadText(ByVal ws As Worksheet, ByVal rngName As String) As String
    On Error Resume Next
    UIReadText = UICleanStr(ws.Range(rngName).value)
    On Error GoTo 0
End Function

Private Function UIReadDate(ByVal ws As Worksheet, ByVal rngName As String) As Date
    Dim v As Variant
    On Error Resume Next
    v = ws.Range(rngName).value
    On Error GoTo 0
    If IsDate(v) Then
        UIReadDate = CDate(v)
    Else
        UIReadDate = Date
    End If
End Function

Private Function UICleanStr(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    UICleanStr = Trim$(CStr(v))
End Function

Private Function UISafeNum(ByVal v As Variant) As Double
    Dim s As String, decSep As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
            UISafeNum = CDbl(v)
            Exit Function
    End Select
    s = Trim$(Replace(Replace(CStr(v), ChrW(160), vbNullString), " ", vbNullString))
    If Len(s) = 0 Then Exit Function
    decSep = Application.DecimalSeparator
    s = Replace(Replace(s, ".", decSep), ",", decSep)
    If IsNumeric(s) Then UISafeNum = CDbl(s)
End Function
