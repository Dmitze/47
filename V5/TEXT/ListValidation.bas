Attribute VB_Name = "ListValidation"
Option Explicit

Sub SyncListsAndValidationFromOldWorkbook()
    Dim fd As FileDialog
    Dim oldPath As String
    Dim wbOld As Workbook
    Dim wbNew As Workbook
    Dim nm As name
    Dim nmName As String
    Dim refStr As String
    Dim nmVisible As Boolean
    Dim wsOld As Worksheet
    Dim wsNew As Worksheet
    Dim cellOld As Range
    Dim cellNew As Range
    Dim f1 As String, f2 As String
    Dim vType As Long, vAlert As Long, vOp As Long
    Dim vIgnoreBlank As Boolean, vInCellDropDown As Boolean
    Dim vShowInput As Boolean, vShowError As Boolean
    Dim vInputTitle As String, vInputMsg As String
    Dim vErrTitle As String, vErrMsg As String
    Dim namesRestored As Long
    Dim cellsRestored As Long
    Dim errCode As Long, errMsg As String

    Set wbNew = ThisWorkbook

    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Оберіть стару робочу книгу, де працюють списки на всіх аркушах"
        .Filters.Clear
        .Filters.Add "Книги Excel", "*.xlsm; *.xlsb; *.xlsx; *.xls"
        .AllowMultiSelect = False
        If .show <> -1 Then Exit Sub
        oldPath = .SelectedItems(1)
    End With

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.AskToUpdateLinks = False

    On Error GoTo ErrHandler
    Set wbOld = Workbooks.Open(fileName:=oldPath, ReadOnly:=True, UpdateLinks:=False)

    ' 1. Відновлюємо іменовані діапазони рівня книги (Workbook scope)
    For Each nm In wbOld.names
        nmName = ""
        refStr = ""
        nmVisible = True

        On Error Resume Next
        nmName = CStr(nm.name)
        refStr = CStr(nm.RefersTo)
        nmVisible = CBool(nm.Visible)
        On Error GoTo ErrHandler

        ' Пропускаємо локальні імена аркушів (містять "!") та биті посилання
        If Len(nmName) > 0 And Len(refStr) > 0 And InStr(1, nmName, "!", vbTextCompare) = 0 Then
            If InStr(1, refStr, "#REF!", vbTextCompare) = 0 And _
               InStr(1, refStr, "#ПОСИЛ!", vbTextCompare) = 0 And _
               InStr(1, refStr, "#NAME?", vbTextCompare) = 0 And _
               InStr(1, refStr, "#ІМ'Я?", vbTextCompare) = 0 Then

                If InStr(1, refStr, "Довідники", vbTextCompare) > 0 Or _
                   Left$(LCase$(nmName), 1) = "l" Or _
                   InStr(1, nmName, "440", vbTextCompare) > 0 Or _
                   InStr(1, nmName, "MRP", vbTextCompare) > 0 Or _
                   InStr(1, nmName, "Unit", vbTextCompare) > 0 Or _
                   InStr(1, nmName, "People", vbTextCompare) > 0 Then

                    On Error Resume Next
                    wbNew.names(nmName).Delete
                    Err.Clear
                    wbNew.names.Add name:=nmName, RefersTo:=refStr, Visible:=nmVisible
                    If Err.Number = 0 Then namesRestored = namesRestored + 1
                    Err.Clear
                    On Error GoTo ErrHandler
                End If
            End If
        End If
    Next nm

    ' 2. Копіюємо правила перевірки даних (Validation) для списків зі старих аркушів у нові
    For Each wsOld In wbOld.Worksheets
        If StrComp(wsOld.name, "Довідники", vbTextCompare) <> 0 And _
           StrComp(wsOld.name, "База", vbTextCompare) <> 0 Then

            Set wsNew = Nothing
            On Error Resume Next
            Set wsNew = wbNew.Worksheets(wsOld.name)
            On Error GoTo ErrHandler

            If Not wsNew Is Nothing Then
                Dim valRange As Range
                Set valRange = Nothing
                On Error Resume Next
                Set valRange = wsOld.Cells.SpecialCells(xlCellTypeAllValidation)
                On Error GoTo ErrHandler

                If Not valRange Is Nothing Then
                    For Each cellOld In valRange.Cells
                        vType = 0
                        On Error Resume Next
                        vType = cellOld.Validation.Type
                        On Error GoTo ErrHandler

                        If vType = xlValidateList Then
                            f1 = "": f2 = ""
                            vAlert = xlValidAlertStop
                            vOp = xlBetween
                            vIgnoreBlank = True
                            vInCellDropDown = True
                            vShowInput = False
                            vShowError = True
                            vInputTitle = "": vInputMsg = ""
                            vErrTitle = "": vErrMsg = ""

                            On Error Resume Next
                            f1 = CStr(cellOld.Validation.Formula1)
                            f2 = CStr(cellOld.Validation.Formula2)
                            vAlert = cellOld.Validation.AlertStyle
                            vOp = cellOld.Validation.Operator
                            vIgnoreBlank = cellOld.Validation.IgnoreBlank
                            vInCellDropDown = cellOld.Validation.InCellDropdown
                            vShowInput = cellOld.Validation.ShowInput
                            vShowError = cellOld.Validation.ShowError
                            vInputTitle = CStr(cellOld.Validation.InputTitle)
                            vInputMsg = CStr(cellOld.Validation.InputPrompt)
                            vErrTitle = CStr(cellOld.Validation.ErrorTitle)
                            vErrMsg = CStr(cellOld.Validation.ErrorMessage)
                            On Error GoTo ErrHandler

                            If Len(f1) > 0 Then
                                Set cellNew = wsNew.Range(cellOld.Address)
                                On Error Resume Next
                                cellNew.Validation.Delete
                                Err.Clear
                                cellNew.Validation.Add Type:=xlValidateList, AlertStyle:=vAlert, Operator:=vOp, Formula1:=f1
                                If Err.Number = 0 Then
                                    cellNew.Validation.IgnoreBlank = vIgnoreBlank
                                    cellNew.Validation.InCellDropdown = vInCellDropDown
                                    cellNew.Validation.ShowInput = vShowInput
                                    cellNew.Validation.ShowError = vShowError
                                    If Len(vInputTitle) > 0 Then cellNew.Validation.InputTitle = vInputTitle
                                    If Len(vInputMsg) > 0 Then cellNew.Validation.InputPrompt = vInputMsg
                                    If Len(vErrTitle) > 0 Then cellNew.Validation.ErrorTitle = vErrTitle
                                    If Len(vErrMsg) > 0 Then cellNew.Validation.ErrorMessage = vErrMsg
                                    cellsRestored = cellsRestored + 1
                                End If
                                Err.Clear
                                On Error GoTo ErrHandler
                            End If
                        End If
                    Next cellOld
                End If
            End If
        End If
    Next wsOld

    On Error Resume Next
    If Not wbOld Is Nothing Then
        wbOld.Close SaveChanges:=False
        Set wbOld = Nothing
    End If
    wbNew.Calculate
    On Error GoTo ErrHandler

    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.AskToUpdateLinks = True

    MsgBox "Синхронізацію завершено." & vbCrLf & _
           "Іменованих діапазонів оновлено: " & namesRestored & vbCrLf & _
           "Комірок зі списками відновлено: " & cellsRestored, vbInformation, "Відновлення списків"
    Exit Sub

ErrHandler:
    errCode = Err.Number
    errMsg = Err.Description
    On Error Resume Next
    If Not wbOld Is Nothing Then
        wbOld.Close SaveChanges:=False
        Set wbOld = Nothing
    End If
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.AskToUpdateLinks = True
    MsgBox "Помилка (" & errCode & "): " & errMsg, vbCritical, "Помилка"
End Sub

