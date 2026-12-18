Attribute VB_Name = "Task4_AddButtons"
Option Explicit

' =============================================================================
' Task 4: ��������� ������ �� ������ "�����", "��������", "�������"
' =============================================================================

Sub AddButtonsToDocSheets()
    ' ��������� 2 ������ �� ������� ����� � ��������� �� �������� UpdateAllDocSheets �� SelectScansFolder
    
    On Error Resume Next
    
    ' 1. ����� "�����"
    Call AddTwoButtonsToSheet("�����", "UpdateAllDocSheets", "SelectScansFolder")
    
    ' 2. ����� "��������"
    Call AddTwoButtonsToSheet("��������", "UpdateAllDocSheets", "SelectScansFolder")
    
    ' 3. ����� "�������"
    Call AddTwoButtonsToSheet("�������", "UpdateAllDocSheets", "SelectScansFolder")
    
    On Error GoTo 0
    
    MsgBox "������ ������ �������� �� ������ '�����', '��������', '�������'.", vbInformation, "Task 4"
End Sub

Private Sub AddTwoButtonsToSheet(ByVal sheetName As String, ByVal macro1 As String, ByVal macro2 As String)
    Dim ws As Worksheet
    Dim btn1 As Button, btn2 As Button
    Dim existingBtn As Shape
    
    Set ws = ThisWorkbook.Worksheets(sheetName)
    
    ' ��������, �� � ��� ������ � ������ ������
    For Each existingBtn In ws.Shapes
        If existingBtn.Type = msoFormControl Then
            If InStr(1, existingBtn.Name, "btnUpdate", vbTextCompare) > 0 Or _
               InStr(1, existingBtn.Name, "btnSelect", vbTextCompare) > 0 Then
                existingBtn.Delete
            End If
        End If
    Next existingBtn
    
    ' ������ 1: "������� ����" (������� UpdateAllDocSheets)
    Set btn1 = ws.Buttons.Add(10, 10, 120, 30)
    With btn1
        .Name = "btnUpdate_" & sheetName
        .Text = "������� ����"
        .OnAction = "'" & ThisWorkbook.Name & "'!DocFlowReports." & macro1
        .Font.Name = "Calibri"
        .Font.Size = 10
        .Font.Bold = True
    End With
    
    ' ������ 2: "������ ����" (������� SelectScansFolder)
    Set btn2 = ws.Buttons.Add(140, 10, 120, 30)
    With btn2
        .Name = "btnSelect_" & sheetName
        .Text = "������ ����"
        .OnAction = "'" & ThisWorkbook.Name & "'!DocFlowReports." & macro2
        .Font.Name = "Calibri"
        .Font.Size = 10
        .Font.Bold = True
    End With
End Sub
