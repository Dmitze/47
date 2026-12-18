Attribute VB_Name = "Module2"
Option Explicit

Public Sub ExportAllVBAComponents()
    Dim wb As Workbook
    Dim vbProj As Object ' VBIDE.VBProject
    Dim comp As Object   ' VBIDE.VBComponent
    Dim exportFolder As String
    Dim ext As String
    Dim filePath As String
    Dim exportedCount As Long
    
    Set wb = ThisWorkbook
    
    ' Перевіряємо наявність доступу до об'єктної моделі VBA
    On Error Resume Next
    Set vbProj = wb.VBProject
    On Error GoTo 0
    
    If vbProj Is Nothing Then
        MsgBox "Немає доступу до VBProject." & vbCrLf & _
               "Увімкніть: Файл -> Параметри -> Центр керування безпекою -> " & _
               "Параметри центру керування безпекою -> Параметри макросів -> " & _
               "поставіть галочку 'Довіряти доступу до об'єктної моделі проєктів VBA'.", _
               vbExclamation, "Помилка доступу"
        Exit Sub
    End If
    
    If vbProj.Protection = 1 Then ' vbext_pp_locked
        MsgBox "Проєкт VBA захищений паролем. Експорт неможливий.", vbExclamation, "Захищений проєкт"
        Exit Sub
    End If
    
    ' Папка для експорту поруч із файлом таблиці (або Temp, якщо файл ще не збережено)
    If Len(wb.Path) > 0 Then
        exportFolder = wb.Path & "\VBA_Export_" & Format(Now, "yyyymmdd_hhnnss")
    Else
        exportFolder = Environ$("TEMP") & "\VBA_Export_" & Format(Now, "yyyymmdd_hhnnss")
    End If
    
    CreateFolderRecursive exportFolder
    
    For Each comp In vbProj.VBComponents
        ext = GetComponentExtension(comp.Type)
        
        If Len(ext) > 0 Then
            ' Пропускаємо порожні модулі документів (Sheet/ThisWorkbook), якщо немає коду
            If comp.Type = 100 And comp.CodeModule.CountOfLines <= 1 Then
                ' 1 рядок зазвичай Option Explicit або порожньо — пропускаємо
            Else
                filePath = exportFolder & "\" & comp.name & ext
                comp.Export filePath
                exportedCount = exportedCount + 1
            End If
        End If
    Next comp
    
    MsgBox "Експортовано компонентів: " & exportedCount & vbCrLf & _
           "Папка: " & exportFolder, vbInformation, "Готово"
End Sub

Private Function GetComponentExtension(ByVal compType As Long) As String
    Select Case compType
        Case 1: GetComponentExtension = ".bas"   ' Стандартний модуль (vbext_ct_StdModule)
        Case 2: GetComponentExtension = ".cls"   ' Клас (vbext_ct_ClassModule)
        Case 3: GetComponentExtension = ".frm"   ' Користувацька форма (vbext_ct_MSForm, плюс створиться .frx)
        Case 100: GetComponentExtension = ".cls"  ' Аркуші / ThisWorkbook (vbext_ct_Document)
        Case Else: GetComponentExtension = ""
    End Select
End Function

Private Sub CreateFolderRecursive(ByVal folderPath As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If Not fso.FolderExists(folderPath) Then
        Dim parentFolder As String
        parentFolder = fso.GetParentFolderName(folderPath)
        If Len(parentFolder) > 0 And Not fso.FolderExists(parentFolder) Then
            CreateFolderRecursive parentFolder
        End If
        fso.CreateFolder folderPath
    End If
End Sub

