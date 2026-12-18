Attribute VB_Name = "Module1"
Option Explicit

Public Sub ExportWorkbookAndMacrosForAI()
    Dim wb As Workbook
    Dim fso As Object
    Dim rootFolder As String
    Dim vbaFolder As String
    Dim sheetsFolder As String
    Dim timeStamp As String
    Dim vbComp As Object
    Dim ext As String
    Dim filePath As String
    Dim ws As Worksheet
    Dim exportedVbaCount As Long
    Dim exportedSheetCount As Long
    
    Set wb = ThisWorkbook
    
    If wb.Path = "" Then
        MsgBox "Спочатку збережіть файл Excel на диск, щоб визначити папку для експорту.", vbExclamation, "Експорт"
        Exit Sub
    End If
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    timeStamp = Format(Now, "yyyy-mm-dd_hh-nn-ss")
    rootFolder = fso.BuildPath(wb.Path, "AI_Export_" & fso.GetBaseName(wb.name) & "_" & timeStamp)
    vbaFolder = fso.BuildPath(rootFolder, "VBA_Modules")
    sheetsFolder = fso.BuildPath(rootFolder, "Sheets_Data")
    
    EnsureFolderExists fso, rootFolder
    EnsureFolderExists fso, vbaFolder
    EnsureFolderExists fso, sheetsFolder
    
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    ' 1. Експорт усіх компонентів VBA (модулі, класи, форми, листи/ThisWorkbook)
    For Each vbComp In wb.VBProject.VBComponents
        ext = GetVbComponentExtension(vbComp.Type)
        If ext <> "" Then
            filePath = fso.BuildPath(vbaFolder, SanitizeFileName(vbComp.name) & ext)
            vbComp.Export filePath
            exportedVbaCount = exportedVbaCount + 1
        End If
    Next vbComp
    
    ' 2. Експорт усіх аркушів (значення + формули + звіт по структурах/кнопках)
    For Each ws In wb.Worksheets
        ExportWorksheetData ws, sheetsFolder, fso
        exportedSheetCount = exportedSheetCount + 1
    Next ws
    
    ExportWorkbookSummary wb, rootFolder, fso, exportedVbaCount, exportedSheetCount
    
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    
    MsgBox "Експорт завершено!" & vbCrLf & _
           "Модулів VBA експортовано: " & exportedVbaCount & vbCrLf & _
           "Аркушів експортовано: " & exportedSheetCount & vbCrLf & _
           "Папка: " & rootFolder, vbInformation, "Готово"
    Exit Sub

ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Помилка під час експорту:" & vbCrLf & _
           "Код: " & Err.Number & vbCrLf & _
           "Опис: " & Err.Description & vbCrLf & vbCrLf & _
           "Перевірте, чи увімкнено 'Довіряти доступу до об'єктної моделі проєкту VBA' у налаштуваннях безпеки Excel.", _
           vbCritical, "Помилка експорту"
End Sub

Private Sub ExportWorksheetData(ByVal ws As Worksheet, ByVal targetFolder As String, ByVal fso As Object)
    Dim baseName As String
    Dim valuesCsvPath As String
    Dim formulasCsvPath As String
    Dim metaTxtPath As String
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long
    Dim c As Long
    Dim tsVal As Object
    Dim tsFrm As Object
    Dim tsMeta As Object
    Dim lineVal As String
    Dim lineFrm As String
    Dim shp As Shape
    
    baseName = SanitizeFileName(ws.name)
    valuesCsvPath = fso.BuildPath(targetFolder, baseName & "_values.csv")
    formulasCsvPath = fso.BuildPath(targetFolder, baseName & "_formulas.csv")
    metaTxtPath = fso.BuildPath(targetFolder, baseName & "_meta.txt")
    
    lastRow = GetLastUsedRow(ws)
    lastCol = GetLastUsedCol(ws)
    
    Set tsVal = fso.CreateTextFile(valuesCsvPath, True, True)   ' UTF-8
    Set tsFrm = fso.CreateTextFile(formulasCsvPath, True, True) ' UTF-8
    Set tsMeta = fso.CreateTextFile(metaTxtPath, True, True)    ' UTF-8
    
    tsMeta.WriteLine "SheetName: " & ws.name
    tsMeta.WriteLine "CodeName: " & ws.CodeName
    tsMeta.WriteLine "Visible: " & ws.Visible
    tsMeta.WriteLine "LastRow: " & lastRow
    tsMeta.WriteLine "LastCol: " & lastCol
    tsMeta.WriteLine "ShapesCount: " & ws.Shapes.count
    
    For Each shp In ws.Shapes
        On Error Resume Next
        tsMeta.WriteLine "Shape | Name=" & shp.name & _
                         " | Type=" & shp.Type & _
                         " | Text=" & Replace(Replace(shp.AlternativeText, vbCr, " "), vbLf, " ") & _
                         " | Caption=" & Replace(Replace(shp.TextFrame2.TextRange.text, vbCr, " "), vbLf, " ") & _
                         " | OnAction=" & shp.OnAction & _
                         " | TopLeft=" & shp.TopLeftCell.Address(False, False)
        Err.Clear
        On Error GoTo 0
    Next shp
    
    If lastRow >= 1 And lastCol >= 1 Then
        For r = 1 To lastRow
            lineVal = ""
            lineFrm = ""
            For c = 1 To lastCol
                If c > 1 Then
                    lineVal = lineVal & ";"
                    lineFrm = lineFrm & ";"
                End If
                lineVal = lineVal & CsvEscape(CStr(ws.Cells(r, c).value))
                lineFrm = lineFrm & CsvEscape(CStr(ws.Cells(r, c).Formula))
            Next c
            tsVal.WriteLine lineVal
            tsFrm.WriteLine lineFrm
        Next r
    End If
    
    tsVal.Close
    tsFrm.Close
    tsMeta.Close
End Sub

Private Sub ExportWorkbookSummary(ByVal wb As Workbook, ByVal rootFolder As String, ByVal fso As Object, _
                                  ByVal vbaCount As Long, ByVal sheetCount As Long)
    Dim summaryPath As String
    Dim ts As Object
    Dim ws As Worksheet
    Dim nm As name
    
    summaryPath = fso.BuildPath(rootFolder, "00_Workbook_Summary.txt")
    Set ts = fso.CreateTextFile(summaryPath, True, True)
    
    ts.WriteLine "Workbook: " & wb.name
    ts.WriteLine "FullName: " & wb.FullName
    ts.WriteLine "ExportedAt: " & Format(Now, "yyyy-mm-dd hh:nn:ss")
    ts.WriteLine "VBA Components Exported: " & vbaCount
    ts.WriteLine "Worksheets Exported: " & sheetCount
    ts.WriteLine ""
    ts.WriteLine "--- Worksheets Order ---"
    For Each ws In wb.Worksheets
        ts.WriteLine ws.Index & ". " & ws.name & " (CodeName: " & ws.CodeName & ", Visible: " & ws.Visible & ")"
    Next ws
    
    ts.WriteLine ""
    ts.WriteLine "--- Named Ranges ---"
    For Each nm In wb.names
        On Error Resume Next
        ts.WriteLine nm.name & " -> " & nm.RefersTo
        Err.Clear
        On Error GoTo 0
    Next nm
    
    ts.Close
End Sub

Private Function GetVbComponentExtension(ByVal compType As Long) As String
    ' 1 = vbext_ct_StdModule
    ' 2 = vbext_ct_ClassModule
    ' 3 = vbext_ct_MSForm
    ' 100 = vbext_ct_Document
    Select Case compType
        Case 1: GetVbComponentExtension = ".bas"
        Case 2: GetVbComponentExtension = ".cls"
        Case 3: GetVbComponentExtension = ".frm"
        Case 100: GetVbComponentExtension = ".cls"
        Case Else: GetVbComponentExtension = ".txt"
    End Select
End Function

Private Function GetLastUsedRow(ByVal ws As Worksheet) As Long
    Dim fCell As Range
    On Error Resume Next
    Set fCell = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, _
                             LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If Not fCell Is Nothing Then
        GetLastUsedRow = fCell.Row
    Else
        GetLastUsedRow = 0
    End If
End Function

Private Function GetLastUsedCol(ByVal ws As Worksheet) As Long
    Dim fCell As Range
    On Error Resume Next
    Set fCell = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, _
                             LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    If Not fCell Is Nothing Then
        GetLastUsedCol = fCell.Column
    Else
        GetLastUsedCol = 0
    End If
End Function

Private Function CsvEscape(ByVal textVal As String) As String
    Dim cleaned As String
    cleaned = Replace(textVal, """", """""")
    CsvEscape = """" & cleaned & """"
End Function

Private Function SanitizeFileName(ByVal fileName As String) As String
    Dim badChars As Variant
    Dim ch As Variant
    Dim res As String
    
    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    res = fileName
    For Each ch In badChars
        res = Replace(res, CStr(ch), "_")
    Next ch
    SanitizeFileName = res
End Function

Private Sub EnsureFolderExists(ByVal fso As Object, ByVal folderPath As String)
    If Not fso.FolderExists(folderPath) Then
        fso.CreateFolder folderPath
    End If
End Sub

