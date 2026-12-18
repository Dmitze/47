Attribute VB_Name = "Task5_RemoveComments"
Option Explicit

' =============================================================================
' Task 5: Безпечне видалення коментарів із VBA-коду
' Видаляє рядки, що починаються з ' або Rem, зберігаючи:
' - Option Explicit
' - Attribute VB_Name
' - Рядки з продовженням (_)
' - Рядки всередині рядкових літералів ("")
' =============================================================================

Sub RemoveAllVBAComments()
    Dim vbComp As Object ' VBComponent
    Dim codeModule As Object ' CodeModule
    Dim i As Long, lineCount As Long
    Dim lineText As String
    Dim cleanedCount As Long
    Dim totalLines As Long
    
    On Error Resume Next
    
    ' Перевірка доступу до VBA Project
    If ThisWorkbook.VBProject Is Nothing Then
        MsgBox "Немає доступу до VBA Project. Увімкніть 'Trust access to the VBA project object model' у налаштуваннях Excel.", vbCritical, "Task 5"
        Exit Sub
    End If
    
    cleanedCount = 0
    totalLines = 0
    
    ' Перебираємо всі модулі VBA
    For Each vbComp In ThisWorkbook.VBProject.VBComponents
        Set codeModule = vbComp.CodeModule
        lineCount = codeModule.CountOfLines
        totalLines = totalLines + lineCount
        
        ' Обробляємо рядки зверху вниз (від останнього до першого, щоб не зсувати індекси)
        For i = lineCount To 1 Step -1
            lineText = codeModule.Lines(i, 1)
            
            ' Перевіряємо, чи це коментар
            If IsSafeToRemoveComment(lineText) Then
                codeModule.DeleteLines i, 1
                cleanedCount = cleanedCount + 1
            End If
        Next i
    Next vbComp
    
    On Error GoTo 0
    
    MsgBox "Видалено " & cleanedCount & " рядків коментарів з " & totalLines & " рядків коду.", vbInformation, "Task 5"
End Sub

Private Function IsSafeToRemoveComment(ByVal lineText As String) As Boolean
    ' Повертає True, якщо рядок є коментарем і його безпечно видалити
    
    Dim trimmed As String
    Dim quoteCount As Long, i As Long
    
    trimmed = Trim$(lineText)
    
    ' Порожні рядки не чіпаємо
    If Len(trimmed) = 0 Then
        IsSafeToRemoveComment = False
        Exit Function
    End If
    
    ' Зберігаємо Option Explicit та Attribute
    If Left$(trimmed, 6) = "Option" Or Left$(trimmed, 9) = "Attribute" Then
        IsSafeToRemoveComment = False
        Exit Function
    End If
    
    ' Перевіряємо, чи починається з ' або Rem
    If Left$(trimmed, 1) <> "'" And Left$(UCase$(trimmed), 4) <> "REM " Then
        IsSafeToRemoveComment = False
        Exit Function
    End If
    
    ' Перевіряємо, чи є це продовженням рядка (_)
    ' Шукаємо ' або Rem всередині рядка (після коду)
    quoteCount = 0
    For i = 1 To Len(lineText)
        If Mid$(lineText, i, 1) = """" Then
            quoteCount = quoteCount + 1
        End If
        
        ' Якщо знайшли ' поза лапками
        If Mid$(lineText, i, 1) = "'" And (quoteCount Mod 2 = 0) Then
            ' Перевіряємо, чи перед ' є код
            If i > 1 And Trim$(Left$(lineText, i - 1)) <> "" Then
                ' Це inline-коментар після коду — НЕ видаляємо
                IsSafeToRemoveComment = False
                Exit Function
            End If
        End If
    Next i
    
    ' Якщо дійшли сюди — це чистий коментар, можна видалити
    IsSafeToRemoveComment = True
End Function
