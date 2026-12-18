Attribute VB_Name = "Task2_RemoveNavigation"
Option Explicit

' =============================================================================
' Task 2: Видалення посилання "Підрозділи" з навігації
' Шлях: Меню > Інвентаризаційний опис НА > Додаток 47 (2) > Підрозділи
' =============================================================================

Sub RemovePidrozdiliNavigation()
    ' Ця процедура шукає та видаляє гіперпосилання або кнопки з текстом "Підрозділи"
    ' на аркушах "Меню", "Інвентаризаційний опис НА" та "Додаток 47 (2)"
    
    Dim ws As Worksheet
    Dim shp As Shape
    Dim hl As Hyperlink
    Dim rng As Range
    Dim foundCount As Long
    
    foundCount = 0
    
    On Error Resume Next
    
    ' Перевіряємо аркуші: Меню, Інвентаризаційний опис НА, Додаток 47 (2)
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = "Меню" Or ws.Name = "Інвентаризаційний опис НА" Or ws.Name = "Додаток 47 (2)" Then
            
            ' 1. Видалення гіперпосилань із текстом "Підрозділи"
            For Each hl In ws.Hyperlinks
                If InStr(1, hl.TextToDisplay, "Підрозділ", vbTextCompare) > 0 Then
                    hl.Delete
                    foundCount = foundCount + 1
                End If
            Next hl
            
            ' 2. Видалення кнопок із текстом "Підрозділи"
            For Each shp In ws.Shapes
                If shp.Type = msoFormControl Or shp.Type = msoAutoShape Then
                    On Error Resume Next
                    If InStr(1, shp.TextFrame.Characters.Text, "Підрозділ", vbTextCompare) > 0 Then
                        shp.Delete
                        foundCount = foundCount + 1
                    End If
                    On Error GoTo 0
                End If
            Next shp
            
            ' 3. Видалення текстових клітинок із посиланням "Підрозділи"
            For Each rng In ws.UsedRange.Cells
                If InStr(1, rng.Text, "Підрозділ", vbTextCompare) > 0 Then
                    ' Перевіряємо, чи це кнопка/гіперпосилання
                    On Error Resume Next
                    If Not rng.Hyperlinks Is Nothing Then
                        If rng.Hyperlinks.Count > 0 Then
                            rng.Hyperlinks(1).Delete
                            foundCount = foundCount + 1
                        End If
                    End If
                    On Error GoTo 0
                End If
            Next rng
        End If
    Next ws
    
    On Error GoTo 0
    
    If foundCount > 0 Then
        MsgBox "Видалено " & foundCount & " посилань на 'Підрозділи' з навігації.", vbInformation, "Task 2"
    Else
        MsgBox "Посилання на 'Підрозділи' не знайдено.", vbInformation, "Task 2"
    End If
End Sub
