Attribute VB_Name = "MenuNavigation"
Option Explicit

'===============================================================================
' МОДУЛЬ: MenuNavigation
' Призначення: Навігація по головному меню та швидкий перехід між аркушами книги.
' Кодування: Windows-1251 (CP1251)
'===============================================================================

Public Sub GoToMenuSheet()
    GoToSheetByName "Меню"
End Sub

Public Sub GoToBaseSheet()
    GoToSheetByName "База"
End Sub

Public Sub GoToReleasesSheet()
    GoToSheetByName "Релізи"
End Sub

Public Sub GoToSheetByName(ByVal sheetName As String)
    Dim ws As Worksheet
    On Error GoTo ErrHandler

    Set ws = Nothing
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo ErrHandler

    If ws Is Nothing Then
        MsgBox "Аркуш «" & sheetName & "» не знайдено в книзі.", vbExclamation, "Навігація"
        Exit Sub
    End If

    If ws.Visible <> xlSheetVisible Then
        ws.Visible = xlSheetVisible
    End If

    ws.Activate
    ws.Range("A1").Select
    Exit Sub

ErrHandler:
    MsgBox "Не вдалося перейти на аркуш «" & sheetName & "»: " & Err.Description, vbExclamation, "Навігація"
End Sub
