VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Аркуш21"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    If Not Intersect(Target, Me.Range("B1:B4")) Is Nothing Then
        Application.EnableEvents = False
        On Error GoTo SafeEnd
        If IsError(Me.Range("B1").value) Or Left$(CStr(Me.Range("B1").Formula), 1) = "=" Then
            Me.Range("B1").NumberFormat = "@"
            Me.Range("B1").value = "=Все майно"
        End If
        Application.EnableEvents = True
        UpdateZvedenaVidomist
    End If
    Exit Sub
SafeEnd:
    Application.EnableEvents = True
End Sub

