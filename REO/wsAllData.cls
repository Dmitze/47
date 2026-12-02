VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "wsAllData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub Worksheet_BeforeRightClick(ByVal Target As Range, Cancel As Boolean)
    Dim lo As ListObject
    Dim cb As CommandBar
    Dim mainBtn As CommandBarControl
    Dim subBtn As CommandBarControl

    Set lo = Me.ListObjects("AllData")
    If lo.DataBodyRange Is Nothing Then Exit Sub
    If Intersect(Target, lo.DataBodyRange) Is Nothing Then Exit Sub

    Cancel = True
    Set cb = Application.CommandBars("Cell")

    On Error Resume Next
    cb.Controls("Додати в документ").Delete
    On Error GoTo 0

    Set mainBtn = cb.Controls.Add(Type:=msoControlPopup, Temporary:=True)
    mainBtn.Caption = "Додати в документ"

    Set subBtn = mainBtn.Controls.Add(Type:=msoControlButton)
    subBtn.Caption = "Заявка/Рапорт на отримання майна"
    subBtn.OnAction = "addFromTableRequest"

    cb.ShowPopup
End Sub

Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    RemoveCustomContextMenu
End Sub
