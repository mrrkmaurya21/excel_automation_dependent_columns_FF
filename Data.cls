VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    Static busy As Boolean
    If busy Then Exit Sub

    On Error GoTo ExitHere

    Dim colItems As Long
    colItems = modItems.FindHeaderColumn(Me, "Item")
    If colItems = 0 Then colItems = 1
    If Intersect(Target, Me.Columns(colItems)) Is Nothing Then Exit Sub

    busy = True
    Rebuild_ItemList
    If ENABLE_SEARCH_COMBO Then InitFFCombos

ExitHere:
    busy = False
End Sub

