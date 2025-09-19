Attribute VB_Name = "modConfig"
Option Explicit

Public Const DATA_SHEET          As String = "Data"
Public Const HELPER_SHEET        As String = "Helper"
Public Const FORM_PREFIX         As String = "FF "
Public Const BLOCK_SIZE          As Long = 50
Public Const MAX_FORM_ROWS       As Long = 1000

' NOTE: was Const earlier. Make it a variable so we can toggle at runtime.
Public ENABLE_SEARCH_COMBO As Boolean   ' default False on open

' --- handy toggles you can run from Alt+F8 ---
Public Sub LiveSearch_On()
    ENABLE_SEARCH_COMBO = True
    Rebuild_ItemList        ' also refreshes DV & hides small DV arrow
    InitFFCombos            ' wire up overlay
End Sub

Public Sub LiveSearch_Off()
    ENABLE_SEARCH_COMBO = False
    HideAllCombos
    Rebuild_ItemList        ' re-apply DV with Excel's small arrow visible
End Sub

' (optional) ensure Design Mode off
Public Sub EnsureDesignModeOff()
    On Error Resume Next
    If Application.CommandBars.GetPressedMso("DesignMode") Then
        Application.CommandBars.ExecuteMso "DesignMode"
    End If
End Sub

