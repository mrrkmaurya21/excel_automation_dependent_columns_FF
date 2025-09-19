VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Workbook_Open()
    On Error Resume Next

    ' Safe defaults at startup
    ENABLE_SEARCH_COMBO = False

    EnsureCoreSheets
    RecolorTabs_All

    ' Heavy work ko thoda delay karo so Excel UI stable ho
    Application.OnTime Now + TimeSerial(0, 0, 1), "Bootstrap_AfterOpen_Safe"
End Sub

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    On Error Resume Next
    RecolorTabs_All
    ' DO NOT init combos here automatically; user will turn them on with macro.
End Sub

' Dependent engine (re-entrancy guard)
Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Static busy As Boolean
    If busy Then Exit Sub

    On Error GoTo ExitHere
    If Not IsFormSheet(Sh) Then Exit Sub
    If Intersect(Target, Sh.Range("A:B")) Is Nothing Then Exit Sub

    busy = True

    Dim c As Range
    For Each c In Intersect(Target, Sh.Range("A:B"))
        If c.Row >= 2 Then
            If c.Column = 1 Then
                BuildDropdownForRow Sh, c.Row
                Sh.Cells(c.Row, 3).ClearContents
            ElseIf c.Column = 2 Then
                FillValueForRow Sh, c.Row
            End If
        End If
    Next c

ExitHere:
    busy = False
End Sub

' Live-search overlay trigger (only when user turns it ON)
Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    On Error Resume Next
    If ENABLE_SEARCH_COMBO Then MaybeShowCombo Sh, Target
End Sub

