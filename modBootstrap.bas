Attribute VB_Name = "modBootstrap"
Option Explicit

' ---------- Sheet bootstrap & utilities ----------

Public Function GetSheetByName(ByVal nm As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If LCase$(Trim$(ws.Name)) = LCase$(Trim$(nm)) Then
            Set GetSheetByName = ws
            Exit Function
        End If
    Next
End Function

Public Sub EnsureHelperSheet()
    Dim wsH As Worksheet
    Set wsH = GetSheetByName(HELPER_SHEET)
    If wsH Is Nothing Then
        ' Create Helper at end; *no headers* created
        Set wsH = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        On Error Resume Next
        wsH.Name = HELPER_SHEET
        On Error GoTo 0
    End If
End Sub

Public Sub EnsureCoreSheets()
    ' Make sure Helper exists before any list writes
    EnsureHelperSheet
End Sub

' ---------- One-click repair for you to run ----------
Public Sub RepairTabsAndLists_UI()
    On Error GoTo Done
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    EnsureCoreSheets
    Rebuild_ItemList            ' from modItems
    RecolorTabs_All             ' from modFormFramework

Done:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

Public Sub Bootstrap_AfterOpen_Safe()
    On Error GoTo Done
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    EnsureCoreSheets
    Rebuild_ItemList          ' builds ItemList + applies DV

    ' NOTE: live search **not** auto-started; user will run LiveSearch_On

Done:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
End Sub

