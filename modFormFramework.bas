Attribute VB_Name = "modFormFramework"
Option Explicit

Public Function IsFormSheet(ByVal ws As Worksheet) As Boolean
    ' case-insensitive, space-safe prefix check
    Dim pref As String, nm As String
    pref = LCase$(FORM_PREFIX)
    nm = LCase$(Trim$(ws.Name))
    IsFormSheet = (Left$(nm, Len(pref)) = pref)
End Function

Public Sub ColorTabForSheet(ByVal Sh As Object)
    On Error Resume Next
    Dim ws As Worksheet: Set ws = Sh
    If ws Is Nothing Then Exit Sub

    Dim nm As String
    nm = LCase$(Trim$(ws.Name))

    Select Case nm
        Case LCase$(Trim$(DATA_SHEET)), LCase$(Trim$(HELPER_SHEET))
            ws.Tab.Color = RGB(191, 191, 191)    ' gray for Data/Helper
        Case Else
            If IsFormSheet(ws) Then
                ws.Tab.Color = RGB(146, 208, 80) ' green for FF...
            Else
                ws.Tab.Color = RGB(255, 0, 0)    ' red for others
            End If
    End Select
End Sub

Public Sub RecolorTabs_All()
    On Error Resume Next
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        ColorTabForSheet ws
    Next
End Sub

