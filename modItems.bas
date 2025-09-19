Attribute VB_Name = "modItems"
Option Explicit

' Build unique Item list from Data!Item, put to Helper!A2:A..., name it ItemList,
' and apply DV to A2:A on all FF sheets (capped rows).
Public Sub Rebuild_ItemList()
    Dim wsD As Worksheet, wsH As Worksheet
    Dim colItems As Long, lastRow As Long
    Dim dict As Object, r As Long, v
    Dim arrOut() As String, i As Long
    Dim rngDump As Range
    Dim scr As Boolean, evt As Boolean, calc As XlCalculation

    ' performance guards
    On Error Resume Next
    scr = Application.ScreenUpdating
    evt = Application.EnableEvents
    calc = Application.Calculation
    On Error GoTo 0

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    
    EnsureCoreSheets
    
    Set wsD = Worksheets(DATA_SHEET)
    Set wsH = Worksheets(HELPER_SHEET)

    colItems = FindHeaderColumn(wsD, "Item")
    If colItems = 0 Then colItems = 1

    lastRow = wsD.Cells(wsD.Rows.Count, colItems).End(xlUp).Row

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1 ' text

    If lastRow >= 2 Then
        For r = 2 To lastRow
            v = Trim$(CStr(wsD.Cells(r, colItems).Value))
            If Len(v) > 0 Then If Not dict.Exists(v) Then dict.Add v, 1
        Next
    End If

    ' clear and write unique items to Helper!A2:A
    wsH.Range("A2:A" & wsH.Rows.Count).ClearContents

    If dict.Count > 0 Then
        ReDim arrOut(0 To dict.Count - 1)
        i = 0
        Dim key
        For Each key In dict.Keys
            arrOut(i) = CStr(key): i = i + 1
        Next
        QuickSortString arrOut, LBound(arrOut), UBound(arrOut)

        Set rngDump = wsH.Range("A2").Resize(UBound(arrOut) - LBound(arrOut) + 1, 1)
        rngDump.Value = Application.WorksheetFunction.Transpose(arrOut)
        CreateOrResizeNamedRange "ItemList", rngDump
    Else
        CreateOrResizeNamedRange "ItemList", wsH.Range("A2")
    End If

    ApplyDVToAllFF

CleanUp:
    Application.Calculation = calc
    Application.EnableEvents = evt
    Application.ScreenUpdating = scr
End Sub

' Find a header in row 1
Public Function FindHeaderColumn(ByVal ws As Worksheet, ByVal headerText As String) As Long
    Dim c As Range
    On Error Resume Next
    For Each c In ws.Rows(1).SpecialCells(xlCellTypeConstants)
        If StrComp(Trim$(CStr(c.Value)), headerText, vbTextCompare) = 0 Then
            FindHeaderColumn = c.Column: Exit Function
        End If
    Next
    For Each c In ws.Rows(1).SpecialCells(xlCellTypeFormulas)
        If StrComp(Trim$(CStr(c.Value)), headerText, vbTextCompare) = 0 Then
            FindHeaderColumn = c.Column: Exit Function
        End If
    Next
End Function

Public Function IsFFSheet(ByVal ws As Worksheet) As Boolean
    IsFFSheet = (Left$(ws.Name, Len(FORM_PREFIX)) = FORM_PREFIX)
End Function

Public Function ReadItemListArray() As String()
    Dim wsH As Worksheet, lastRow As Long, arr As Variant
    Dim i As Long, outArr() As String

    Set wsH = Worksheets(HELPER_SHEET)
    lastRow = wsH.Cells(wsH.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Function

    arr = wsH.Range("A2:A" & lastRow).Value
    ReDim outArr(0 To UBound(arr, 1) - 1)
    For i = 1 To UBound(arr, 1)
        outArr(i - 1) = CStr(arr(i, 1))
    Next
    ReadItemListArray = outArr
End Function

' ---------- DV + helper ----------
Private Sub ApplyDVToAllFF()
    Dim ws As Worksheet, tgt As Range
    Dim last As Long, bottomRow As Long

    For Each ws In ThisWorkbook.Worksheets
        If IsFFSheet(ws) Then
            last = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
            If last < 2 Then last = 2

            bottomRow = last + 200
            If bottomRow < 400 Then bottomRow = 400
            If bottomRow > MAX_FORM_ROWS Then bottomRow = MAX_FORM_ROWS

            Set tgt = ws.Range("A2:A" & bottomRow)
            On Error Resume Next
            tgt.Validation.Delete
            tgt.Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
                               Operator:=xlBetween, Formula1:="=ItemList"
            tgt.Validation.IgnoreBlank = True
            ' Hide Excel's small DV arrow when live-search is enabled
            tgt.Validation.InCellDropdown = Not ENABLE_SEARCH_COMBO
            On Error GoTo 0
        End If
    Next ws
End Sub


Private Sub CreateOrResizeNamedRange(ByVal nm As String, ByVal rng As Range)
    Dim n As Name
    On Error Resume Next
    Set n = ThisWorkbook.Names(nm)
    On Error GoTo 0

    If rng Is Nothing Then Exit Sub

    If n Is Nothing Then
        ThisWorkbook.Names.Add Name:=nm, RefersTo:=rng
    Else
        n.RefersTo = rng
    End If
End Sub

Private Sub QuickSortString(ByRef A() As String, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, pivot As String, tmp As String
    i = lo: j = hi
    pivot = A((lo + hi) \ 2)
    Do While i <= j
        Do While StrComp(A(i), pivot, vbTextCompare) < 0: i = i + 1: Loop
        Do While StrComp(A(j), pivot, vbTextCompare) > 0: j = j - 1: Loop
        If i <= j Then
            tmp = A(i): A(i) = A(j): A(j) = tmp
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then QuickSortString A, lo, j
    If i < hi Then QuickSortString A, i, hi
End Sub


