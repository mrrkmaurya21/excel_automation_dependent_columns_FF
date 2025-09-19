Attribute VB_Name = "modEngine"
Option Explicit

' Engine: when user selects an Item (col A) on an FF sheet,
' - BuildDropdownForRow fills a per-row block on Helper with Dimensions for that Item and
'   assigns DV to col B of that row.
' - FillValueForRow finds the Price for the chosen Item+Dimension and writes to col C.

Public Sub BuildDropdownForRow(ByVal wsForm As Worksheet, ByVal rowNum As Long)
    Dim itemName As String
    itemName = Trim$(CStr(wsForm.Cells(rowNum, 1).Value)) ' col A
    If Len(itemName) = 0 Then
        ' clear DV & helper block
        ClearHelperBlock rowNum
        On Error Resume Next
        wsForm.Cells(rowNum, 2).Validation.Delete
        On Error GoTo 0
        Exit Sub
    End If

    Dim dims As Variant
    dims = CollectDimensionsForItem(itemName) ' 1-D 0-based array; may be empty

    ' write to helper reserved block for this row
    Dim topRow As Long: topRow = HelperBlockTopRow(rowNum)
    Dim wsH As Worksheet: Set wsH = Worksheets(HELPER_SHEET)

    ' clear old
    wsH.Range(wsH.Cells(topRow, 3), wsH.Cells(topRow + BLOCK_SIZE - 1, 3)).ClearContents

    If Not IsEmpty(dims) Then
        Dim n As Long: n = UBound(dims) - LBound(dims) + 1
        wsH.Range(wsH.Cells(topRow, 3), wsH.Cells(topRow + n - 1, 3)).Value = _
            Application.WorksheetFunction.Transpose(dims)
        ' set DV on B cell of this row to block
        With wsForm.Cells(rowNum, 2).Validation
            .Delete
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
                 Operator:=xlBetween, _
                 Formula1:="=" & HELPER_SHEET & "!$C$" & topRow & ":$C$" & (topRow + n - 1)
            .IgnoreBlank = True
            .InCellDropdown = True
        End With
    Else
        ' no dims -> allow blank
        On Error Resume Next
        wsForm.Cells(rowNum, 2).Validation.Delete
        On Error GoTo 0
    End If
End Sub

Public Sub FillValueForRow(ByVal wsForm As Worksheet, ByVal rowNum As Long)
    Dim itemName As String, dimName As String
    itemName = Trim$(CStr(wsForm.Cells(rowNum, 1).Value)) ' A
    dimName = Trim$(CStr(wsForm.Cells(rowNum, 2).Value))   ' B
    If Len(itemName) = 0 Or Len(dimName) = 0 Then
        wsForm.Cells(rowNum, 3).ClearContents               ' C
        Exit Sub
    End If

    Dim wsD As Worksheet: Set wsD = Worksheets(DATA_SHEET)
    Dim lastRow As Long: lastRow = wsD.Cells(wsD.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    Dim i As Long, price
    For i = 2 To lastRow
        If StrComp(Trim$(CStr(wsD.Cells(i, 1).Value)), itemName, vbTextCompare) = 0 _
        And StrComp(Trim$(CStr(wsD.Cells(i, 2).Value)), dimName, vbTextCompare) = 0 Then
            price = wsD.Cells(i, 3).Value
            wsForm.Cells(rowNum, 3).Value = price
            Exit Sub
        End If
    Next

    ' if not found
    wsForm.Cells(rowNum, 3).ClearContents
End Sub

' ========== helper internals ==========
Private Function CollectDimensionsForItem(ByVal itemName As String) As Variant
    Dim wsD As Worksheet: Set wsD = Worksheets(DATA_SHEET)
    Dim lastRow As Long: lastRow = wsD.Cells(wsD.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Function

    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1 ' text

    Dim r As Long, it As String, dimv As String
    For r = 2 To lastRow
        it = Trim$(CStr(wsD.Cells(r, 1).Value))
        If StrComp(it, itemName, vbTextCompare) = 0 Then
            dimv = Trim$(CStr(wsD.Cells(r, 2).Value))
            If Len(dimv) > 0 Then If Not dict.Exists(dimv) Then dict.Add dimv, 1
        End If
    Next

    If dict.Count = 0 Then Exit Function

    Dim arr() As String, i As Long, k
    ReDim arr(0 To dict.Count - 1): i = 0
    For Each k In dict.Keys
        arr(i) = CStr(k): i = i + 1
    Next
    CollectDimensionsForItem = arr
End Function

Private Function HelperBlockTopRow(ByVal formRow As Long) As Long
    ' reserve a vertical block of BLOCK_SIZE rows per form row, starting at Helper!C2
    ' block top = 2 + (row-2)*BLOCK_SIZE
    HelperBlockTopRow = 2 + (formRow - 2) * BLOCK_SIZE
End Function

Private Sub ClearHelperBlock(ByVal formRow As Long)
    Dim wsH As Worksheet: Set wsH = Worksheets(HELPER_SHEET)
    Dim topRow As Long: topRow = HelperBlockTopRow(formRow)
    wsH.Range(wsH.Cells(topRow, 3), wsH.Cells(topRow + BLOCK_SIZE - 1, 3)).ClearContents
End Sub


