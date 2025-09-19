Attribute VB_Name = "modFFSearchCombo"
Option Explicit

' One clsFFCombo per FF sheet
Private mCombos As Collection   ' of clsFFCombo

'========================= PUBLIC =========================

Public Sub InitFFCombos()
    Dim ws As Worksheet
    Dim arr As Variant                 ' Variant (not String())
    arr = ReadItemListArray()          ' may be empty; class accepts Variant

    If mCombos Is Nothing Then Set mCombos = New Collection

    For Each ws In ThisWorkbook.Worksheets
        If IsFFSheet(ws) Then
            EnsureSheetCombo ws, arr
        Else
            HideSheetCombo ws
        End If
    Next ws
End Sub

Public Sub HideAllCombos()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        HideSheetCombo ws
    Next ws
End Sub

Public Sub MaybeShowCombo(ByVal Sh As Object, ByVal Target As Excel.Range)
    On Error GoTo SafeExit

    If TypeOf Sh Is Worksheet Then
        Dim ws As Worksheet
        Set ws = Sh

        If IsFFSheet(ws) _
        And Not Intersect(Target, ws.Range("A2:A" & ws.Rows.Count)) Is Nothing _
        And Target.CountLarge = 1 Then

            ' Only show if the cell actually has List DV
            If Target.Validation.Type <> xlValidateList Then GoTo SafeExit

            Dim arr As Variant, ole As OLEObject, i As Long
            arr = ReadItemListArray()

            EnsureSheetCombo ws, arr
            Set ole = ws.OLEObjects("FF_ItemCombo")

            For i = 1 To mCombos.Count
                If mCombos(i).Host Is ws Then
                    mCombos(i).ShowOverCell Target
                    Exit For
                End If
            Next i
            Exit Sub
        End If
    End If

SafeExit:
    HideAllCombos
End Sub

'========================= INTERNAL =========================

Private Sub EnsureSheetCombo(ByVal ws As Worksheet, ByVal arr As Variant)
    Dim ole As OLEObject, cb As Object   ' late-bound to survive MSForms quirks
    Dim cls As clsFFCombo, i As Long

RetryCreate:
    ' 1) Get or create the ActiveX ComboBox
    On Error Resume Next
    Set ole = ws.OLEObjects("FF_ItemCombo")
    On Error GoTo 0

    If ole Is Nothing Then
        On Error Resume Next
        Set ole = ws.OLEObjects.Add(ClassType:="Forms.ComboBox.1", _
                                    Left:=ws.Range("A1").Left, Top:=ws.Range("A1").Top, _
                                    Width:=120, Height:=18)
        If Err.Number <> 0 Then GoTo InitFail ' ActiveX blocked / Forms missing
        On Error GoTo 0

        ole.Name = "FF_ItemCombo"
        ole.Visible = False
    End If

    ' 2) Get the underlying MSForms.ComboBox object
    Set cb = Nothing
    On Error Resume Next
    Set cb = ole.Object
    On Error GoTo 0
    If cb Is Nothing Then
        ' corrupt ActiveX: delete and recreate once
        On Error Resume Next
        ole.Delete
        On Error GoTo 0
        Set ole = Nothing
        GoTo RetryCreate
    End If

    ' 3) Find or create the clsFFCombo instance for this sheet
    If mCombos Is Nothing Then Set mCombos = New Collection
    For i = 1 To mCombos.Count
        If mCombos(i).Host Is ws Then
            Set cls = mCombos(i)
            Exit For
        End If
    Next i

    If cls Is Nothing Then
        Set cls = New clsFFCombo
        mCombos.Add cls
    End If

    ' 4) Ensure a sane list (Variant): if not an array and empty, stub it
    If Not IsArray(arr) Then
        If Len(CStr(arr)) = 0 Then arr = Array("")
    End If

    ' 5) Initialise class safely
    On Error GoTo InitFail
    cls.Init cb, ws, arr         ' <-- class Init must accept Variant (see clsFFCombo)
    cb.Visible = False
    Exit Sub

InitFail:
    ' Give a clear hint and bail gracefully (prevents yellow-highlight loop)
    MsgBox "Live-search combo could not be initialised on sheet '" & ws.Name & "'." & vbCrLf & _
           "Please check:" & vbCrLf & _
           "• Developer ? Design Mode is OFF" & vbCrLf & _
           "• Tools ? References ? 'Microsoft Forms 2.0 Object Library' is ticked (insert a UserForm once)" & vbCrLf & _
           "• Trust Center ? ActiveX settings allow 'Prompt' or 'Enable'" & vbCrLf & _
           "• Class module 'clsFFCombo' has Init(cb As MSForms.ComboBox, ws As Worksheet, masterList As Variant)", _
           vbExclamation, "Live Search Initialisation"
End Sub

Private Sub HideSheetCombo(ByVal ws As Worksheet)
    On Error Resume Next
    ws.OLEObjects("FF_ItemCombo").Object.Visible = False
End Sub


