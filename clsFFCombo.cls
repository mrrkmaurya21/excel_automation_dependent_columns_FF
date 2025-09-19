VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsFFCombo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public WithEvents Cbx As MSForms.ComboBox
Attribute Cbx.VB_VarHelpID = -1
Public Host As Worksheet

Private mMaster() As String
Private mTarget As Range
Private mShowing As Boolean

' accepts Variant (not String array) to avoid type-mismatch
Public Sub Init(ByVal cb As MSForms.ComboBox, ByVal ws As Worksheet, ByVal masterList As Variant)
    Set Cbx = cb
    Set Host = ws
    AssignMaster masterList
    mShowing = False
    LoadList mMaster
    With Cbx
        .MatchEntry = fmMatchEntryNone
        .Style = fmStyleDropDownCombo
        .ListRows = 12
        .BoundColumn = 0
        .ColumnCount = 1
        .IntegralHeight = True
    End With
End Sub

Private Sub AssignMaster(ByVal src As Variant)
    On Error GoTo EmptyIt
    If IsArray(src) Then
        Dim lo As Long, hi As Long, i As Long
        lo = LBound(src): hi = UBound(src)
        ReDim mMaster(lo To hi)
        For i = lo To hi
            mMaster(i) = CStr(src(i))
        Next
        Exit Sub
    ElseIf Len(CStr(src)) > 0 Then
        ReDim mMaster(0 To 0)
        mMaster(0) = CStr(src)
        Exit Sub
    End If
EmptyIt:
    Erase mMaster
End Sub

Public Sub ShowOverCell(ByVal tgt As Range)
    Set mTarget = tgt
    With Cbx
        .Visible = True
        .Left = tgt.Left: .Top = tgt.Top
        .Width = tgt.Width: .Height = tgt.Height
        .ZOrder 0
        .Text = CStr(tgt.Value)
        .DropDown
        .Activate
        .SetFocus
    End With
End Sub

Public Sub HideNow()
    Cbx.Visible = False
End Sub

Private Sub CommitToCell(Optional ByVal forceText As String = "")
    On Error Resume Next
    Dim v As String
    If Len(forceText) > 0 Then
        v = forceText
    ElseIf Cbx.ListIndex >= 0 Then
        v = Cbx.List(Cbx.ListIndex)
    Else
        v = Cbx.Text
    End If
    If Not mTarget Is Nothing Then
        If Len(v) > 0 Then mTarget.Value = v
        mTarget.Select
    End If
    HideNow
End Sub

Private Sub LoadList(ByRef arr() As String)
    Dim i As Long
    Cbx.Clear
    If (Not Not arr) <> 0 Then
        For i = LBound(arr) To UBound(arr)
            If Len(arr(i)) > 0 Then Cbx.AddItem arr(i)
        Next
    End If
End Sub

Private Sub FilterList(ByVal q As String)
    Dim i As Long, n As Long, hit As Boolean
    Dim buff() As String
    If (Not Not mMaster) = 0 Then Exit Sub

    If Len(q) = 0 Then
        LoadList mMaster
        Exit Sub
    End If

    ReDim buff(LBound(mMaster) To UBound(mMaster))
    For i = LBound(mMaster) To UBound(mMaster)
        hit = (InStr(1, mMaster(i), q, vbTextCompare) > 0)
        If hit Then buff(n) = mMaster(i): n = n + 1
    Next

    If n = 0 Then
        Cbx.Clear
    Else
        ReDim Preserve buff(0 To n - 1)
        mShowing = True
        LoadList buff
        mShowing = False
        Cbx.DropDown
        Cbx.SelStart = Len(q): Cbx.SelLength = 0
    End If
End Sub

' filter on typing
Private Sub Cbx_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    FilterList Cbx.Text
End Sub

' commit via Enter / Tab / Esc
Private Sub Cbx_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Select Case KeyCode
        Case vbKeyReturn, vbKeyTab: CommitToCell: KeyCode = 0
        Case vbKeyEscape: HideNow: KeyCode = 0
    End Select
End Sub

Private Sub Cbx_Click()
    CommitToCell
End Sub

Private Sub Cbx_AfterUpdate()
    If Cbx.Visible Then CommitToCell
End Sub

Private Sub Cbx_LostFocus()
    If Cbx.Visible Then CommitToCell Cbx.Text
End Sub

