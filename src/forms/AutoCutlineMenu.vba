Option Explicit

Private normalOffset As String
Private joinOffset As String
Private showingJoinOffset As Boolean

Private Sub chkJoinLine_Click()
    UpdateModeControls
End Sub

Private Sub chkReverse_Click()
    ' Reverse hanya aktif pada mode Die A dan membalik arah serta Z-order segmen vertikal per kolom.
End Sub


Private Sub optKissA_Click()
    UpdateModeControls
End Sub

Private Sub UserForm_Initialize()
    normalOffset = "1"
    joinOffset = "0"
    showingJoinOffset = False
    Me.txbOffset.Value = normalOffset
    Me.chkJoinLine.Value = False
    Me.chkReverse.Value = False
    Me.optDieA.Value = True
    UpdateModeControls
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdProcess_Click()
    Dim offsetMm As Double
    Dim isDieA As Boolean, isHiDie As Boolean, isKissA As Boolean, reverseVertical As Boolean

    isDieA = Me.optDieA.Value
    isHiDie = Me.optHiDie.Value
    isKissA = Me.optKissA.Value
    If Not isDieA And Not isHiDie And Not isKissA And Not Me.optHiKiss.Value Then
        MsgBox "Pilih mode Die A, HiDie, HiKiss, atau Kiss A.", vbExclamation, "AutoCutline"
        Exit Sub
    End If

    If Not TryReadOffset(CStr(Me.txbOffset.Value), offsetMm) Then
        MsgBox "Masukkan offset dalam mm, minimal 0. Contoh 2 atau 2,5.", _
               vbExclamation, "AutoCutline"
        Me.txbOffset.SetFocus
        Exit Sub
    End If

    On Error GoTo ProcessFailed
    If isDieA Then reverseVertical = CBool(Me.chkReverse.Value)
    ACLCreateBoundingBoxLines offsetMm, reverseVertical, includeDieAMarks:=isDieA, _
                              alternatePathDirections:=isHiDie, kissA:=isKissA, _
                              joinLine:=isKissA And Me.chkJoinLine.Value
    Unload Me
    Exit Sub

ProcessFailed:
    MsgBox Err.Description, vbExclamation, "AutoCutline"
End Sub

Private Sub optDieA_Click()
    UpdateModeControls
End Sub

Private Sub optHiDie_Click()
    UpdateModeControls
End Sub

Private Sub optHiKiss_Click()
    UpdateModeControls
End Sub

Private Sub UpdateModeControls()
    Dim useJoinOffset As Boolean

    Me.chkReverse.Enabled = Me.optDieA.Value
    Me.chkJoinLine.Enabled = Me.optKissA.Value
    useJoinOffset = Me.optKissA.Value And Me.chkJoinLine.Value
    If useJoinOffset = showingJoinOffset Then Exit Sub

    If useJoinOffset Then
        normalOffset = CStr(Me.txbOffset.Value)
        Me.txbOffset.Value = joinOffset
    Else
        joinOffset = CStr(Me.txbOffset.Value)
        Me.txbOffset.Value = normalOffset
    End If
    showingJoinOffset = useJoinOffset
End Sub

Private Function TryReadOffset(ByVal text As String, ByRef offsetMm As Double) As Boolean
    Dim separator As Long

    text = Replace$(Trim$(text), ",", ".")
    If text Like "*[!0-9.]*" Or Not (text Like "*[0-9]*") Then Exit Function
    separator = InStr(text, ".")
    If separator > 0 Then
        If InStr(separator + 1, text, ".") > 0 Then Exit Function
    End If

    On Error GoTo InvalidOffset
    offsetMm = Val(text)
    TryReadOffset = True
    Exit Function

InvalidOffset:
    offsetMm = 0#
End Function
