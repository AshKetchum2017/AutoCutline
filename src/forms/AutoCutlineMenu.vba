Option Explicit

Private Sub chkJoinLine_Click()

End Sub

Private Sub chkReverse_Click()
    ' Reverse hanya aktif pada mode Die A dan membalik arah serta Z-order segmen vertikal per kolom.
End Sub


Private Sub optKissA_Click()

End Sub

Private Sub UserForm_Initialize()
    Me.txbOffset.Value = "2"
    Me.chkReverse.Value = False
    Me.optDieA.Value = True
    UpdateModeControls
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdProcess_Click()
    Dim offsetMm As Double
    Dim isDieA As Boolean, isHiDie As Boolean, reverseVertical As Boolean

    isDieA = Me.optDieA.Value
    isHiDie = Me.optHiDie.Value
    If Not isDieA And Not isHiDie And Not Me.optHiKiss.Value Then
        MsgBox "Pilih mode Die A, HiDie, atau HiKiss.", vbExclamation, "AutoCutline"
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
                              alternatePathDirections:=isHiDie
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
    Me.chkReverse.Enabled = Me.optDieA.Value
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
