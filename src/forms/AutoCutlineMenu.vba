Option Explicit

Private Sub chkReverse_Click()
' Reverse hanya aktif pada mode A3. Jika Reverse diaktifkan, arah path vertikal dibalik dan Z-order segmen dalam kolom yang sama dibalik.
End Sub

Private Sub UserForm_Initialize()
    Me.txbOffset.Value = "2"
    Me.chkReverse.Value = False
    Me.optA3.Value = True
    UpdateModeControls
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdProcess_Click()
    Dim offsetMm As Double

    If Not Me.optA3.Value Then
        MsgBox "Process saat ini tersedia untuk mode A3.", vbExclamation, "AutoCutline"
        Exit Sub
    End If

    If Not TryReadOffset(CStr(Me.txbOffset.Value), offsetMm) Then
        MsgBox "Masukkan offset dalam mm, minimal 0. Contoh 2 atau 2,5.", _
               vbExclamation, "AutoCutline"
        Me.txbOffset.SetFocus
        Exit Sub
    End If

    On Error GoTo ProcessFailed
    ACLCreateBoundingBoxLines offsetMm, CBool(Me.chkReverse.Value)
    Exit Sub

ProcessFailed:
    MsgBox Err.Description, vbExclamation, "AutoCutline"
End Sub

Private Sub optA3_Click()
    UpdateModeControls
End Sub

Private Sub optHiDie_Click()
    UpdateModeControls
End Sub

Private Sub optHiKiss_Click()
    UpdateModeControls
End Sub

Private Sub UpdateModeControls()
    Me.chkReverse.Enabled = Me.optA3.Value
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
