Option Explicit

Private Const JOIN_TOLERANCE_MM As Double = 0.001
Private Const OUTLINE_WIDTH_MM As Double = 0.0762
Private Const DIE_A_MARK_LENGTH_MM As Double = 5#
Private Const DIE_A_MARK_GAP_MM As Double = 5#
Private Const DIE_A_MARK_CLEARANCE_MM As Double = 3#
Private Const DIE_A_HORIZONTAL_INSET_MM As Double = 20#
Private Const DIE_A_VERTICAL_INSET_MM As Double = 10#
Private Const HI_DIE_PATH_FRACTION As Double = 0.5
Private Const MARK_INDEX As Long = 0
Private Const GROUP_PROPERTY As String = "Rin.AutoCutline"
Private Const GROUP_ROLE_INDEX As Long = 1
Private Const TARGET_GROUP_ROLE As String = "Targets"
Private Const CUTLINE_GROUP_ROLE As String = "Cutlines"

Private Type CutSegment
    Axis As Double
    StartAt As Double
    EndAt As Double
End Type

Private Type TargetBounds
    LeftX As Double
    RightX As Double
    TopY As Double
    BottomY As Double
End Type

Private Type CutAxis
    FirstPath As Long
    LastPath As Long
End Type

Private Type HiDieAttachment
    GapPath As Long
    AtStart As Long
    AtEnd As Long
    IsAttached As Boolean
End Type

Public Sub ACLCreateBoundingBoxLines(ByVal offsetMm As Double, _
                                     Optional ByVal reverseVertical As Boolean = False, _
                                     Optional ByVal includeDieAMarks As Boolean = False, _
                                     Optional ByVal alternatePathDirections As Boolean = False)
    Dim doc As Document
    Dim selectedShapes As ShapeRange, targetRoots As ShapeRange, outputShapes As ShapeRange
    Dim targetLayer As Layer
    Dim sourceLayer As Layer, sourceGroup As Shape, cutlineGroup As Shape
    Dim horizontal() As CutSegment, vertical() As CutSegment
    Dim targets() As TargetBounds, targetCount As Long
    Dim horizontalCount As Long, verticalCount As Long, outputCount As Long, firstSegment As Long
    Dim unitPerMm As Double, offset As Double, tolerance As Double, outlineWidth As Double
    Dim lineColor As Color, solidStyle As OutlineStyle
    Dim noArrow As ArrowHead
    Dim created() As Shape, lineShape As Shape
    Dim i As Long, createdCount As Long
    Dim operation As String, errorNumber As Long, errorDescription As String
    Dim cleanupFailed As Boolean, sourceGroupingStarted As Boolean

    If offsetMm < 0# Then
        Err.Raise vbObjectError + 5601, , "Offset minimal 0 mm."
    End If
    If Application.Documents.Count = 0 Then
        Err.Raise vbObjectError + 5602, , "Buka dokumen CorelDRAW terlebih dahulu."
    End If
    Set doc = Application.ActiveDocument
    Set selectedShapes = Application.ActiveSelectionRange
    If selectedShapes.Count = 0 Then
        Err.Raise vbObjectError + 5603, , "Pilih objek petak yang akan diberi garis potong."
    End If
    Set targetLayer = Application.ActiveLayer
    If targetLayer.Master Or targetLayer.IsSpecialLayer Or _
       Not targetLayer.Editable Or Not targetLayer.Visible Then
        Err.Raise vbObjectError + 5604, , "Aktifkan layer halaman yang terlihat dan bisa diedit."
    End If

    unitPerMm = Application.ConvertUnits(1#, cdrMillimeter, doc.Unit)
    offset = offsetMm * unitPerMm
    tolerance = JOIN_TOLERANCE_MM * unitPerMm
    Set targetRoots = New ShapeRange
    ReadBoundingBoxEdges selectedShapes, targetRoots, targets, targetCount, horizontal, vertical
    If targetCount = 0 Then
        Err.Raise vbObjectError + 5605, , "Pilihan tidak memiliki objek dengan bbox yang berisi luas."
    End If
    horizontalCount = PlanCutSegments(horizontal, targets, targetCount, offset, tolerance, True)
    verticalCount = PlanCutSegments(vertical, targets, targetCount, offset, tolerance, False)
    If alternatePathDirections Then
        ArrangeHiDiePaths horizontal, horizontalCount, vertical, verticalCount, targets, targetCount, offset, tolerance
    ElseIf reverseVertical Then
        ReverseVerticalPaths vertical, verticalCount
    End If

    Set lineColor = Application.CreateCMYKColor(0, 100, 100, 0)
    firstSegment = 1
    outputCount = horizontalCount + verticalCount
    If includeDieAMarks Then
        PlanDieAMarks targets, targetCount, unitPerMm, offset, reverseVertical, _
                      horizontal(MARK_INDEX), vertical(MARK_INDEX)
        firstSegment = MARK_INDEX
        outputCount = outputCount + 2
    End If
    Set solidStyle = Application.OutlineStyles(0)
    ' CorelDRAW 2024 rejects Nothing in the StartArrow and EndArrow setters.
    Set noArrow = Application.ArrowHeads(0)
    outlineWidth = OUTLINE_WIDTH_MM * unitPerMm
    ReDim created(1 To outputCount)
    Set outputShapes = New ShapeRange

    doc.BeginCommandGroup "AutoCutline"
    On Error GoTo WriteFailed

    ' Push each line to the front in the requested back-to-front order.
    For i = firstSegment To horizontalCount
        operation = "Membuat segmen horizontal"
        With horizontal(i)
            Set lineShape = targetLayer.CreateLineSegment(.StartAt, -.Axis, .EndAt, -.Axis)
        End With
        createdCount = createdCount + 1
        Set created(createdCount) = lineShape
        FormatCutline lineShape, outlineWidth, lineColor, solidStyle, noArrow, operation
    Next i
    For i = firstSegment To verticalCount
        operation = "Membuat segmen vertikal"
        With vertical(i)
            Set lineShape = targetLayer.CreateLineSegment(.Axis, -.StartAt, .Axis, -.EndAt)
        End With
        createdCount = createdCount + 1
        Set created(createdCount) = lineShape
        FormatCutline lineShape, outlineWidth, lineColor, solidStyle, noArrow, operation
    Next i

    operation = "Membuat group Cutline"
    For i = 1 To createdCount
        outputShapes.Add created(i)
    Next i
    GroupInStackOrder outputShapes, targetLayer, cutlineGroup
    cutlineGroup.Name = "AutoCutline - Cutline"
    cutlineGroup.Properties.Item(GROUP_PROPERTY, GROUP_ROLE_INDEX) = CUTLINE_GROUP_ROLE

    operation = "Memeriksa posisi target"
    Set sourceLayer = ContiguousTargetLayer(targetRoots)
    If Not sourceLayer Is Nothing Then
        operation = "Membuat group Target"
        sourceGroupingStarted = True
        GroupInStackOrder targetRoots, sourceLayer, sourceGroup
        sourceGroup.Name = "AutoCutline - Target"
        sourceGroup.Properties.Item(GROUP_PROPERTY, GROUP_ROLE_INDEX) = TARGET_GROUP_ROLE
    End If

    operation = "Memulihkan seleksi objek sumber"
    If sourceGroup Is Nothing Then
        targetRoots.CreateSelection
    Else
        sourceGroup.CreateSelection
    End If
    operation = "Menutup grup Undo"
    doc.EndCommandGroup
    Exit Sub

WriteFailed:
    errorNumber = Err.Number
    errorDescription = Err.Description
    On Error Resume Next
    If sourceGroupingStarted Then
        Err.Clear
        doc.EndCommandGroup
        If Err.Number = 0 Then doc.Undo 1
        If Err.Number <> 0 Then cleanupFailed = True
        selectedShapes.CreateSelection
    Else
        Err.Clear
        If cutlineGroup Is Nothing Then
            For i = createdCount To 1 Step -1
                Err.Clear
                created(i).Delete
                If Err.Number <> 0 Then cleanupFailed = True
            Next i
        Else
            cutlineGroup.Delete
            If Err.Number <> 0 Then cleanupFailed = True
        End If
        selectedShapes.CreateSelection
        doc.EndCommandGroup
    End If
    On Error GoTo 0
    If cleanupFailed Then
        errorDescription = errorDescription & vbCrLf & "Periksa keadaan target dan hasil pada dokumen."
    End If
    Err.Raise errorNumber, "ACLCutlines", _
              operation & " gagal (0x" & Hex$(errorNumber) & "). " & errorDescription
End Sub

Private Function ContiguousTargetLayer(ByVal targets As ShapeRange) As Layer
    Dim sourceLayer As Layer, memberLayer As Layer, member As Shape
    Dim firstZ As Long, lastZ As Long, z As Long

    If targets.Count < 2 Then Exit Function
    Set sourceLayer = targets(1).Layer
    If sourceLayer.Master Or sourceLayer.IsSpecialLayer Or Not sourceLayer.Editable Then Exit Function
    firstZ = sourceLayer.Shapes.Count
    For Each member In targets
        If member.Locked Or Not member.ParentGroup Is Nothing Then Exit Function
        Set memberLayer = member.Layer
        If memberLayer.Index <> sourceLayer.Index Or memberLayer.Page.Index <> sourceLayer.Page.Index Then Exit Function
        z = member.ZOrder
        If z < 1 Or z > sourceLayer.Shapes.Count Then Exit Function
        If sourceLayer.Shapes(z).StaticID <> member.StaticID Then Exit Function
        If z < firstZ Then firstZ = z
        If z > lastZ Then lastZ = z
    Next member
    If lastZ - firstZ + 1 = targets.Count Then Set ContiguousTargetLayer = sourceLayer
End Function

Private Sub GroupInStackOrder(ByVal members As ShapeRange, ByVal layer As Layer, ByRef result As Shape)
    Dim expectedIds() As Long, above As Shape, member As Shape
    Dim firstZ As Long, i As Long

    firstZ = layer.Shapes.Count
    For Each member In members
        If member.ZOrder < firstZ Then firstZ = member.ZOrder
    Next member
    ReDim expectedIds(1 To members.Count)
    For i = 1 To members.Count
        Set member = layer.Shapes(firstZ + i - 1)
        If Not members.Exists(member) Then
            Err.Raise vbObjectError + 5606, , "Objek pada layer tidak berurutan untuk dibuat group."
        End If
        expectedIds(i) = member.StaticID
    Next i
    If firstZ > 1 Then Set above = layer.Shapes(firstZ - 1)
    Set result = members.Group
    If result.Layer.Index <> layer.Index Or result.Layer.Page.Index <> layer.Page.Index Then
        Err.Raise vbObjectError + 5607, , "Group berpindah layer."
    End If
    If result.ZOrder <> firstZ Then
        If above Is Nothing Then
            result.OrderToFront
        Else
            result.OrderBackOf above
        End If
    End If
    If result.ZOrder <> firstZ Or result.Shapes.Count <> UBound(expectedIds) Then
        Err.Raise vbObjectError + 5608, , "Posisi atau jumlah anggota group berubah."
    End If
    For i = 1 To UBound(expectedIds)
        If result.Shapes(i).StaticID <> expectedIds(i) Then
            Err.Raise vbObjectError + 5609, , "Urutan tumpukan anggota group berubah."
        End If
    Next i
End Sub

Private Sub PlanDieAMarks(ByRef targets() As TargetBounds, ByVal count As Long, _
                          ByVal unitPerMm As Double, ByVal offset As Double, ByVal reverseVertical As Boolean, _
                          ByRef horizontalMark As CutSegment, ByRef verticalMark As CutSegment)
    Dim bounds As TargetBounds
    Dim length As Double, gap As Double, minimumGap As Double
    Dim horizontalInset As Double, verticalInset As Double
    Dim width As Double, height As Double, markStart As Double

    bounds = CombinedTargetBounds(targets, count)

    length = DIE_A_MARK_LENGTH_MM * unitPerMm
    gap = DIE_A_MARK_GAP_MM * unitPerMm
    minimumGap = offset + DIE_A_MARK_CLEARANCE_MM * unitPerMm
    If gap < minimumGap Then gap = minimumGap
    horizontalInset = DIE_A_HORIZONTAL_INSET_MM * unitPerMm
    verticalInset = DIE_A_VERTICAL_INSET_MM * unitPerMm
    width = bounds.RightX - bounds.LeftX
    height = bounds.TopY - bounds.BottomY
    ' Center a mark along its edge if the standard inset does not fit.
    If width < horizontalInset + length Then horizontalInset = (width - length) / 2#
    If height < verticalInset + length Then verticalInset = (height - length) / 2#

    markStart = bounds.LeftX + horizontalInset
    SetSegment horizontalMark, -(bounds.TopY + gap), markStart, markStart + length
    If reverseVertical Then
        markStart = -(bounds.BottomY + verticalInset)
        SetSegment verticalMark, bounds.LeftX - gap, markStart, markStart - length
    Else
        markStart = -bounds.TopY + verticalInset
        SetSegment verticalMark, bounds.LeftX - gap, markStart, markStart + length
    End If
End Sub

Private Function CombinedTargetBounds(ByRef targets() As TargetBounds, ByVal count As Long) As TargetBounds
    Dim bounds As TargetBounds, i As Long

    bounds = targets(1)
    For i = 2 To count
        With targets(i)
            If .LeftX < bounds.LeftX Then bounds.LeftX = .LeftX
            If .RightX > bounds.RightX Then bounds.RightX = .RightX
            If .TopY > bounds.TopY Then bounds.TopY = .TopY
            If .BottomY < bounds.BottomY Then bounds.BottomY = .BottomY
        End With
    Next i
    CombinedTargetBounds = bounds
End Function

Private Sub ArrangeHiDiePaths(ByRef horizontal() As CutSegment, ByVal horizontalCount As Long, _
                              ByRef vertical() As CutSegment, ByVal verticalCount As Long, _
                              ByRef targets() As TargetBounds, ByVal targetCount As Long, _
                              ByVal offset As Double, ByVal tolerance As Double)
    Dim bounds As TargetBounds, halfWidth As Double, halfHeight As Double
    Dim fromRight As Boolean

    bounds = CombinedTargetBounds(targets, targetCount)
    halfWidth = (bounds.RightX - bounds.LeftX) * HI_DIE_PATH_FRACTION
    halfHeight = (bounds.TopY - bounds.BottomY) * HI_DIE_PATH_FRACTION
    OrderHiDieSweep horizontal, horizontalCount, halfWidth, halfHeight, tolerance, False, True
    With horizontal(horizontalCount)
        fromRight = (.EndAt > .StartAt)
    End With
    OrderHiDieSweep vertical, verticalCount, halfHeight, halfWidth, tolerance, fromRight, False, _
                     endAllowance:=2# * offset + tolerance
End Sub

Private Sub OrderHiDieSweep(ByRef segments() As CutSegment, ByVal count As Long, _
                            ByVal halfSpan As Double, ByVal halfAcross As Double, ByVal tolerance As Double, _
                            ByVal fromLastAxis As Boolean, ByVal forward As Boolean, _
                            Optional ByVal endAllowance As Double = -1#)
    Dim axes() As CutAxis, axisCount As Long, axisIndex As Long
    Dim first As Long, last As Long, firstAxis As Long, lastAxis As Long, axisStep As Long
    Dim attachments() As HiDieAttachment
    Dim ordered() As CutSegment, written As Long, i As Long

    ReDim axes(1 To count)
    ReDim attachments(1 To count)
    ReDim ordered(1 To count)
    first = 1
    Do While first <= count
        last = LastPathOnAxis(segments, first, count)
        axisCount = axisCount + 1
        axes(axisCount).FirstPath = first
        axes(axisCount).LastPath = last
        first = last + 1
    Loop

    firstAxis = 1
    lastAxis = axisCount
    axisStep = 1
    If fromLastAxis Then
        firstAxis = axisCount
        lastAxis = 1
        axisStep = -1
    End If

    For axisIndex = firstAxis To lastAxis Step axisStep
        first = axes(axisIndex).FirstPath
        ' Keep the perimeter paths in their own sweep positions.
        If axisIndex > 1 And axisIndex < axisCount And first = axes(axisIndex).LastPath Then
            AttachHiDieBridge segments, axes, axisIndex, axisStep, _
                              halfSpan, halfAcross, tolerance, attachments
        End If
    Next axisIndex
    If endAllowance >= 0# Then
        AttachHiDieEnds segments, axes, firstAxis, lastAxis, axisStep, _
                         halfSpan, halfAcross, tolerance, endAllowance, forward, attachments
    End If

    For axisIndex = firstAxis To lastAxis Step axisStep
        first = axes(axisIndex).FirstPath
        last = axes(axisIndex).LastPath
        If Not attachments(first).IsAttached Then
            OrderHiDieAxis segments, first, last, attachments, halfSpan, tolerance, forward, ordered, written
        End If
    Next axisIndex

    For i = 1 To count
        segments(i) = ordered(i)
    Next i
End Sub

Private Sub AttachHiDieBridge(ByRef segments() As CutSegment, ByRef axes() As CutAxis, _
                              ByVal axisIndex As Long, ByVal axisStep As Long, ByVal halfSpan As Double, _
                              ByVal halfAcross As Double, ByVal tolerance As Double, _
                              ByRef attachments() As HiDieAttachment)
    Dim candidate As Long, neighbor As Long, side As Long, i As Long, bestGap As Long
    Dim distance As Double, bestDistance As Double

    candidate = axes(axisIndex).FirstPath
    bestDistance = halfAcross
    ' On equal distances, prefer the next axis in the sweep, as in the orange path.
    For side = 1 To -1 Step -2
        neighbor = axisIndex + side * axisStep
        distance = Abs(segments(candidate).Axis - segments(axes(neighbor).FirstPath).Axis)
        If distance < bestDistance - tolerance Then
            For i = axes(neighbor).FirstPath To axes(neighbor).LastPath - 1
                If attachments(i).GapPath = 0 And IsCloseHiDieGap(segments, i, halfSpan, tolerance) Then
                    If segments(candidate).StartAt >= segments(i).EndAt - tolerance And _
                       segments(candidate).EndAt <= segments(i + 1).StartAt + tolerance Then
                        bestDistance = distance
                        bestGap = i
                        Exit For
                    End If
                End If
            Next i
        End If
    Next side

    If bestGap <> 0 Then
        attachments(bestGap).GapPath = candidate
        attachments(candidate).IsAttached = True
    End If
End Sub

Private Sub AttachHiDieEnds(ByRef segments() As CutSegment, ByRef axes() As CutAxis, _
                            ByVal firstAxis As Long, ByVal lastAxis As Long, ByVal axisStep As Long, _
                            ByVal halfSpan As Double, ByVal halfAcross As Double, ByVal tolerance As Double, _
                            ByVal endAllowance As Double, ByVal forward As Boolean, _
                            ByRef attachments() As HiDieAttachment)
    Dim nextLongAxis() As Long, longAxis As Long, axisIndex As Long, candidate As Long
    Dim side As Long, hostAxis As Long, host As Long, bestHost As Long
    Dim distance As Double, bestDistance As Double
    Dim atStart As Boolean, bestAtStart As Boolean, matched As Boolean

    ReDim nextLongAxis(1 To UBound(axes))
    For axisIndex = lastAxis To firstAxis Step -axisStep
        nextLongAxis(axisIndex) = longAxis
        If IsLongHiDieAxis(segments, axes(axisIndex), halfSpan, tolerance) Then longAxis = axisIndex
    Next axisIndex

    longAxis = 0
    For axisIndex = firstAxis To lastAxis Step axisStep
        candidate = axes(axisIndex).FirstPath
        If IsLongHiDieAxis(segments, axes(axisIndex), halfSpan, tolerance) Then
            longAxis = axisIndex
        ElseIf axisIndex <> firstAxis And axisIndex <> lastAxis And _
               candidate = axes(axisIndex).LastPath And Not attachments(candidate).IsAttached Then
            bestHost = 0
            bestDistance = halfAcross
            ' Skip other short axes. On a tie, use the long axis ahead in the sweep.
            For side = 1 To 2
                hostAxis = nextLongAxis(axisIndex)
                If side = 2 Then hostAxis = longAxis
                If hostAxis <> 0 Then
                    host = axes(hostAxis).FirstPath
                    distance = Abs(segments(candidate).Axis - segments(host).Axis)
                    If distance < bestDistance - tolerance Then
                        matched = MatchHiDieEnd(segments(candidate), segments(host), attachments(host), _
                                                hostAxis = firstAxis, forward, endAllowance, tolerance, atStart)
                        If matched Then
                            bestHost = host
                            bestDistance = distance
                            bestAtStart = atStart
                        End If
                    End If
                End If
            Next side
            If bestHost <> 0 Then
                If bestAtStart Then
                    attachments(bestHost).AtStart = candidate
                Else
                    attachments(bestHost).AtEnd = candidate
                End If
                attachments(candidate).IsAttached = True
            End If
        End If
    Next axisIndex
End Sub

Private Function IsLongHiDieAxis(ByRef segments() As CutSegment, ByRef axis As CutAxis, _
                                  ByVal halfSpan As Double, ByVal tolerance As Double) As Boolean
    If axis.FirstPath <> axis.LastPath Then Exit Function
    With segments(axis.FirstPath)
        IsLongHiDieAxis = (.EndAt - .StartAt > halfSpan + tolerance)
    End With
End Function

Private Function MatchHiDieEnd(ByRef candidate As CutSegment, ByRef host As CutSegment, _
                               ByRef attachment As HiDieAttachment, ByVal firstAxis As Boolean, _
                               ByVal forward As Boolean, ByVal endAllowance As Double, _
                               ByVal tolerance As Double, ByRef atStart As Boolean) As Boolean
    ' The first vertical cut still starts on the perimeter selected by the last horizontal.
    If attachment.AtStart = 0 And (Not firstAxis Or Not forward) Then
        If candidate.StartAt < host.StartAt - tolerance And Abs(candidate.EndAt - host.StartAt) <= endAllowance Then
            atStart = True
            MatchHiDieEnd = True
            Exit Function
        End If
    End If
    If attachment.AtEnd = 0 And (Not firstAxis Or forward) Then
        If candidate.EndAt > host.EndAt + tolerance And Abs(candidate.StartAt - host.EndAt) <= endAllowance Then
            atStart = False
            MatchHiDieEnd = True
        End If
    End If
End Function

Private Function IsCloseHiDieGap(ByRef segments() As CutSegment, ByVal earlierIndex As Long, _
                                 ByVal halfSpan As Double, ByVal tolerance As Double) As Boolean
    IsCloseHiDieGap = (segments(earlierIndex + 1).StartAt - segments(earlierIndex).EndAt < halfSpan - tolerance)
End Function

Private Sub OrderHiDieAxis(ByRef segments() As CutSegment, ByVal first As Long, ByVal last As Long, _
                            ByRef attachments() As HiDieAttachment, ByVal halfSpan As Double, ByVal tolerance As Double, _
                            ByRef forward As Boolean, ByRef ordered() As CutSegment, ByRef written As Long)
    Dim fromIndex As Long, toIndex As Long, pathStep As Long
    Dim i As Long, gapIndex As Long, bridge As Long, before As Long, after As Long
    Dim cutLength As Double

    Do While first <= last
        If forward Then
            pathStep = 1
            fromIndex = first
            toIndex = first
            Do While toIndex < last
                If Not IsCloseHiDieGap(segments, toIndex, halfSpan, tolerance) Then Exit Do
                toIndex = toIndex + 1
            Loop
            first = toIndex + 1
        Else
            pathStep = -1
            fromIndex = last
            toIndex = last
            Do While toIndex > first
                If Not IsCloseHiDieGap(segments, toIndex - 1, halfSpan, tolerance) Then Exit Do
                toIndex = toIndex - 1
            Loop
            last = toIndex - 1
        End If

        cutLength = 0#
        For i = fromIndex To toIndex Step pathStep
            If forward Then
                before = attachments(i).AtStart
                after = attachments(i).AtEnd
            Else
                before = attachments(i).AtEnd
                after = attachments(i).AtStart
            End If
            If before <> 0 Then AppendHiDiePath ordered, written, segments(before), forward, cutLength
            AppendHiDiePath ordered, written, segments(i), forward, cutLength
            If after <> 0 Then AppendHiDiePath ordered, written, segments(after), forward, cutLength
            If i <> toIndex Then
                gapIndex = i
                If Not forward Then gapIndex = i - 1
                bridge = attachments(gapIndex).GapPath
                If bridge <> 0 Then AppendHiDiePath ordered, written, segments(bridge), forward, cutLength
            End If
        Next i
        If cutLength > halfSpan + tolerance Then forward = Not forward
    Loop
End Sub

Private Sub AppendHiDiePath(ByRef ordered() As CutSegment, ByRef written As Long, ByRef segment As CutSegment, _
                            ByVal forward As Boolean, ByRef cutLength As Double)
    written = written + 1
    ordered(written) = segment
    If Not forward Then ReversePathDirection ordered(written)
    cutLength = cutLength + (segment.EndAt - segment.StartAt)
End Sub

Private Sub ReverseVerticalPaths(ByRef segments() As CutSegment, ByVal count As Long)
    Dim first As Long, last As Long, i As Long

    For i = 1 To count
        ReversePathDirection segments(i)
    Next i

    first = 1
    Do While first <= count
        last = LastPathOnAxis(segments, first, count)
        ReversePathOrder segments, first, last
        first = last + 1
    Loop
End Sub

Private Function LastPathOnAxis(ByRef segments() As CutSegment, ByVal first As Long, ByVal count As Long) As Long
    Dim last As Long

    ' The planner gives all segments of a column the same axis.
    last = first
    Do While last < count
        If segments(last + 1).Axis <> segments(first).Axis Then Exit Do
        last = last + 1
    Loop
    LastPathOnAxis = last
End Function

Private Sub ReversePathDirection(ByRef segment As CutSegment)
    Dim startAt As Double

    startAt = segment.StartAt
    segment.StartAt = segment.EndAt
    segment.EndAt = startAt
End Sub

Private Sub ReversePathOrder(ByRef segments() As CutSegment, ByVal first As Long, ByVal last As Long)
    Dim savedSegment As CutSegment

    Do While first < last
        savedSegment = segments(first)
        segments(first) = segments(last)
        segments(last) = savedSegment
        first = first + 1
        last = last - 1
    Loop
End Sub

Private Sub ReadBoundingBoxEdges(ByVal selectedShapes As ShapeRange, _
                                 ByVal targetRoots As ShapeRange, ByRef targets() As TargetBounds, ByRef targetCount As Long, _
                                 ByRef horizontal() As CutSegment, ByRef vertical() As CutSegment)
    Dim sourceShape As Shape
    Dim edgeIndex As Long, i As Long, previousCount As Long

    ReDim targets(1 To selectedShapes.Count)
    For Each sourceShape In selectedShapes
        previousCount = targetCount
        CollectTargetBounds sourceShape, targets, targetCount
        If targetCount > previousCount Then targetRoots.Add sourceShape
    Next sourceShape

    ' Reserve index zero for the optional mark drawn behind each set of cutlines.
    ReDim horizontal(MARK_INDEX To targetCount * 2)
    ReDim vertical(MARK_INDEX To targetCount * 2)
    For i = 1 To targetCount
        edgeIndex = 2 * i - 1
        With targets(i)
            ' Use negative Y so sorting ascending follows the page from top to bottom.
            SetSegment horizontal(edgeIndex), -.TopY, .LeftX, .RightX
            SetSegment horizontal(edgeIndex + 1), -.BottomY, .LeftX, .RightX
            SetSegment vertical(edgeIndex), .LeftX, -.TopY, -.BottomY
            SetSegment vertical(edgeIndex + 1), .RightX, -.TopY, -.BottomY
        End With
    Next i
End Sub

Private Sub CollectTargetBounds(ByVal sourceShape As Shape, ByRef targets() As TargetBounds, ByRef targetCount As Long)
    Dim member As Shape
    Dim x As Double, y As Double, width As Double, height As Double

    If sourceShape.Type = cdrGroupShape Then
        If sourceShape.Properties.Exists(GROUP_PROPERTY, GROUP_ROLE_INDEX) Then
            Select Case CStr(sourceShape.Properties.Item(GROUP_PROPERTY, GROUP_ROLE_INDEX))
                Case CUTLINE_GROUP_ROLE
                    Exit Sub
                Case TARGET_GROUP_ROLE
                    For Each member In sourceShape.Shapes
                        CollectTargetBounds member, targets, targetCount
                    Next member
                    Exit Sub
            End Select
        End If
    End If

    sourceShape.GetBoundingBox x, y, width, height, False
    If width <= 0# Or height <= 0# Then Exit Sub
    If targetCount = UBound(targets) Then ReDim Preserve targets(1 To targetCount * 2)
    targetCount = targetCount + 1
    With targets(targetCount)
        .LeftX = x
        .RightX = x + width
        .TopY = y + height
        .BottomY = y
    End With
End Sub

Private Function PlanCutSegments(ByRef segments() As CutSegment, ByRef targets() As TargetBounds, _
                                 ByVal targetCount As Long, ByVal offset As Double, _
                                 ByVal tolerance As Double, ByVal isHorizontal As Boolean) As Long
    Dim count As Long, i As Long

    count = MergeSegments(segments, 2 * targetCount, tolerance)
    If offset > 0# Then
        For i = 1 To count
            ExtendCutSegment segments(i), targets, targetCount, offset, tolerance, isHorizontal
        Next i
        ' Rejoin offsets that meet, without closing a gap left by clipping.
        count = MergeSegments(segments, count, 0#)
    End If
    PlanCutSegments = count
End Function

Private Sub ExtendCutSegment(ByRef segment As CutSegment, ByRef targets() As TargetBounds, _
                             ByVal targetCount As Long, ByVal offset As Double, _
                             ByVal tolerance As Double, ByVal isHorizontal As Boolean)
    Dim startAt As Double, endAt As Double
    Dim acrossNear As Double, acrossFar As Double
    Dim alongNear As Double, alongFar As Double
    Dim i As Long

    startAt = segment.StartAt - offset
    endAt = segment.EndAt + offset
    For i = 1 To targetCount
        With targets(i)
            If isHorizontal Then
                acrossNear = -.TopY
                acrossFar = -.BottomY
                alongNear = .LeftX
                alongFar = .RightX
            Else
                acrossNear = .LeftX
                acrossFar = .RightX
                alongNear = -.TopY
                alongFar = -.BottomY
            End If
        End With

        ' A bbox can block the extension only when the line runs through its interior.
        If segment.Axis - acrossNear > tolerance And acrossFar - segment.Axis > tolerance Then
            If alongNear < segment.StartAt And alongFar > startAt Then
                startAt = alongFar
                If startAt > segment.StartAt Then startAt = segment.StartAt
            End If
            If alongFar > segment.EndAt And alongNear < endAt Then
                endAt = alongNear
                If endAt < segment.EndAt Then endAt = segment.EndAt
            End If
        End If
    Next i
    segment.StartAt = startAt
    segment.EndAt = endAt
End Sub

Private Sub SetSegment(ByRef segment As CutSegment, ByVal axis As Double, _
                       ByVal startAt As Double, ByVal endAt As Double)
    segment.Axis = axis
    segment.StartAt = startAt
    segment.EndAt = endAt
End Sub

Private Function MergeSegments(ByRef segments() As CutSegment, ByVal count As Long, _
                               ByVal tolerance As Double) As Long
    Dim first As Long, last As Long, i As Long
    Dim axis As Double, startAt As Double, endAt As Double
    Dim mergedCount As Long

    SortSegments segments, 1, count, True
    first = 1
    Do While first <= count
        axis = segments(first).Axis
        last = first
        Do While last < count
            ' Anchor each group to its first axis so small errors cannot accumulate across it.
            If segments(last + 1).Axis - axis > tolerance Then Exit Do
            last = last + 1
        Loop
        SortSegments segments, first, last, False

        startAt = segments(first).StartAt
        endAt = segments(first).EndAt
        For i = first + 1 To last
            If segments(i).StartAt - endAt > tolerance Then
                mergedCount = mergedCount + 1
                SetSegment segments(mergedCount), axis, startAt, endAt
                startAt = segments(i).StartAt
                endAt = segments(i).EndAt
            ElseIf segments(i).EndAt > endAt Then
                endAt = segments(i).EndAt
            End If
        Next i
        mergedCount = mergedCount + 1
        SetSegment segments(mergedCount), axis, startAt, endAt
        first = last + 1
    Loop

    MergeSegments = mergedCount
End Function

Private Sub SortSegments(ByRef segments() As CutSegment, ByVal first As Long, _
                         ByVal last As Long, ByVal byAxis As Boolean)
    Dim gap As Long, i As Long, j As Long
    Dim segment As CutSegment, sortValue As Double

    gap = (last - first + 1) \ 2
    Do While gap > 0
        For i = first + gap To last
            segment = segments(i)
            sortValue = SegmentSortValue(segment, byAxis)
            j = i
            Do While j - gap >= first
                If SegmentSortValue(segments(j - gap), byAxis) <= sortValue Then Exit Do
                segments(j) = segments(j - gap)
                j = j - gap
            Loop
            segments(j) = segment
        Next i
        gap = gap \ 2
    Loop
End Sub

Private Function SegmentSortValue(ByRef segment As CutSegment, ByVal byAxis As Boolean) As Double
    If byAxis Then
        SegmentSortValue = segment.Axis
    Else
        SegmentSortValue = segment.StartAt
    End If
End Function

Private Sub FormatCutline(ByVal lineShape As Shape, ByVal outlineWidth As Double, _
                          ByVal lineColor As Color, ByVal solidStyle As OutlineStyle, _
                          ByVal noArrow As ArrowHead, ByRef operation As String)
    operation = "Menghapus fill garis potong"
    lineShape.Fill.ApplyNoFill
    operation = "Mengatur outline garis potong"
    lineShape.Outline.SetProperties Width:=outlineWidth, Style:=solidStyle, Color:=lineColor, _
                                    StartArrow:=noArrow, EndArrow:=noArrow, _
                                    LineCaps:=cdrOutlineButtLineCaps
    operation = "Mengatur Z-order garis potong"
    lineShape.OrderToFront
End Sub
