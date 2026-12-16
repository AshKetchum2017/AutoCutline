Option Explicit

Private Const JOIN_TOLERANCE_MM As Double = 0.001
Private Const OFFSET_ROUNDING_TOLERANCE_FACTOR As Double = 0.001
Private Const OUTLINE_WIDTH_MM As Double = 0.0762
Private Const DIE_A_MARK_LENGTH_MM As Double = 5#
Private Const DIE_A_MARK_GAP_MM As Double = 3#
Private Const DIE_A_MARK_CLEARANCE_MM As Double = 1#
Private Const DIE_A_HORIZONTAL_INSET_MM As Double = 20#
Private Const DIE_A_VERTICAL_INSET_MM As Double = 10#
Private Const HI_DIE_PATH_FRACTION As Double = 0.5
Private Const MARK_INDEX As Long = 0
Private Const GROUP_PROPERTY As String = "Rin.AutoCutline"
Private Const GROUP_ROLE_INDEX As Long = 1
Private Const GROUP_TARGET_KEY_INDEX As Long = 2
Private Const TARGET_GROUP_ROLE As String = "Targets"
Private Const CUTLINE_GROUP_ROLE As String = "Cutlines"

Private Type CutSegment
    Axis As Double
    StartAt As Double
    EndAt As Double
    StartClipped As Boolean
    EndClipped As Boolean
End Type

Private Type TargetBounds
    ShapeId As Long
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
    GapExtension As Long
    GapExtensionAtLowEnd As Boolean
    AtStart As Long
    AtEnd As Long
    IsAttached As Boolean
    WasEmitted As Boolean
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
    Dim cleanupFailed As Boolean, sourceGroupingStarted As Boolean, restoreActiveLayer As Boolean
    Dim selectingExistingCutline As Boolean
    Dim targetKey As String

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
    ValidateTargetOverlap targets, targetCount, tolerance
    horizontalCount = PlanCutSegments(horizontal, targets, targetCount, offset, tolerance, True)
    verticalCount = PlanCutSegments(vertical, targets, targetCount, offset, tolerance, False)
    If alternatePathDirections Then
        ArrangeHiDiePaths horizontal, horizontalCount, vertical, verticalCount, targets, targetCount, offset, tolerance
    ElseIf reverseVertical Then
        ReverseVerticalPaths vertical, verticalCount
    End If

    firstSegment = 1
    outputCount = horizontalCount + verticalCount
    If includeDieAMarks Then
        PlanDieAMarks targets, targetCount, unitPerMm, offset, reverseVertical, _
                      horizontal(MARK_INDEX), vertical(MARK_INDEX)
        firstSegment = MARK_INDEX
        outputCount = outputCount + 2
    End If
    outlineWidth = OUTLINE_WIDTH_MM * unitPerMm
    targetKey = CutlineTargetKey(targets, targetCount)
    Set cutlineGroup = FindReusableCutline(doc.ActivePage, targetKey, horizontal, horizontalCount, vertical, verticalCount, _
                                           firstSegment, outputCount, outlineWidth, tolerance)
    If Not cutlineGroup Is Nothing Then
        operation = "Memilih group Cutline yang sudah ada"
        selectingExistingCutline = True
        On Error GoTo WriteFailed
        SelectCutlineGroup doc, cutlineGroup
        On Error GoTo 0
        MsgBox "Cutline yang sesuai sudah ada pada halaman aktif.", vbInformation, "AutoCutline"
        Exit Sub
    End If

    Set lineColor = Application.CreateCMYKColor(0, 100, 100, 0)
    Set solidStyle = Application.OutlineStyles(0)
    ' CorelDRAW 2024 rejects Nothing in the StartArrow and EndArrow setters.
    Set noArrow = Application.ArrowHeads(0)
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
    cutlineGroup.Properties.Item(GROUP_PROPERTY, GROUP_TARGET_KEY_INDEX) = targetKey

    operation = "Memeriksa posisi target"
    Set sourceLayer = ContiguousTargetLayer(targetRoots, targetLayer.Page)
    If Not sourceLayer Is Nothing Then
        operation = "Membuat group Target"
        sourceGroupingStarted = True
        If sourceLayer.Index <> targetLayer.Index Then
            restoreActiveLayer = True
            sourceLayer.Activate
        End If
        GroupInStackOrder targetRoots, sourceLayer, sourceGroup
        sourceGroup.Name = "AutoCutline - Target"
        sourceGroup.Properties.Item(GROUP_PROPERTY, GROUP_ROLE_INDEX) = TARGET_GROUP_ROLE
        If restoreActiveLayer Then
            targetLayer.Activate
            restoreActiveLayer = False
        End If
    End If

    operation = "Memilih group Cutline"
    SelectCutlineGroup doc, cutlineGroup
    operation = "Menutup grup Undo"
    doc.EndCommandGroup
    Exit Sub

WriteFailed:
    errorNumber = Err.Number
    errorDescription = Err.Description
    Resume RecoverWrite

RecoverWrite:
    On Error Resume Next
    If sourceGroupingStarted Then
        Err.Clear
        doc.EndCommandGroup
        If Err.Number = 0 Then doc.Undo 1
        If Err.Number <> 0 Then cleanupFailed = True
        If restoreActiveLayer Then
            Err.Clear
            targetLayer.Activate
            If Err.Number <> 0 Then cleanupFailed = True
        End If
    ElseIf Not selectingExistingCutline Then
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
    End If

    Err.Clear
    selectedShapes.CreateSelection
    If Err.Number <> 0 Then cleanupFailed = True
    If Not selectingExistingCutline And Not sourceGroupingStarted Then
        Err.Clear
        doc.EndCommandGroup
        If Err.Number <> 0 Then cleanupFailed = True
    End If
    On Error GoTo 0
    If cleanupFailed Then
        errorDescription = errorDescription & vbCrLf & "Periksa keadaan target dan hasil pada dokumen."
    End If
    Err.Raise errorNumber, "ACLCutlines", _
              operation & " gagal (0x" & Hex$(errorNumber) & "). " & errorDescription
End Sub

Private Sub SelectCutlineGroup(ByVal doc As Document, ByVal cutlineGroup As Shape)
    Dim selected As ShapeRange

    cutlineGroup.CreateSelection
    Set selected = doc.SelectionRange
    If selected.Count = 1 Then
        If selected(1).StaticID = cutlineGroup.StaticID Then Exit Sub
    End If
    Err.Raise vbObjectError + 5619, , "Group Cutline tidak terpilih. Periksa status kunci group dan layer-nya."
End Sub

Private Sub ValidateTargetOverlap(ByRef targets() As TargetBounds, ByVal count As Long, ByVal tolerance As Double)
    Dim i As Long, j As Long

    For i = 1 To count - 1
        For j = i + 1 To count
            If TargetBoxesOverlap(targets(i), targets(j), tolerance) Then
                Err.Raise vbObjectError + 5613, , _
                          "BBox target ke-" & i & " dan ke-" & j & " saling tumpang tindih. Periksa susunan sebelum Process."
            End If
        Next j
    Next i
End Sub

Private Function TargetBoxesOverlap(ByRef a As TargetBounds, ByRef b As TargetBounds, _
                                    ByVal tolerance As Double) As Boolean
    If a.RightX - a.LeftX <= tolerance Or b.RightX - b.LeftX <= tolerance Or _
       a.TopY - a.BottomY <= tolerance Or b.TopY - b.BottomY <= tolerance Then Exit Function
    If a.RightX - b.LeftX <= tolerance Or b.RightX - a.LeftX <= tolerance Or _
       a.TopY - b.BottomY <= tolerance Or b.TopY - a.BottomY <= tolerance Then Exit Function

    ' Coincident boxes share exactly the same cuts; MergeSegments removes those duplicates.
    TargetBoxesOverlap = (Abs(a.LeftX - b.LeftX) > tolerance Or Abs(a.RightX - b.RightX) > tolerance Or _
                          Abs(a.BottomY - b.BottomY) > tolerance Or Abs(a.TopY - b.TopY) > tolerance)
End Function

Private Function CutlineTargetKey(ByRef targets() As TargetBounds, ByVal count As Long) As String
    Dim ids() As CutSegment, parts() As String, i As Long

    ReDim ids(1 To count)
    ReDim parts(0 To count)
    parts(0) = "v1"
    For i = 1 To count
        ids(i).Axis = targets(i).ShapeId
    Next i
    SortSegments ids, 1, count, True
    For i = 1 To count
        parts(i) = CStr(CLng(ids(i).Axis))
    Next i
    CutlineTargetKey = Join(parts, ":")
End Function

Private Function FindReusableCutline(ByVal page As Page, ByVal targetKey As String, _
                                      ByRef horizontal() As CutSegment, ByVal horizontalCount As Long, _
                                      ByRef vertical() As CutSegment, ByVal verticalCount As Long, _
                                      ByVal firstSegment As Long, ByVal outputCount As Long, _
                                      ByVal outlineWidth As Double, ByVal tolerance As Double) As Shape
    Dim group As Shape, reusableCutline As Shape
    Dim cutlineGroups As New Collection
    Dim horizontalByAxis() As CutSegment, verticalByAxis() As CutSegment
    Dim overlapIndexReady As Boolean

    CollectCutlineGroups page.Shapes, cutlineGroups
    For Each group In cutlineGroups
        If CutlineGroupMatches(group, horizontal, horizontalCount, vertical, verticalCount, _
                               firstSegment, outputCount, outlineWidth, tolerance) Then
            If Not group.ParentGroup Is Nothing Then
                Err.Raise vbObjectError + 5620, , _
                          "Cutline yang sesuai berada di dalam group lain. Periksa group pembungkus sebelum Process ulang."
            End If
            If Not group.Layer.Visible Or Not group.Visible Then
                Err.Raise vbObjectError + 5616, , _
                          "Cutline yang sesuai tersembunyi. Tampilkan group dan layer-nya sebelum Process ulang."
            End If
            If Not group.Layer.Editable Or group.Locked Then
                Err.Raise vbObjectError + 5617, , _
                          "Cutline yang sesuai terkunci. Buka kunci group dan layer-nya sebelum Process ulang."
            End If
            If Not reusableCutline Is Nothing Then
                Err.Raise vbObjectError + 5614, , "Halaman ini sudah memiliki lebih dari satu group Cutline yang sama."
            End If
            Set reusableCutline = group
        Else
            If group.Properties.Exists(GROUP_PROPERTY, GROUP_TARGET_KEY_INDEX) Then
                If CStr(group.Properties.Item(GROUP_PROPERTY, GROUP_TARGET_KEY_INDEX)) = targetKey Then
                    Err.Raise vbObjectError + 5615, , _
                              "Target ini sudah memiliki Cutline yang berbeda. Pindahkan group lama ke halaman lain atau hapus sebelum Process ulang."
                End If
            End If
            If Not overlapIndexReady Then
                CopyCutlinesByAxis horizontal, firstSegment, horizontalCount, horizontalByAxis
                CopyCutlinesByAxis vertical, firstSegment, verticalCount, verticalByAxis
                overlapIndexReady = True
            End If
            If CutlineGroupOverlaps(group, horizontalByAxis, verticalByAxis, tolerance) Then
                Err.Raise vbObjectError + 5618, , _
                          "Rencana garis potong bertumpuk dengan group Cutline yang sudah ada pada halaman ini. Periksa hasil lama sebelum Process ulang."
            End If
        End If
    Next group
    Set FindReusableCutline = reusableCutline
End Function

Private Sub CollectCutlineGroups(ByVal shapesToSearch As Shapes, ByVal cutlineGroups As Collection)
    Dim item As Shape

    For Each item In shapesToSearch
        If item.Type = cdrGroupShape Then
            If AutoCutlineGroupRole(item) = CUTLINE_GROUP_ROLE Then cutlineGroups.Add item
            CollectCutlineGroups item.Shapes, cutlineGroups
        End If
    Next item
End Sub

Private Sub CopyCutlinesByAxis(ByRef planned() As CutSegment, ByVal first As Long, ByVal last As Long, _
                               ByRef byAxis() As CutSegment)
    Dim i As Long, index As Long

    ReDim byAxis(1 To last - first + 1)
    For i = first To last
        index = i - first + 1
        byAxis(index) = planned(i)
        If byAxis(index).StartAt > byAxis(index).EndAt Then ReversePathDirection byAxis(index)
    Next i
    SortSegments byAxis, 1, UBound(byAxis), True
End Sub

Private Function CutlineGroupOverlaps(ByVal candidate As Shape, ByRef horizontalByAxis() As CutSegment, _
                                      ByRef verticalByAxis() As CutSegment, ByVal tolerance As Double) As Boolean
    Dim child As Shape, curve As Curve, edge As Segment
    Dim startX As Double, startY As Double, endX As Double, endY As Double

    Select Case candidate.Type
        Case cdrGroupShape
            For Each child In candidate.Shapes
                If CutlineGroupOverlaps(child, horizontalByAxis, verticalByAxis, tolerance) Then
                    CutlineGroupOverlaps = True
                    Exit Function
                End If
            Next child
        Case cdrCurveShape
            Set curve = candidate.DisplayCurve
            For Each edge In curve.Segments
                If edge.Type = cdrLineSegment Then
                    edge.StartNode.GetPosition startX, startY
                    edge.EndNode.GetPosition endX, endY
                    If Abs(startY - endY) <= tolerance And Abs(startX - endX) > tolerance Then
                        CutlineGroupOverlaps = CutlineOverlapsOnAxis(horizontalByAxis, -(startY + endY) / 2#, _
                                                                    startX, endX, tolerance)
                    ElseIf Abs(startX - endX) <= tolerance And Abs(startY - endY) > tolerance Then
                        CutlineGroupOverlaps = CutlineOverlapsOnAxis(verticalByAxis, (startX + endX) / 2#, _
                                                                    -startY, -endY, tolerance)
                    End If
                    If CutlineGroupOverlaps Then Exit Function
                End If
            Next edge
    End Select
End Function

Private Function CutlineOverlapsOnAxis(ByRef byAxis() As CutSegment, ByVal axis As Double, _
                                      ByVal startAt As Double, ByVal endAt As Double, _
                                      ByVal tolerance As Double) As Boolean
    Dim first As Long, last As Long, middle As Long, i As Long
    Dim swap As Double

    If startAt > endAt Then
        swap = startAt
        startAt = endAt
        endAt = swap
    End If

    ' Restrict the interval comparisons to axes that can coincide with the existing line.
    first = 1
    last = UBound(byAxis) + 1
    Do While first < last
        middle = first + (last - first) \ 2
        If axis - byAxis(middle).Axis > tolerance Then
            first = middle + 1
        Else
            last = middle
        End If
    Loop

    For i = first To UBound(byAxis)
        With byAxis(i)
            If .Axis - axis > tolerance Then Exit For
            If .EndAt - .StartAt > tolerance And .EndAt - startAt > tolerance And endAt - .StartAt > tolerance Then
                CutlineOverlapsOnAxis = True
                Exit Function
            End If
        End With
    Next i
End Function

Private Function CutlineGroupMatches(ByVal group As Shape, ByRef horizontal() As CutSegment, _
                                     ByVal horizontalCount As Long, ByRef vertical() As CutSegment, _
                                     ByVal verticalCount As Long, ByVal firstSegment As Long, _
                                     ByVal outputCount As Long, ByVal outlineWidth As Double, _
                                     ByVal tolerance As Double) As Boolean
    Dim index As Long, i As Long

    If group.Shapes.Count <> outputCount Then Exit Function
    index = outputCount   ' The cutting order starts at the back of the group.
    For i = firstSegment To horizontalCount
        With horizontal(i)
            If Not CutlineMatches(group.Shapes(index), .StartAt, -.Axis, .EndAt, -.Axis, outlineWidth, tolerance) Then Exit Function
        End With
        index = index - 1
    Next i
    For i = firstSegment To verticalCount
        With vertical(i)
            If Not CutlineMatches(group.Shapes(index), .Axis, -.StartAt, .Axis, -.EndAt, outlineWidth, tolerance) Then Exit Function
        End With
        index = index - 1
    Next i
    CutlineGroupMatches = True
End Function

Private Function CutlineMatches(ByVal line As Shape, ByVal startX As Double, ByVal startY As Double, _
                                ByVal endX As Double, ByVal endY As Double, _
                                ByVal outlineWidth As Double, ByVal tolerance As Double) As Boolean
    Dim pathCurve As Curve, path As SubPath, ink As Color, arrow As ArrowHead
    Dim x As Double, y As Double

    If line.Type <> cdrCurveShape Then Exit Function
    Set pathCurve = line.DisplayCurve
    If pathCurve.SubPaths.Count <> 1 Then Exit Function
    Set path = pathCurve.SubPaths(1)
    If path.Closed Or path.Segments.Count <> 1 Then Exit Function
    If path.Segments(1).Type <> cdrLineSegment Then Exit Function
    path.StartNode.GetPosition x, y
    If Abs(x - startX) > tolerance Or Abs(y - startY) > tolerance Then Exit Function
    path.EndNode.GetPosition x, y
    If Abs(x - endX) > tolerance Or Abs(y - endY) > tolerance Then Exit Function

    If line.Fill.Type <> cdrNoFill Then Exit Function
    With line.Outline
        If .Type <> cdrOutline Then Exit Function
        If Abs(.Width - outlineWidth) > tolerance Or .LineCaps <> cdrOutlineButtLineCaps Then Exit Function
        If .Style.DashCount <> 0 Then Exit Function
        Set arrow = .StartArrow
        If Not arrow Is Nothing Then
            If arrow.Index <> 0 Then Exit Function
        End If
        Set arrow = .EndArrow
        If Not arrow Is Nothing Then
            If arrow.Index <> 0 Then Exit Function
        End If
        Set ink = .Color
    End With
    If ink.Type <> cdrColorCMYK Then Exit Function
    CutlineMatches = (ink.CMYKCyan = 0 And ink.CMYKMagenta = 100 And ink.CMYKYellow = 100 And ink.CMYKBlack = 0)
End Function

Private Function ContiguousTargetLayer(ByVal targets As ShapeRange, ByVal targetPage As Page) As Layer
    Dim sourceLayer As Layer, memberLayer As Layer, member As Shape
    Dim firstZ As Long, lastZ As Long, z As Long

    If targets.Count < 2 Then Exit Function
    Set sourceLayer = targets(1).Layer
    If sourceLayer.Master Or sourceLayer.IsSpecialLayer Or Not sourceLayer.Editable Or Not sourceLayer.Visible Then Exit Function
    If sourceLayer.Page.Index <> targetPage.Index Then Exit Function
    firstZ = sourceLayer.Shapes.Count
    For Each member In targets
        If member.Locked Or Not member.ParentGroup Is Nothing Then Exit Function
        If AutoCutlineGroupRole(member) = TARGET_GROUP_ROLE Then Exit Function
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
    Dim candidateH() As CutSegment, candidateV() As CutSegment
    Dim bestH() As CutSegment, bestV() As CutSegment
    Dim horizontalChoice As Long, verticalChoice As Long, sideChoice As Long, i As Long
    Dim preferredRight As Boolean, fromRight As Boolean
    Dim horizontalTravel As Double, entryTravel As Double, preferredEntryTravel As Double
    Dim candidateTravel As Double, bestTravel As Double
    Dim endAllowance As Double, horizontalAllowance As Double, linkHorizontalEnds As Boolean

    bounds = CombinedTargetBounds(targets, targetCount)
    halfWidth = (bounds.RightX - bounds.LeftX) * HI_DIE_PATH_FRACTION
    halfHeight = (bounds.TopY - bounds.BottomY) * HI_DIE_PATH_FRACTION
    endAllowance = 2# * offset + tolerance
    bestTravel = -1#
    For horizontalChoice = 0 To 3
        linkHorizontalEnds = (horizontalChoice >= 2)
        horizontalAllowance = -1#
        If linkHorizontalEnds Then horizontalAllowance = endAllowance
        CopyHiDiePaths horizontal, horizontalCount, candidateH
        OrderHiDieSweep candidateH, horizontalCount, halfWidth, halfHeight, tolerance, False, True, _
                        endAllowance:=horizontalAllowance, otherAttachment:=(horizontalChoice Mod 2 = 1), _
                        linkPerimeterGap:=linkHorizontalEnds, includeInsetEnds:=linkHorizontalEnds
        If linkHorizontalEnds Then MoveHiDieShortPaths candidateH, horizontalCount, halfWidth, halfHeight, tolerance
        horizontalTravel = HiDieSweepTravel(candidateH, horizontalCount)
        With candidateH(horizontalCount)
            preferredRight = (.EndAt > .StartAt)
        End With

        For sideChoice = 0 To 1
            fromRight = (preferredRight Xor (sideChoice = 1))
            For verticalChoice = 0 To 5
                CopyHiDiePaths vertical, verticalCount, candidateV
                OrderHiDieSweep candidateV, verticalCount, halfHeight, halfWidth, tolerance, fromRight, False, _
                                endAllowance:=endAllowance, otherAttachment:=(verticalChoice Mod 2 = 1), _
                                linkPerimeterGap:=(verticalChoice >= 2), linkSplitEnds:=(verticalChoice >= 4)
                MoveHiDieShortPaths candidateV, verticalCount, halfHeight, halfWidth, tolerance
                With candidateH(horizontalCount)
                    entryTravel = HiDieJump(candidateV(1).Axis - .EndAt, candidateV(1).StartAt - .Axis)
                End With
                If sideChoice = 0 Then
                    If verticalChoice = 0 Then preferredEntryTravel = entryTravel
                ElseIf entryTravel > preferredEntryTravel + tolerance Then
                    Exit For
                End If

                candidateTravel = horizontalTravel + entryTravel + HiDieSweepTravel(candidateV, verticalCount)
                If bestTravel < 0# Or candidateTravel < bestTravel - tolerance Then
                    bestTravel = candidateTravel
                    CopyHiDiePaths candidateH, horizontalCount, bestH
                    CopyHiDiePaths candidateV, verticalCount, bestV
                End If
            Next verticalChoice
        Next sideChoice
    Next horizontalChoice

    For i = 1 To horizontalCount
        horizontal(i) = bestH(i)
    Next i
    For i = 1 To verticalCount
        vertical(i) = bestV(i)
    Next i
End Sub

Private Sub CopyHiDiePaths(ByRef source() As CutSegment, ByVal count As Long, ByRef destination() As CutSegment)
    Dim i As Long

    ReDim destination(1 To count)
    For i = 1 To count
        destination(i) = source(i)
    Next i
End Sub

Private Function HiDieSweepTravel(ByRef segments() As CutSegment, ByVal count As Long) As Double
    Dim i As Long, distance As Double

    For i = 2 To count
        distance = distance + HiDiePathTravel(segments(i - 1), segments(i))
    Next i
    HiDieSweepTravel = distance
End Function

Private Function HiDiePathTravel(ByRef previous As CutSegment, ByRef following As CutSegment) As Double
    HiDiePathTravel = HiDieJump(following.Axis - previous.Axis, following.StartAt - previous.EndAt)
End Function

Private Function HiDieJump(ByVal dx As Double, ByVal dy As Double) As Double
    HiDieJump = Sqr(dx * dx + dy * dy)
End Function

Private Sub MoveHiDieShortPaths(ByRef ordered() As CutSegment, ByVal count As Long, _
                                ByVal halfSpan As Double, ByVal halfAcross As Double, ByVal tolerance As Double)
    Dim i As Long, shortPath As CutSegment, first As CutSegment, second As CutSegment
    Dim pathLength As Double, firstLength As Double, secondLength As Double
    Dim beforeTravel As Double, afterTravel As Double

    ' Try the short path after the two same-direction parts of the next axis.
    ' Include both boundary jumps so a shorter entry cannot hide a longer exit.
    i = 2
    Do While i <= count - 3
        shortPath = ordered(i)
        first = ordered(i + 1)
        second = ordered(i + 2)
        If first.Axis = second.Axis And first.Axis <> ordered(i + 3).Axis And _
           (shortPath.Axis - ordered(i - 1).Axis) * (first.Axis - shortPath.Axis) > 0# And _
           Abs(first.Axis - shortPath.Axis) < halfAcross - tolerance Then
            pathLength = shortPath.EndAt - shortPath.StartAt
            firstLength = first.EndAt - first.StartAt
            secondLength = second.EndAt - second.StartAt
            If Abs(pathLength) < halfSpan - tolerance And pathLength * firstLength > 0# And _
               pathLength * secondLength > 0# And Abs(second.StartAt - first.EndAt) < halfSpan - tolerance And _
               (shortPath.StartAt - first.StartAt) * pathLength >= 0# And _
               (second.EndAt - shortPath.EndAt) * pathLength >= 0# Then
                beforeTravel = HiDiePathTravel(ordered(i - 1), shortPath) + HiDiePathTravel(shortPath, first) + _
                               HiDiePathTravel(second, ordered(i + 3))
                afterTravel = HiDiePathTravel(ordered(i - 1), first) + HiDiePathTravel(second, shortPath) + _
                              HiDiePathTravel(shortPath, ordered(i + 3))
                If afterTravel < beforeTravel - tolerance Then
                    ordered(i) = first
                    ordered(i + 1) = second
                    ordered(i + 2) = shortPath
                    i = i + 2
                End If
            End If
        End If
        i = i + 1
    Loop
End Sub

Private Sub OrderHiDieSweep(ByRef segments() As CutSegment, ByVal count As Long, _
                            ByVal halfSpan As Double, ByVal halfAcross As Double, ByVal tolerance As Double, _
                            ByVal fromLastAxis As Boolean, ByVal forward As Boolean, _
                            Optional ByVal endAllowance As Double = -1#, _
                            Optional ByVal otherAttachment As Boolean = False, _
                            Optional ByVal linkPerimeterGap As Boolean = False, _
                            Optional ByVal includeInsetEnds As Boolean = False, _
                            Optional ByVal linkSplitEnds As Boolean = False)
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

    If linkPerimeterGap And axisCount >= 4 Then
        AttachHiDiePerimeterGap segments, axes(firstAxis), axes(firstAxis + axisStep), _
                                axes(firstAxis + 2 * axisStep), halfSpan, halfAcross, _
                                endAllowance, tolerance, attachments
    End If

    For axisIndex = firstAxis To lastAxis Step axisStep
        first = axes(axisIndex).FirstPath
        ' Keep the perimeter paths in their own sweep positions.
        If axisIndex > 1 And axisIndex < axisCount And first = axes(axisIndex).LastPath And _
           Not attachments(first).IsAttached Then
            AttachHiDieBridge segments, axes, axisIndex, axisStep, _
                              halfSpan, halfAcross, tolerance, otherAttachment, attachments
        End If
    Next axisIndex
    If endAllowance >= 0# Then
        If linkSplitEnds Then
            AttachHiDieSplitEnds segments, axes, firstAxis, lastAxis, axisStep, _
                                 halfSpan, halfAcross, endAllowance, tolerance, forward, attachments
        End If
        AttachHiDieEnds segments, axes, firstAxis, lastAxis, axisStep, _
                         halfSpan, halfAcross, tolerance, endAllowance, forward, otherAttachment, attachments
        If includeInsetEnds Then
            AttachHiDieEnds segments, axes, firstAxis, lastAxis, axisStep, _
                             halfSpan, halfAcross, tolerance, endAllowance, forward, otherAttachment, attachments, _
                             insetEnds:=True
        End If
    End If

    For axisIndex = firstAxis To lastAxis Step axisStep
        first = axes(axisIndex).FirstPath
        last = axes(axisIndex).LastPath
        If Not attachments(first).IsAttached Then
            OrderHiDieAxis segments, first, last, attachments, halfSpan, tolerance, forward, ordered, written
        End If
    Next axisIndex

    If written <> count Then
        Err.Raise vbObjectError + 5610, , _
                  "Rencana HiDie tidak lengkap. Hanya " & written & " dari " & count & " segmen yang masuk urutan potong."
    End If
    For i = 1 To count
        segments(i) = ordered(i)
    Next i
End Sub

Private Sub AttachHiDieSplitEnds(ByRef segments() As CutSegment, ByRef axes() As CutAxis, _
                                 ByVal firstAxis As Long, ByVal lastAxis As Long, ByVal axisStep As Long, _
                                 ByVal halfSpan As Double, ByVal halfAcross As Double, ByVal allowance As Double, _
                                 ByVal tolerance As Double, ByVal forward As Boolean, ByRef attachments() As HiDieAttachment)
    Dim isLongRun() As Boolean, axisIndex As Long, neighbor As Long, opposite As Long, side As Long
    Dim first As Long, last As Long, hostFirst As Long, hostLast As Long
    Dim bestFirst As Long, bestLast As Long, distance As Double, bestDistance As Double
    Dim linkStart As Boolean, linkEnd As Boolean, paired As Boolean, eligible As Boolean
    Dim emptyAttachment As HiDieAttachment

    ReDim isLongRun(1 To UBound(axes))
    For axisIndex = firstAxis To lastAxis Step axisStep
        isLongRun(axisIndex) = IsLongHiDieRun(segments, axes(axisIndex), halfSpan, tolerance)
    Next axisIndex

    For axisIndex = firstAxis + axisStep To lastAxis - axisStep Step axisStep
        first = axes(axisIndex).FirstPath
        last = axes(axisIndex).LastPath
        ' Emit a split axis in place when its gap already hosts a bridge.
        If last - first <= 1 And attachments(first).GapPath = 0 And Not isLongRun(axisIndex) And _
           segments(first).EndAt - segments(first).StartAt <= halfSpan + tolerance And _
           segments(last).EndAt - segments(last).StartAt <= halfSpan + tolerance And _
           Not attachments(first).IsAttached And Not attachments(last).IsAttached Then
            paired = (first <> last)
            bestFirst = 0
            bestLast = 0
            For side = 1 To -1 Step -2
                neighbor = axisIndex + side * axisStep
                hostFirst = axes(neighbor).FirstPath
                hostLast = axes(neighbor).LastPath
                distance = Abs(segments(first).Axis - segments(hostFirst).Axis)
                If isLongRun(neighbor) And (paired Or hostFirst <> hostLast) And _
                   distance < halfAcross - tolerance And _
                   PreferHiDieHost(bestFirst <> 0 Or bestLast <> 0, distance, bestDistance, tolerance, False) Then
                    linkStart = MatchesHiDieRunEnd(segments(first), segments(hostFirst), attachments(hostFirst), _
                                                    neighbor = firstAxis, forward, allowance, tolerance, True)
                    linkEnd = MatchesHiDieRunEnd(segments(last), segments(hostLast), attachments(hostLast), _
                                                  neighbor = firstAxis, forward, allowance, tolerance, False)
                    If paired Then
                        eligible = (linkStart And linkEnd)
                    Else
                        ' A single path can use a split run when it has a competing host on the same end.
                        opposite = axisIndex - side * axisStep
                        eligible = isLongRun(opposite) And _
                                   Abs(segments(first).Axis - segments(axes(opposite).FirstPath).Axis) < halfAcross - tolerance
                        If linkStart Then
                            linkStart = eligible And _
                                        MatchesHiDieRunEnd(segments(first), segments(axes(opposite).FirstPath), emptyAttachment, _
                                                           opposite = firstAxis, forward, allowance, tolerance, True)
                        End If
                        If linkEnd Then
                            linkEnd = eligible And _
                                      MatchesHiDieRunEnd(segments(last), segments(axes(opposite).LastPath), emptyAttachment, _
                                                         opposite = firstAxis, forward, allowance, tolerance, False)
                        End If
                        If linkStart Then linkEnd = False
                        eligible = (linkStart Or linkEnd)
                    End If
                    If eligible Then
                        bestDistance = distance
                        bestFirst = 0
                        bestLast = 0
                        If linkStart Then bestFirst = hostFirst
                        If linkEnd Then bestLast = hostLast
                    End If
                End If
            Next side
            If bestFirst <> 0 Then
                attachments(bestFirst).AtStart = first
                attachments(first).IsAttached = True
            End If
            If bestLast <> 0 Then
                attachments(bestLast).AtEnd = last
                attachments(last).IsAttached = True
            End If
        End If
    Next axisIndex
End Sub

Private Function MatchesHiDieRunEnd(ByRef candidate As CutSegment, ByRef host As CutSegment, _
                                     ByRef attachment As HiDieAttachment, ByVal firstAxis As Boolean, _
                                     ByVal forward As Boolean, ByVal allowance As Double, ByVal tolerance As Double, _
                                     ByVal lowEnd As Boolean) As Boolean
    Dim atStart As Boolean

    If MatchHiDieEnd(candidate, host, attachment, firstAxis, forward, allowance, tolerance, False, atStart) Then
        MatchesHiDieRunEnd = (atStart = lowEnd)
    End If
End Function

Private Function IsLongHiDieRun(ByRef segments() As CutSegment, ByRef axis As CutAxis, _
                                 ByVal halfSpan As Double, ByVal tolerance As Double) As Boolean
    Dim i As Long, cutLength As Double

    For i = axis.FirstPath To axis.LastPath - 1
        If Not IsCloseHiDieGap(segments, i, halfSpan, tolerance) Then Exit Function
        cutLength = cutLength + segments(i).EndAt - segments(i).StartAt
    Next i
    cutLength = cutLength + segments(axis.LastPath).EndAt - segments(axis.LastPath).StartAt
    IsLongHiDieRun = (cutLength > halfSpan + tolerance)
End Function

Private Sub AttachHiDiePerimeterGap(ByRef segments() As CutSegment, ByRef perimeter As CutAxis, _
                                    ByRef nearAxis As CutAxis, ByRef farAxis As CutAxis, _
                                    ByVal halfSpan As Double, ByVal halfAcross As Double, _
                                    ByVal allowance As Double, ByVal tolerance As Double, _
                                    ByRef attachments() As HiDieAttachment)
    Dim nearPath As Long, farPath As Long, gap As Long, extensionAtLowEnd As Boolean

    nearPath = nearAxis.FirstPath
    farPath = farAxis.FirstPath
    If nearPath <> nearAxis.LastPath Or farPath <> farAxis.LastPath Then Exit Sub
    If segments(nearPath).EndAt - segments(nearPath).StartAt >= halfSpan - tolerance Or _
       segments(farPath).EndAt - segments(farPath).StartAt >= halfSpan - tolerance Then Exit Sub
    If Abs(segments(farPath).Axis - segments(perimeter.FirstPath).Axis) >= halfAcross - tolerance Then Exit Sub

    ' At a step in the perimeter, an offset can extend past the two corners of the gap.
    For gap = perimeter.FirstPath To perimeter.LastPath - 1
        If IsCloseHiDieGap(segments, gap, halfSpan, tolerance) And _
           Abs(segments(nearPath).StartAt - segments(gap).EndAt) <= allowance And _
           Abs(segments(nearPath).EndAt - segments(gap + 1).StartAt) <= allowance Then
            extensionAtLowEnd = (segments(farPath).StartAt < segments(nearPath).StartAt - tolerance And _
                                 Abs(segments(farPath).EndAt - segments(nearPath).StartAt) <= allowance)
            If extensionAtLowEnd Or _
               (segments(farPath).EndAt > segments(nearPath).EndAt + tolerance And _
                Abs(segments(farPath).StartAt - segments(nearPath).EndAt) <= allowance) Then
                attachments(gap).GapPath = nearPath
                attachments(gap).GapExtension = farPath
                attachments(gap).GapExtensionAtLowEnd = extensionAtLowEnd
                attachments(nearPath).IsAttached = True
                attachments(farPath).IsAttached = True
                Exit Sub
            End If
        End If
    Next gap
End Sub

Private Sub AttachHiDieBridge(ByRef segments() As CutSegment, ByRef axes() As CutAxis, _
                              ByVal axisIndex As Long, ByVal axisStep As Long, ByVal halfSpan As Double, _
                              ByVal halfAcross As Double, ByVal tolerance As Double, ByVal otherAttachment As Boolean, _
                              ByRef attachments() As HiDieAttachment)
    Dim candidate As Long, neighbor As Long, side As Long, i As Long, bestGap As Long
    Dim distance As Double, bestDistance As Double

    candidate = axes(axisIndex).FirstPath
    ' On equal distances, prefer the next axis in the sweep, as in the orange path.
    For side = 1 To -1 Step -2
        neighbor = axisIndex + side * axisStep
        distance = Abs(segments(candidate).Axis - segments(axes(neighbor).FirstPath).Axis)
        If distance < halfAcross - tolerance And _
           PreferHiDieHost(bestGap <> 0, distance, bestDistance, tolerance, otherAttachment) Then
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
                            ByVal endAllowance As Double, ByVal forward As Boolean, ByVal otherAttachment As Boolean, _
                            ByRef attachments() As HiDieAttachment, Optional ByVal insetEnds As Boolean = False)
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
            ' Try both sides on a tie when scoring paths with aligned inset ends.
            For side = 1 To 2
                hostAxis = nextLongAxis(axisIndex)
                If (side = 2) Xor (insetEnds And otherAttachment) Then hostAxis = longAxis
                If hostAxis <> 0 Then
                    host = axes(hostAxis).FirstPath
                    distance = Abs(segments(candidate).Axis - segments(host).Axis)
                    If distance < halfAcross - tolerance And _
                       PreferHiDieHost(bestHost <> 0, distance, bestDistance, tolerance, otherAttachment) Then
                        matched = MatchHiDieEnd(segments(candidate), segments(host), attachments(host), _
                                                hostAxis = firstAxis, forward, endAllowance, tolerance, insetEnds, atStart)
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

Private Function PreferHiDieHost(ByVal hasHost As Boolean, ByVal distance As Double, ByVal bestDistance As Double, _
                                 ByVal tolerance As Double, ByVal otherAttachment As Boolean) As Boolean
    If Not hasHost Then
        PreferHiDieHost = True
    ElseIf otherAttachment Then
        PreferHiDieHost = (distance > bestDistance + tolerance)
    Else
        PreferHiDieHost = (distance < bestDistance - tolerance)
    End If
End Function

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
                               ByVal tolerance As Double, ByVal insetEnds As Boolean, ByRef atStart As Boolean) As Boolean
    Dim matchesStart As Boolean, matchesEnd As Boolean

    If insetEnds Then
        If candidate.StartAt < host.StartAt - endAllowance Or candidate.EndAt > host.EndAt + endAllowance Then Exit Function
        matchesStart = (Abs(candidate.StartAt - host.StartAt) <= endAllowance)
        matchesEnd = (Abs(candidate.EndAt - host.EndAt) <= endAllowance)
    Else
        matchesStart = (candidate.StartAt < host.StartAt - tolerance And Abs(candidate.EndAt - host.StartAt) <= endAllowance)
        matchesEnd = (candidate.EndAt > host.EndAt + tolerance And Abs(candidate.StartAt - host.EndAt) <= endAllowance)
    End If

    ' Keep the first cut at its original start point.
    If matchesStart And attachment.AtStart = 0 And (Not firstAxis Or Not forward) Then
        atStart = True
        MatchHiDieEnd = True
    ElseIf matchesEnd And attachment.AtEnd = 0 And (Not firstAxis Or forward) Then
        atStart = False
        MatchHiDieEnd = True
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
    Dim i As Long, gapIndex As Long, bridge As Long, extension As Long, before As Long, after As Long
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
            If before <> 0 Then AppendHiDiePath segments, attachments, before, forward, ordered, written, cutLength
            AppendHiDiePath segments, attachments, i, forward, ordered, written, cutLength
            If after <> 0 Then AppendHiDiePath segments, attachments, after, forward, ordered, written, cutLength
            If i <> toIndex Then
                gapIndex = i
                If Not forward Then gapIndex = i - 1
                bridge = attachments(gapIndex).GapPath
                extension = attachments(gapIndex).GapExtension
                If extension <> 0 And attachments(gapIndex).GapExtensionAtLowEnd = forward Then
                    AppendHiDiePath segments, attachments, extension, forward, ordered, written, cutLength
                    extension = 0
                End If
                If bridge <> 0 Then AppendHiDiePath segments, attachments, bridge, forward, ordered, written, cutLength
                If extension <> 0 Then AppendHiDiePath segments, attachments, extension, forward, ordered, written, cutLength
            End If
        Next i
        If cutLength > halfSpan + tolerance Then forward = Not forward
    Loop
End Sub

Private Sub AppendHiDiePath(ByRef segments() As CutSegment, ByRef attachments() As HiDieAttachment, _
                            ByVal pathIndex As Long, ByVal forward As Boolean, _
                            ByRef ordered() As CutSegment, ByRef written As Long, ByRef cutLength As Double)
    If pathIndex < 1 Or pathIndex > UBound(attachments) Then
        Err.Raise vbObjectError + 5611, , "Rencana HiDie mengacu ke segmen yang tidak tersedia."
    End If
    If attachments(pathIndex).WasEmitted Then
        Err.Raise vbObjectError + 5612, , "Rencana HiDie memasukkan segmen yang sama lebih dari sekali."
    End If

    attachments(pathIndex).WasEmitted = True
    written = written + 1
    ordered(written) = segments(pathIndex)
    If Not forward Then ReversePathDirection ordered(written)
    With segments(pathIndex)
        cutLength = cutLength + (.EndAt - .StartAt)
    End With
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

    Select Case AutoCutlineGroupRole(sourceShape)
        Case CUTLINE_GROUP_ROLE
            Exit Sub
        Case TARGET_GROUP_ROLE
            For Each member In sourceShape.Shapes
                CollectTargetBounds member, targets, targetCount
            Next member
            Exit Sub
    End Select

    sourceShape.GetBoundingBox x, y, width, height, False
    If width <= 0# Or height <= 0# Then Exit Sub
    If targetCount = UBound(targets) Then ReDim Preserve targets(1 To targetCount * 2)
    targetCount = targetCount + 1
    With targets(targetCount)
        .ShapeId = sourceShape.StaticID
        .LeftX = x
        .RightX = x + width
        .TopY = y + height
        .BottomY = y
    End With
End Sub

Private Function AutoCutlineGroupRole(ByVal sourceShape As Shape) As String
    If sourceShape.Type <> cdrGroupShape Then Exit Function
    If sourceShape.Properties.Exists(GROUP_PROPERTY, GROUP_ROLE_INDEX) Then
        AutoCutlineGroupRole = CStr(sourceShape.Properties.Item(GROUP_PROPERTY, GROUP_ROLE_INDEX))
    End If
End Function

Private Function PlanCutSegments(ByRef segments() As CutSegment, ByRef targets() As TargetBounds, _
                                 ByVal targetCount As Long, ByVal offset As Double, _
                                 ByVal tolerance As Double, ByVal isHorizontal As Boolean) As Long
    Dim count As Long, i As Long

    count = MergeSegments(segments, 2 * targetCount, tolerance)
    If offset > 0# Then
        For i = 1 To count
            ExtendCutSegment segments(i), targets, targetCount, offset, tolerance, isHorizontal
        Next i
        count = MergeSegments(segments, count, 0#, tolerance * OFFSET_ROUNDING_TOLERANCE_FACTOR)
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
                segment.StartClipped = True
            End If
            If alongFar > segment.EndAt And alongNear < endAt Then
                endAt = alongNear
                If endAt < segment.EndAt Then endAt = segment.EndAt
                segment.EndClipped = True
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
    segment.StartClipped = False
    segment.EndClipped = False
End Sub

Private Function MergeSegments(ByRef segments() As CutSegment, ByVal count As Long, _
                               ByVal tolerance As Double, Optional ByVal roundingTolerance As Double = 0#) As Long
    Dim first As Long, last As Long, i As Long
    Dim axis As Double, startAt As Double, endAt As Double, maxGap As Double
    Dim endClipped As Boolean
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
        endClipped = segments(first).EndClipped
        For i = first + 1 To last
            ' Rounding tolerance is for extended endpoints, without spanning a clipped gap.
            maxGap = tolerance
            If Not endClipped And Not segments(i).StartClipped Then maxGap = maxGap + roundingTolerance
            If segments(i).StartAt - endAt > maxGap Then
                mergedCount = mergedCount + 1
                SetSegment segments(mergedCount), axis, startAt, endAt
                startAt = segments(i).StartAt
                endAt = segments(i).EndAt
                endClipped = segments(i).EndClipped
            ElseIf segments(i).EndAt > endAt Then
                endAt = segments(i).EndAt
                endClipped = segments(i).EndClipped
            ElseIf segments(i).EndAt = endAt Then
                endClipped = endClipped Or segments(i).EndClipped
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
