Option Explicit

Private Const JOIN_TOLERANCE_MM As Double = 0.001
Private Const OFFSET_ROUNDING_TOLERANCE_FACTOR As Double = 0.001
Private Const OUTLINE_WIDTH_MM As Double = 0.0762
Private Const DIE_A_MARK_LENGTH_MM As Double = 5#
Private Const DIE_A_MARK_GAP_MM As Double = 3#
Private Const DIE_A_MARK_CLEARANCE_MM As Double = 1#
Private Const DIE_A_HORIZONTAL_INSET_MM As Double = 20#
Private Const DIE_A_VERTICAL_INSET_MM As Double = 10#
Private Const MARK_INDEX As Long = 0
Private Const GROUP_PROPERTY As String = "Rin.AutoCutline"
Private Const GROUP_ROLE_INDEX As Long = 1
Private Const GROUP_TARGET_KEY_INDEX As Long = 2
Private Const GROUP_MODE_INDEX As Long = 3
Private Const GROUP_JOIN_LINE_INDEX As Long = 4
Private Const TARGET_GROUP_ROLE As String = "Targets"
Private Const CUTLINE_GROUP_ROLE As String = "Cutlines"
Private Const KISS_A_MODE As String = "KissA"

Private Type CutlineEdge
    First As ACLPathPoint
    Last As ACLPathPoint
End Type

Private Type CutlineGeometry
    SingleOpenPath As Boolean
    SegmentCount As Long
    StraightEdgeCount As Long
    Edges() As CutlineEdge
End Type

Private Type CutlineScan
    IndexById As Object
    Count As Long
    Curves() As CutlineGeometry
End Type

Public Sub ACLCreateBoundingBoxLines(ByVal offsetMm As Double, _
                                     Optional ByVal reverseVertical As Boolean = False, _
                                     Optional ByVal includeDieAMarks As Boolean = False, _
                                     Optional ByVal alternatePathDirections As Boolean = False, _
                                     Optional ByVal kissA As Boolean = False, _
                                     Optional ByVal joinLine As Boolean = False)
    Dim doc As Document
    Dim selectedShapes As ShapeRange, targetRoots As ShapeRange, outputShapes As ShapeRange
    Dim targetLayer As Layer
    Dim sourceLayer As Layer, sourceGroup As Shape, cutlineGroup As Shape
    Dim horizontal() As ACLCutSegment, vertical() As ACLCutSegment
    Dim horizontalPath() As ACLPathPoint, verticalPath() As ACLPathPoint
    Dim targets() As ACLTargetBounds, targetCount As Long, bounds As ACLTargetBounds
    Dim horizontalCount As Long, verticalCount As Long, outputCount As Long, firstSegment As Long
    Dim unitPerMm As Double, offset As Double, tolerance As Double, outlineWidth As Double
    Dim lineColor As Color, solidStyle As OutlineStyle
    Dim noArrow As ArrowHead
    Dim created() As Shape, lineShape As Shape
    Dim i As Long, createdCount As Long
    Dim operation As String, errorNumber As Long, errorDescription As String
    Dim cleanupFailed As Boolean, sourceGroupingStarted As Boolean, restoreActiveLayer As Boolean
    Dim selectingExistingCutline As Boolean
    Dim reusableLayerPrintable As Boolean
    Dim targetKey As String, cutMode As String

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
    If kissA Then
        includeDieAMarks = False
        alternatePathDirections = False
        reverseVertical = False
    End If
    cutMode = CutlineMode(kissA, includeDieAMarks, alternatePathDirections)
    joinLine = kissA And joinLine
    firstSegment = 1
    If joinLine Then
        bounds = CombinedTargetBounds(targets, targetCount)
        ACLKissAPlanner.ACLPlanKissAGrid targets, targetCount, bounds, offset, tolerance, horizontalPath, verticalPath
        outputCount = 2
    Else
        horizontalCount = PlanCutSegments(horizontal, targets, targetCount, offset, tolerance, True)
        verticalCount = PlanCutSegments(vertical, targets, targetCount, offset, tolerance, False)
        If alternatePathDirections Then
            bounds = CombinedTargetBounds(targets, targetCount)
            ACLHiDiePlanner.ArrangeHiDiePaths horizontal, horizontalCount, vertical, verticalCount, _
                                              bounds.RightX - bounds.LeftX, bounds.TopY - bounds.BottomY, offset, tolerance
        ElseIf reverseVertical Then
            ReverseVerticalPaths vertical, verticalCount
        End If

        outputCount = horizontalCount + verticalCount
        If includeDieAMarks Then
            PlanDieAMarks targets, targetCount, unitPerMm, offset, reverseVertical, _
                          horizontal(MARK_INDEX), vertical(MARK_INDEX)
            firstSegment = MARK_INDEX
            outputCount = outputCount + 2
        End If
    End If
    outlineWidth = OUTLINE_WIDTH_MM * unitPerMm
    targetKey = CutlineTargetKey(targets, targetCount)
    Set cutlineGroup = FindReusableCutline(doc.ActivePage, targetKey, cutMode, joinLine, _
                                           horizontal, horizontalCount, vertical, verticalCount, _
                                           horizontalPath, verticalPath, firstSegment, outputCount, outlineWidth, tolerance)
    If Not cutlineGroup Is Nothing Then
        reusableLayerPrintable = cutlineGroup.Layer.Printable
        operation = "Memilih group Cutline yang sudah ada"
        selectingExistingCutline = True
        On Error GoTo WriteFailed
        SelectCutlineGroup doc, cutlineGroup
        On Error GoTo 0
        If reusableLayerPrintable Then
            MsgBox "Cutline yang sesuai sudah ada pada halaman aktif.", vbInformation, "AutoCutline"
        Else
            MsgBox "Cutline yang sesuai sudah ada, tetapi berada di layer non-printable (draf).", vbExclamation, "AutoCutline"
        End If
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
    If joinLine Then
        operation = "Membuat lintasan horizontal Kiss A"
        Set lineShape = CreateJoinedCutline(doc, targetLayer, horizontalPath)
        createdCount = 1
        Set created(1) = lineShape
        FormatCutline lineShape, outlineWidth, lineColor, solidStyle, noArrow, operation

        operation = "Membuat lintasan vertikal Kiss A"
        Set lineShape = CreateJoinedCutline(doc, targetLayer, verticalPath)
        createdCount = 2
        Set created(2) = lineShape
        FormatCutline lineShape, outlineWidth, lineColor, solidStyle, noArrow, operation
    Else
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
    End If

    operation = "Membuat group Cutline"
    For i = 1 To createdCount
        outputShapes.Add created(i)
    Next i
    GroupInStackOrder outputShapes, targetLayer, cutlineGroup
    cutlineGroup.Name = "AutoCutline - Cutline"
    cutlineGroup.Properties.Item(GROUP_PROPERTY, GROUP_ROLE_INDEX) = CUTLINE_GROUP_ROLE
    cutlineGroup.Properties.Item(GROUP_PROPERTY, GROUP_TARGET_KEY_INDEX) = targetKey
    cutlineGroup.Properties.Item(GROUP_PROPERTY, GROUP_MODE_INDEX) = cutMode
    cutlineGroup.Properties.Item(GROUP_PROPERTY, GROUP_JOIN_LINE_INDEX) = CStr(Abs(CLng(joinLine)))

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

Private Sub ValidateTargetOverlap(ByRef targets() As ACLTargetBounds, ByVal count As Long, ByVal tolerance As Double)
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

Private Function TargetBoxesOverlap(ByRef a As ACLTargetBounds, ByRef b As ACLTargetBounds, _
                                    ByVal tolerance As Double) As Boolean
    If a.RightX - a.LeftX <= tolerance Or b.RightX - b.LeftX <= tolerance Or _
       a.TopY - a.BottomY <= tolerance Or b.TopY - b.BottomY <= tolerance Then Exit Function
    If a.RightX - b.LeftX <= tolerance Or b.RightX - a.LeftX <= tolerance Or _
       a.TopY - b.BottomY <= tolerance Or b.TopY - a.BottomY <= tolerance Then Exit Function

    ' Coincident boxes share exactly the same cuts; MergeSegments removes those duplicates.
    TargetBoxesOverlap = (Abs(a.LeftX - b.LeftX) > tolerance Or Abs(a.RightX - b.RightX) > tolerance Or _
                          Abs(a.BottomY - b.BottomY) > tolerance Or Abs(a.TopY - b.TopY) > tolerance)
End Function

Private Function CutlineTargetKey(ByRef targets() As ACLTargetBounds, ByVal count As Long) As String
    Dim ids() As ACLCutSegment, parts() As String, i As Long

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

Private Function CutlineMode(ByVal kissA As Boolean, ByVal dieA As Boolean, ByVal hiDie As Boolean) As String
    If kissA Then
        CutlineMode = KISS_A_MODE
    ElseIf dieA Then
        CutlineMode = "DieA"
    ElseIf hiDie Then
        CutlineMode = "HiDie"
    Else
        CutlineMode = "HiKiss"
    End If
End Function

Private Function ReuseIdentityMatches(ByVal group As Shape, ByVal sameTarget As Boolean, _
                                      ByVal cutMode As String, ByVal joinLine As Boolean) As Boolean
    Dim hasMode As Boolean, hasJoinLine As Boolean

    With group.Properties
        hasMode = .Exists(GROUP_PROPERTY, GROUP_MODE_INDEX)
        hasJoinLine = .Exists(GROUP_PROPERTY, GROUP_JOIN_LINE_INDEX)
        If Not hasMode And Not hasJoinLine Then
            ' Legacy groups only had a target key. Preserve the former geometry check for legacy modes.
            ReuseIdentityMatches = (cutMode <> KISS_A_MODE)
        ElseIf sameTarget And hasMode And hasJoinLine Then
            ReuseIdentityMatches = (CStr(.Item(GROUP_PROPERTY, GROUP_MODE_INDEX)) = cutMode And _
                                    CStr(.Item(GROUP_PROPERTY, GROUP_JOIN_LINE_INDEX)) = CStr(Abs(CLng(joinLine))))
        End If
    End With
End Function

Private Function FindReusableCutline(ByVal page As Page, ByVal targetKey As String, _
                                      ByVal cutMode As String, ByVal joinLine As Boolean, _
                                      ByRef horizontal() As ACLCutSegment, ByVal horizontalCount As Long, _
                                      ByRef vertical() As ACLCutSegment, ByVal verticalCount As Long, _
                                      ByRef horizontalPath() As ACLPathPoint, ByRef verticalPath() As ACLPathPoint, _
                                      ByVal firstSegment As Long, ByVal outputCount As Long, _
                                      ByVal outlineWidth As Double, ByVal tolerance As Double) As Shape
    Dim group As Shape, reusableCutline As Shape
    Dim cutlineGroups As New Collection
    Dim horizontalByAxis() As ACLCutSegment, verticalByAxis() As ACLCutSegment
    Dim overlapIndexReady As Boolean, sameTarget As Boolean, reusable As Boolean
    Dim scan As CutlineScan

    CollectCutlineGroups page.Shapes, cutlineGroups
    For Each group In cutlineGroups
        sameTarget = False
        If group.Properties.Exists(GROUP_PROPERTY, GROUP_TARGET_KEY_INDEX) Then
            sameTarget = (CStr(group.Properties.Item(GROUP_PROPERTY, GROUP_TARGET_KEY_INDEX)) = targetKey)
        End If
        reusable = False
        If ReuseIdentityMatches(group, sameTarget, cutMode, joinLine) Then
            If joinLine Then
                reusable = JoinedGroupMatches(group, horizontalPath, verticalPath, outlineWidth, tolerance, scan)
            Else
                reusable = CutlineGroupMatches(group, horizontal, horizontalCount, vertical, verticalCount, _
                                               firstSegment, outputCount, outlineWidth, tolerance, scan)
            End If
        End If
        If reusable Then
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
            If sameTarget Then
                Err.Raise vbObjectError + 5615, , _
                          "Target ini sudah memiliki Cutline yang berbeda. Pindahkan group lama ke halaman lain atau hapus sebelum Process ulang."
            End If
            If Not overlapIndexReady Then
                If joinLine Then
                    IndexJoinedCutlines horizontalPath, verticalPath, horizontalByAxis, verticalByAxis
                Else
                    CopyCutlinesByAxis horizontal, firstSegment, horizontalCount, horizontalByAxis
                    CopyCutlinesByAxis vertical, firstSegment, verticalCount, verticalByAxis
                End If
                overlapIndexReady = True
            End If
            If CutlineGroupOverlaps(group, horizontalByAxis, verticalByAxis, tolerance, scan) Then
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

Private Sub CopyCutlinesByAxis(ByRef planned() As ACLCutSegment, ByVal first As Long, ByVal last As Long, _
                               ByRef byAxis() As ACLCutSegment)
    Dim i As Long, index As Long

    ReDim byAxis(1 To last - first + 1)
    For i = first To last
        index = i - first + 1
        byAxis(index) = planned(i)
        If byAxis(index).StartAt > byAxis(index).EndAt Then ACLHiDiePlanner.ACLReversePathDirection byAxis(index)
    Next i
    SortSegments byAxis, 1, UBound(byAxis), True
End Sub

Private Sub IndexJoinedCutlines(ByRef horizontalPath() As ACLPathPoint, ByRef verticalPath() As ACLPathPoint, _
                                ByRef horizontalByAxis() As ACLCutSegment, ByRef verticalByAxis() As ACLCutSegment)
    Dim segmentCount As Long, horizontalCount As Long, verticalCount As Long

    segmentCount = UBound(horizontalPath) + UBound(verticalPath) - 2
    ReDim horizontalByAxis(1 To segmentCount)
    ReDim verticalByAxis(1 To segmentCount)
    IndexJoinedPath horizontalPath, horizontalByAxis, horizontalCount, verticalByAxis, verticalCount
    IndexJoinedPath verticalPath, horizontalByAxis, horizontalCount, verticalByAxis, verticalCount
    ReDim Preserve horizontalByAxis(1 To horizontalCount)
    ReDim Preserve verticalByAxis(1 To verticalCount)
    SortSegments horizontalByAxis, 1, horizontalCount, True
    SortSegments verticalByAxis, 1, verticalCount, True
End Sub

Private Sub IndexJoinedPath(ByRef path() As ACLPathPoint, _
                            ByRef horizontalByAxis() As ACLCutSegment, ByRef horizontalCount As Long, _
                            ByRef verticalByAxis() As ACLCutSegment, ByRef verticalCount As Long)
    Dim i As Long

    For i = 2 To UBound(path)
        If path(i - 1).Y = path(i).Y Then
            horizontalCount = horizontalCount + 1
            SetOrderedSegment horizontalByAxis(horizontalCount), -path(i).Y, path(i - 1).X, path(i).X
        Else
            verticalCount = verticalCount + 1
            SetOrderedSegment verticalByAxis(verticalCount), path(i).X, -path(i - 1).Y, -path(i).Y
        End If
    Next i
End Sub

Private Sub SetOrderedSegment(ByRef segment As ACLCutSegment, ByVal axis As Double, _
                              ByVal startAt As Double, ByVal endAt As Double)
    SetSegment segment, axis, startAt, endAt
    If startAt > endAt Then ACLHiDiePlanner.ACLReversePathDirection segment
End Sub

Private Function ReadCutlineGeometry(ByVal line As Shape, ByRef scan As CutlineScan) As Long
    Dim key As Long, index As Long, i As Long
    Dim pathCurve As Curve, path As SubPath, edges As Segments, edge As Segment

    If scan.IndexById Is Nothing Then
        Set scan.IndexById = CreateObject("Scripting.Dictionary")
        ReDim scan.Curves(1 To 16)
    End If
    key = line.StaticID
    If scan.IndexById.Exists(key) Then
        ReadCutlineGeometry = CLng(scan.IndexById.Item(key))
        Exit Function
    End If

    scan.Count = scan.Count + 1
    index = scan.Count
    If index > UBound(scan.Curves) Then ReDim Preserve scan.Curves(1 To index * 2)
    Set pathCurve = line.DisplayCurve
    If pathCurve.SubPaths.Count = 1 Then
        Set path = pathCurve.SubPaths(1)
        scan.Curves(index).SingleOpenPath = Not path.Closed
        Set edges = path.Segments
    Else
        Set edges = pathCurve.Segments
    End If

    With scan.Curves(index)
        .SegmentCount = edges.Count
        If .SegmentCount > 0 Then ReDim .Edges(1 To .SegmentCount)
        For Each edge In edges
            If edge.Type = cdrLineSegment Then
                i = i + 1
                edge.StartNode.GetPosition .Edges(i).First.X, .Edges(i).First.Y
                edge.EndNode.GetPosition .Edges(i).Last.X, .Edges(i).Last.Y
            End If
        Next edge
        .StraightEdgeCount = i
    End With
    scan.IndexById.Add key, index
    ReadCutlineGeometry = index
End Function

Private Function CutlineGroupOverlaps(ByVal candidate As Shape, ByRef horizontalByAxis() As ACLCutSegment, _
                                      ByRef verticalByAxis() As ACLCutSegment, ByVal tolerance As Double, _
                                      ByRef scan As CutlineScan) As Boolean
    Dim child As Shape, index As Long, i As Long
    Dim startX As Double, startY As Double, endX As Double, endY As Double

    Select Case candidate.Type
        Case cdrGroupShape
            For Each child In candidate.Shapes
                If CutlineGroupOverlaps(child, horizontalByAxis, verticalByAxis, tolerance, scan) Then
                    CutlineGroupOverlaps = True
                    Exit Function
                End If
            Next child
        Case cdrCurveShape
            index = ReadCutlineGeometry(candidate, scan)
            For i = 1 To scan.Curves(index).StraightEdgeCount
                With scan.Curves(index).Edges(i)
                    startX = .First.X
                    startY = .First.Y
                    endX = .Last.X
                    endY = .Last.Y
                End With
                If Abs(startY - endY) <= tolerance And Abs(startX - endX) > tolerance Then
                    CutlineGroupOverlaps = CutlineOverlapsOnAxis(horizontalByAxis, -(startY + endY) / 2#, _
                                                                startX, endX, tolerance)
                ElseIf Abs(startX - endX) <= tolerance And Abs(startY - endY) > tolerance Then
                    CutlineGroupOverlaps = CutlineOverlapsOnAxis(verticalByAxis, (startX + endX) / 2#, _
                                                                -startY, -endY, tolerance)
                End If
                If CutlineGroupOverlaps Then Exit Function
            Next i
    End Select
End Function

Private Function CutlineOverlapsOnAxis(ByRef byAxis() As ACLCutSegment, ByVal axis As Double, _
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

Private Function CutlineGroupMatches(ByVal group As Shape, ByRef horizontal() As ACLCutSegment, _
                                     ByVal horizontalCount As Long, ByRef vertical() As ACLCutSegment, _
                                     ByVal verticalCount As Long, ByVal firstSegment As Long, _
                                     ByVal outputCount As Long, ByVal outlineWidth As Double, _
                                     ByVal tolerance As Double, ByRef scan As CutlineScan) As Boolean
    Dim index As Long, i As Long

    If group.Shapes.Count <> outputCount Then Exit Function
    index = outputCount   ' The cutting order starts at the back of the group.
    For i = firstSegment To horizontalCount
        With horizontal(i)
            If Not CutlineMatches(group.Shapes(index), .StartAt, -.Axis, .EndAt, -.Axis, _
                                   outlineWidth, tolerance, scan) Then Exit Function
        End With
        index = index - 1
    Next i
    For i = firstSegment To verticalCount
        With vertical(i)
            If Not CutlineMatches(group.Shapes(index), .Axis, -.StartAt, .Axis, -.EndAt, _
                                   outlineWidth, tolerance, scan) Then Exit Function
        End With
        index = index - 1
    Next i
    CutlineGroupMatches = True
End Function

Private Function CutlineMatches(ByVal line As Shape, ByVal startX As Double, ByVal startY As Double, _
                                ByVal endX As Double, ByVal endY As Double, _
                                ByVal outlineWidth As Double, ByVal tolerance As Double, _
                                ByRef scan As CutlineScan) As Boolean
    Dim index As Long

    If line.Type <> cdrCurveShape Then Exit Function
    index = ReadCutlineGeometry(line, scan)
    With scan.Curves(index)
        If Not .SingleOpenPath Or .SegmentCount <> 1 Or .StraightEdgeCount <> 1 Then Exit Function
        If Not EdgeMatches(.Edges(1), startX, startY, endX, endY, tolerance) Then Exit Function
    End With
    CutlineMatches = CutlineStyleMatches(line, outlineWidth, tolerance)
End Function

Private Function JoinedGroupMatches(ByVal group As Shape, _
                                    ByRef horizontalPath() As ACLPathPoint, ByRef verticalPath() As ACLPathPoint, _
                                    ByVal outlineWidth As Double, ByVal tolerance As Double, _
                                    ByRef scan As CutlineScan) As Boolean
    If group.Shapes.Count <> 2 Then Exit Function
    If Not JoinedPathMatches(group.Shapes(2), horizontalPath, outlineWidth, tolerance, scan) Then Exit Function
    JoinedGroupMatches = JoinedPathMatches(group.Shapes(1), verticalPath, outlineWidth, tolerance, scan)
End Function

Private Function JoinedPathMatches(ByVal line As Shape, ByRef points() As ACLPathPoint, _
                                   ByVal outlineWidth As Double, ByVal tolerance As Double, _
                                   ByRef scan As CutlineScan) As Boolean
    Dim index As Long, i As Long

    If line.Type <> cdrCurveShape Then Exit Function
    index = ReadCutlineGeometry(line, scan)
    With scan.Curves(index)
        If Not .SingleOpenPath Or .SegmentCount <> UBound(points) - 1 Or _
           .StraightEdgeCount <> .SegmentCount Then Exit Function
        For i = 1 To .SegmentCount
            If Not EdgeMatches(.Edges(i), points(i).X, points(i).Y, _
                               points(i + 1).X, points(i + 1).Y, tolerance) Then Exit Function
        Next i
    End With
    JoinedPathMatches = CutlineStyleMatches(line, outlineWidth, tolerance)
End Function

Private Function EdgeMatches(ByRef edge As CutlineEdge, ByVal startX As Double, ByVal startY As Double, _
                             ByVal endX As Double, ByVal endY As Double, ByVal tolerance As Double) As Boolean
    EdgeMatches = Abs(edge.First.X - startX) <= tolerance And Abs(edge.First.Y - startY) <= tolerance And _
                  Abs(edge.Last.X - endX) <= tolerance And Abs(edge.Last.Y - endY) <= tolerance
End Function

Private Function CutlineStyleMatches(ByVal line As Shape, ByVal outlineWidth As Double, _
                                     ByVal tolerance As Double) As Boolean
    Dim ink As Color, arrow As ArrowHead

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
    CutlineStyleMatches = (ink.CMYKCyan = 0 And ink.CMYKMagenta = 100 And ink.CMYKYellow = 100 And ink.CMYKBlack = 0)
End Function

Private Function CreateJoinedCutline(ByVal doc As Document, ByVal layer As Layer, _
                                     ByRef points() As ACLPathPoint) As Shape
    Dim cutCurve As Curve, path As SubPath, i As Long

    Set cutCurve = Application.CreateCurve(doc)
    Set path = cutCurve.CreateSubPath(points(1).X, points(1).Y)
    For i = 2 To UBound(points)
        path.AppendLineSegment points(i).X, points(i).Y
    Next i
    Set CreateJoinedCutline = layer.CreateCurve(cutCurve)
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

Private Sub PlanDieAMarks(ByRef targets() As ACLTargetBounds, ByVal count As Long, _
                          ByVal unitPerMm As Double, ByVal offset As Double, ByVal reverseVertical As Boolean, _
                          ByRef horizontalMark As ACLCutSegment, ByRef verticalMark As ACLCutSegment)
    Dim bounds As ACLTargetBounds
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

Private Function CombinedTargetBounds(ByRef targets() As ACLTargetBounds, ByVal count As Long) As ACLTargetBounds
    Dim bounds As ACLTargetBounds, i As Long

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

Private Sub ReverseVerticalPaths(ByRef segments() As ACLCutSegment, ByVal count As Long)
    Dim first As Long, last As Long, i As Long

    For i = 1 To count
        ACLHiDiePlanner.ACLReversePathDirection segments(i)
    Next i

    first = 1
    Do While first <= count
        last = ACLHiDiePlanner.ACLLastPathOnAxis(segments, first, count)
        ReversePathOrder segments, first, last
        first = last + 1
    Loop
End Sub

Private Sub ReversePathOrder(ByRef segments() As ACLCutSegment, ByVal first As Long, ByVal last As Long)
    Dim savedSegment As ACLCutSegment

    Do While first < last
        savedSegment = segments(first)
        segments(first) = segments(last)
        segments(last) = savedSegment
        first = first + 1
        last = last - 1
    Loop
End Sub

Private Sub ReadBoundingBoxEdges(ByVal selectedShapes As ShapeRange, _
                                 ByVal targetRoots As ShapeRange, ByRef targets() As ACLTargetBounds, ByRef targetCount As Long, _
                                 ByRef horizontal() As ACLCutSegment, ByRef vertical() As ACLCutSegment)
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

Private Sub CollectTargetBounds(ByVal sourceShape As Shape, ByRef targets() As ACLTargetBounds, ByRef targetCount As Long)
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

Private Function PlanCutSegments(ByRef segments() As ACLCutSegment, ByRef targets() As ACLTargetBounds, _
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

Private Sub ExtendCutSegment(ByRef segment As ACLCutSegment, ByRef targets() As ACLTargetBounds, _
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

Private Sub SetSegment(ByRef segment As ACLCutSegment, ByVal axis As Double, _
                       ByVal startAt As Double, ByVal endAt As Double)
    segment.Axis = axis
    segment.StartAt = startAt
    segment.EndAt = endAt
    segment.StartClipped = False
    segment.EndClipped = False
End Sub

Private Function MergeSegments(ByRef segments() As ACLCutSegment, ByVal count As Long, _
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

Private Sub SortSegments(ByRef segments() As ACLCutSegment, ByVal first As Long, _
                         ByVal last As Long, ByVal byAxis As Boolean)
    Dim gap As Long, i As Long, j As Long
    Dim segment As ACLCutSegment, sortValue As Double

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

Private Function SegmentSortValue(ByRef segment As ACLCutSegment, ByVal byAxis As Boolean) As Double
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
