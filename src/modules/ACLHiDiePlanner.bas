Option Explicit

Private Const HI_DIE_PATH_FRACTION As Double = 0.5

Public Type ACLCutSegment
    Axis As Double
    StartAt As Double
    EndAt As Double
    StartClipped As Boolean
    EndClipped As Boolean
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

Public Sub ArrangeHiDiePaths(ByRef horizontal() As ACLCutSegment, ByVal horizontalCount As Long, _
                              ByRef vertical() As ACLCutSegment, ByVal verticalCount As Long, _
                              ByVal width As Double, ByVal height As Double, _
                              ByVal offset As Double, ByVal tolerance As Double)
    Dim halfWidth As Double, halfHeight As Double
    Dim candidateH() As ACLCutSegment, candidateV() As ACLCutSegment
    Dim bestH() As ACLCutSegment, bestV() As ACLCutSegment
    Dim horizontalChoice As Long, verticalChoice As Long, sideChoice As Long, i As Long
    Dim preferredRight As Boolean, fromRight As Boolean
    Dim horizontalTravel As Double, entryTravel As Double, preferredEntryTravel As Double
    Dim candidateTravel As Double, bestTravel As Double
    Dim endAllowance As Double, horizontalAllowance As Double, linkHorizontalEnds As Boolean

    halfWidth = width * HI_DIE_PATH_FRACTION
    halfHeight = height * HI_DIE_PATH_FRACTION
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

Private Sub CopyHiDiePaths(ByRef source() As ACLCutSegment, ByVal count As Long, ByRef destination() As ACLCutSegment)
    Dim i As Long

    ReDim destination(1 To count)
    For i = 1 To count
        destination(i) = source(i)
    Next i
End Sub

Private Function HiDieSweepTravel(ByRef segments() As ACLCutSegment, ByVal count As Long) As Double
    Dim i As Long, distance As Double

    For i = 2 To count
        distance = distance + HiDiePathTravel(segments(i - 1), segments(i))
    Next i
    HiDieSweepTravel = distance
End Function

Private Function HiDiePathTravel(ByRef previous As ACLCutSegment, ByRef following As ACLCutSegment) As Double
    HiDiePathTravel = HiDieJump(following.Axis - previous.Axis, following.StartAt - previous.EndAt)
End Function

Private Function HiDieJump(ByVal dx As Double, ByVal dy As Double) As Double
    HiDieJump = Sqr(dx * dx + dy * dy)
End Function

Private Sub MoveHiDieShortPaths(ByRef ordered() As ACLCutSegment, ByVal count As Long, _
                                ByVal halfSpan As Double, ByVal halfAcross As Double, ByVal tolerance As Double)
    Dim i As Long, shortPath As ACLCutSegment, first As ACLCutSegment, second As ACLCutSegment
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

Private Sub OrderHiDieSweep(ByRef segments() As ACLCutSegment, ByVal count As Long, _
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
    Dim ordered() As ACLCutSegment, written As Long, i As Long

    ReDim axes(1 To count)
    ReDim attachments(1 To count)
    ReDim ordered(1 To count)
    first = 1
    Do While first <= count
        last = ACLLastPathOnAxis(segments, first, count)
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

Private Sub AttachHiDieSplitEnds(ByRef segments() As ACLCutSegment, ByRef axes() As CutAxis, _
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

Private Function MatchesHiDieRunEnd(ByRef candidate As ACLCutSegment, ByRef host As ACLCutSegment, _
                                     ByRef attachment As HiDieAttachment, ByVal firstAxis As Boolean, _
                                     ByVal forward As Boolean, ByVal allowance As Double, ByVal tolerance As Double, _
                                     ByVal lowEnd As Boolean) As Boolean
    Dim atStart As Boolean

    If MatchHiDieEnd(candidate, host, attachment, firstAxis, forward, allowance, tolerance, False, atStart) Then
        MatchesHiDieRunEnd = (atStart = lowEnd)
    End If
End Function

Private Function IsLongHiDieRun(ByRef segments() As ACLCutSegment, ByRef axis As CutAxis, _
                                 ByVal halfSpan As Double, ByVal tolerance As Double) As Boolean
    Dim i As Long, cutLength As Double

    For i = axis.FirstPath To axis.LastPath - 1
        If Not IsCloseHiDieGap(segments, i, halfSpan, tolerance) Then Exit Function
        cutLength = cutLength + segments(i).EndAt - segments(i).StartAt
    Next i
    cutLength = cutLength + segments(axis.LastPath).EndAt - segments(axis.LastPath).StartAt
    IsLongHiDieRun = (cutLength > halfSpan + tolerance)
End Function

Private Sub AttachHiDiePerimeterGap(ByRef segments() As ACLCutSegment, ByRef perimeter As CutAxis, _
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

Private Sub AttachHiDieBridge(ByRef segments() As ACLCutSegment, ByRef axes() As CutAxis, _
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

Private Sub AttachHiDieEnds(ByRef segments() As ACLCutSegment, ByRef axes() As CutAxis, _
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

Private Function IsLongHiDieAxis(ByRef segments() As ACLCutSegment, ByRef axis As CutAxis, _
                                  ByVal halfSpan As Double, ByVal tolerance As Double) As Boolean
    If axis.FirstPath <> axis.LastPath Then Exit Function
    With segments(axis.FirstPath)
        IsLongHiDieAxis = (.EndAt - .StartAt > halfSpan + tolerance)
    End With
End Function

Private Function MatchHiDieEnd(ByRef candidate As ACLCutSegment, ByRef host As ACLCutSegment, _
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

Private Function IsCloseHiDieGap(ByRef segments() As ACLCutSegment, ByVal earlierIndex As Long, _
                                 ByVal halfSpan As Double, ByVal tolerance As Double) As Boolean
    IsCloseHiDieGap = (segments(earlierIndex + 1).StartAt - segments(earlierIndex).EndAt < halfSpan - tolerance)
End Function

Private Sub OrderHiDieAxis(ByRef segments() As ACLCutSegment, ByVal first As Long, ByVal last As Long, _
                            ByRef attachments() As HiDieAttachment, ByVal halfSpan As Double, ByVal tolerance As Double, _
                            ByRef forward As Boolean, ByRef ordered() As ACLCutSegment, ByRef written As Long)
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

Private Sub AppendHiDiePath(ByRef segments() As ACLCutSegment, ByRef attachments() As HiDieAttachment, _
                            ByVal pathIndex As Long, ByVal forward As Boolean, _
                            ByRef ordered() As ACLCutSegment, ByRef written As Long, ByRef cutLength As Double)
    If pathIndex < 1 Or pathIndex > UBound(attachments) Then
        Err.Raise vbObjectError + 5611, , "Rencana HiDie mengacu ke segmen yang tidak tersedia."
    End If
    If attachments(pathIndex).WasEmitted Then
        Err.Raise vbObjectError + 5612, , "Rencana HiDie memasukkan segmen yang sama lebih dari sekali."
    End If

    attachments(pathIndex).WasEmitted = True
    written = written + 1
    ordered(written) = segments(pathIndex)
    If Not forward Then ACLReversePathDirection ordered(written)
    With segments(pathIndex)
        cutLength = cutLength + (.EndAt - .StartAt)
    End With
End Sub

Public Function ACLLastPathOnAxis(ByRef segments() As ACLCutSegment, ByVal first As Long, ByVal count As Long) As Long
    Dim last As Long

    ' The planner gives all segments of a column the same axis.
    last = first
    Do While last < count
        If segments(last + 1).Axis <> segments(first).Axis Then Exit Do
        last = last + 1
    Loop
    ACLLastPathOnAxis = last
End Function

Public Sub ACLReversePathDirection(ByRef segment As ACLCutSegment)
    Dim startAt As Double

    startAt = segment.StartAt
    segment.StartAt = segment.EndAt
    segment.EndAt = startAt
End Sub
