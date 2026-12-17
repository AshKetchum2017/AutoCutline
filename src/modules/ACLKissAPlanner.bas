Option Explicit

Public Type ACLTargetBounds
    ShapeId As Long
    LeftX As Double
    RightX As Double
    TopY As Double
    BottomY As Double
End Type

Public Type ACLPathPoint
    X As Double
    Y As Double
End Type

Public Sub ACLPlanKissAGrid(ByRef targets() As ACLTargetBounds, ByVal targetCount As Long, _
                           ByRef bounds As ACLTargetBounds, ByVal offset As Double, ByVal tolerance As Double, _
                           ByRef horizontalPath() As ACLPathPoint, ByRef verticalPath() As ACLPathPoint)
    Dim rows As Long, columns As Long
    Dim leftX As Double, rightX As Double, topY As Double, bottomY As Double
    Dim x As Double, y As Double, i As Long, nodeIndex As Long
    Dim column As Long, columnStep As Long, startAtTop As Boolean, horizontalNodes As Long

    If Not TryReadRegularGrid(targets, targetCount, bounds, tolerance, rows, columns) Then
        Err.Raise vbObjectError + 5621, , _
                  "Join Line memerlukan grid penuh dengan ukuran petak seragam dan tanpa gutter. " & _
                  "Matikan Join Line untuk memproses susunan ini."
    End If

    leftX = bounds.LeftX - offset
    rightX = bounds.RightX + offset
    bottomY = bounds.BottomY - offset
    topY = bounds.TopY + offset

    nodeIndex = 1
    horizontalNodes = (rows + 1) * 2
    If offset > 0# Then horizontalNodes = horizontalNodes + 2
    ReDim horizontalPath(1 To horizontalNodes)
    For i = 0 To rows
        y = GridCoordinate(bounds.BottomY, bounds.TopY, i, rows)
        If i Mod 2 = 0 Then
            PutPoint horizontalPath(nodeIndex), rightX, y
            PutPoint horizontalPath(nodeIndex + 1), leftX, y
        Else
            PutPoint horizontalPath(nodeIndex), leftX, y
            PutPoint horizontalPath(nodeIndex + 1), rightX, y
        End If
        nodeIndex = nodeIndex + 2
    Next i

    ' Start the vertical sweep on the side reached by the final horizontal stroke.
    columnStep = 1
    If rows Mod 2 <> 0 Then
        column = columns
        columnStep = -1
    End If
    If offset > 0# Then
        PutPoint horizontalPath(nodeIndex), horizontalPath(nodeIndex - 1).X, topY
        PutPoint horizontalPath(nodeIndex + 1), GridCoordinate(bounds.LeftX, bounds.RightX, column, columns), topY
    End If

    ReDim verticalPath(1 To (columns + 1) * 2)
    nodeIndex = 1
    startAtTop = True
    For i = 0 To columns
        x = GridCoordinate(bounds.LeftX, bounds.RightX, column, columns)
        If startAtTop Then
            PutPoint verticalPath(nodeIndex), x, topY
            PutPoint verticalPath(nodeIndex + 1), x, bottomY
        Else
            PutPoint verticalPath(nodeIndex), x, bottomY
            PutPoint verticalPath(nodeIndex + 1), x, topY
        End If
        nodeIndex = nodeIndex + 2
        column = column + columnStep
        startAtTop = Not startAtTop
    Next i
End Sub

Private Function TryReadRegularGrid(ByRef targets() As ACLTargetBounds, ByVal count As Long, _
                                    ByRef bounds As ACLTargetBounds, ByVal tolerance As Double, _
                                    ByRef rows As Long, ByRef columns As Long) As Boolean
    Dim tileWidth As Double, tileHeight As Double, width As Double, height As Double
    Dim row As Long, column As Long, i As Long
    Dim occupied() As Long

    tileWidth = targets(1).RightX - targets(1).LeftX
    tileHeight = targets(1).TopY - targets(1).BottomY
    If tileWidth <= tolerance Or tileHeight <= tolerance Then Exit Function
    width = bounds.RightX - bounds.LeftX
    height = bounds.TopY - bounds.BottomY
    If width / tileWidth > count + 0.5 Or height / tileHeight > count + 0.5 Then Exit Function
    columns = CLng(width / tileWidth)
    rows = CLng(height / tileHeight)
    If columns < 1 Or rows < 1 Then Exit Function
    If CDbl(rows) * columns <> count Then Exit Function

    ReDim occupied(0 To columns - 1, 0 To rows - 1)
    For i = 1 To count
        With targets(i)
            If Abs(.RightX - .LeftX - tileWidth) > tolerance Or _
               Abs(.TopY - .BottomY - tileHeight) > tolerance Then Exit Function
            column = CLng((.LeftX - bounds.LeftX) / (width / columns))
            row = CLng((.BottomY - bounds.BottomY) / (height / rows))
            If column < 0 Or column >= columns Or row < 0 Or row >= rows Then Exit Function
            If occupied(column, row) <> 0 Then Exit Function
            If Abs(.LeftX - GridCoordinate(bounds.LeftX, bounds.RightX, column, columns)) > tolerance Or _
               Abs(.RightX - GridCoordinate(bounds.LeftX, bounds.RightX, column + 1, columns)) > tolerance Or _
               Abs(.BottomY - GridCoordinate(bounds.BottomY, bounds.TopY, row, rows)) > tolerance Or _
               Abs(.TopY - GridCoordinate(bounds.BottomY, bounds.TopY, row + 1, rows)) > tolerance Then Exit Function
            occupied(column, row) = i
        End With
    Next i

    ' Check adjacent bbox edges directly so opposite rounding errors cannot hide a real gutter.
    For row = 0 To rows - 1
        For column = 0 To columns - 1
            i = occupied(column, row)
            If column > 0 Then
                If Abs(targets(i).LeftX - targets(occupied(column - 1, row)).RightX) > tolerance Then Exit Function
            End If
            If row > 0 Then
                If Abs(targets(i).BottomY - targets(occupied(column, row - 1)).TopY) > tolerance Then Exit Function
            End If
        Next column
    Next row

    TryReadRegularGrid = True
End Function

Private Function GridCoordinate(ByVal first As Double, ByVal last As Double, _
                                ByVal index As Long, ByVal count As Long) As Double
    If index = count Then
        GridCoordinate = last
    Else
        GridCoordinate = first + (last - first) * (CDbl(index) / count)
    End If
End Function

Private Sub PutPoint(ByRef point As ACLPathPoint, ByVal x As Double, ByVal y As Double)
    point.X = x
    point.Y = y
End Sub
