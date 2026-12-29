Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading

''' <summary>A rectangle in host drawing units.</summary>
Public Structure ChartLabelBounds
    Public Sub New(x As Double, y As Double, width As Double, height As Double)
        ChartSnapshot.Require(ChartVectorGeometry.IsFinite(x + width) AndAlso ChartVectorGeometry.IsFinite(y + height) AndAlso
            width > 0 AndAlso height > 0, "chart.invalid-label-bounds", NameOf(ChartLabelBounds))
        Me.X = x
        Me.Y = y
        Me.Width = width
        Me.Height = height
    End Sub

    Public ReadOnly Property X As Double
    Public ReadOnly Property Y As Double
    Public ReadOnly Property Width As Double
    Public ReadOnly Property Height As Double

    Public ReadOnly Property Right As Double
        Get
            Return X + Width
        End Get
    End Property

    Public ReadOnly Property Bottom As Double
        Get
            Return Y + Height
        End Get
    End Property

    Friend Function Intersects(other As ChartLabelBounds, gapX As Double, gapY As Double) As Boolean
        Return X < other.Right + gapX AndAlso other.X < Right + gapX AndAlso
            Y < other.Bottom + gapY AndAlso other.Y < Bottom + gapY
    End Function

    Friend Function Contains(point As ChartVectorPoint, Optional padding As Double = 0) As Boolean
        Return point.X >= X - padding AndAlso point.X <= Right + padding AndAlso
            point.Y >= Y - padding AndAlso point.Y <= Bottom + padding
    End Function
End Structure

Public Enum ChartLabelPosition
    Callout = 0
    AlignedStart = 1
End Enum

Public NotInheritable Class ChartLabelRequest
    Public Sub New(id As String, anchor As ChartVectorPoint, width As Double, height As Double,
                   allowed As ChartLabelBounds, position As ChartLabelPosition)
        If String.IsNullOrEmpty(id) Then Throw New ArgumentException(NameOf(id))
        ChartSnapshot.Known(position, NameOf(position))
        ChartSnapshot.Require(anchor.IsFinite, "chart.invalid-label-bounds", id)
        Me.Id = id
        Me.Anchor = anchor
        Me.Size = New ChartLabelBounds(0, 0, width, height)
        Me.Allowed = allowed
        Me.Position = position
    End Sub

    Public ReadOnly Property Id As String
    Public ReadOnly Property Anchor As ChartVectorPoint
    Public ReadOnly Property Allowed As ChartLabelBounds
    Public ReadOnly Property Position As ChartLabelPosition
    Friend ReadOnly Property Size As ChartLabelBounds
End Class

Public NotInheritable Class ChartPlacedLabel
    Friend Sub New(request As ChartLabelRequest, bounds As ChartLabelBounds)
        Id = request.Id
        Me.Bounds = bounds
        If request.Position = ChartLabelPosition.Callout Then
            Dim anchor = request.Anchor
            Dim attachment As New ChartVectorPoint(Limit(anchor.X, bounds.X, bounds.Right),
                                                   Limit(anchor.Y, bounds.Y, bounds.Bottom))
            Leader = New ChartVectorConnector(anchor, attachment)
        End If
    End Sub

    Friend Sub New(request As ChartLabelRequest, bounds As ChartLabelBounds, leader As ChartVectorConnector)
        Id = request.Id
        Me.Bounds = bounds
        Me.Leader = leader
    End Sub

    Public ReadOnly Property Id As String
    Public ReadOnly Property Bounds As ChartLabelBounds
    Public ReadOnly Property Leader As ChartVectorConnector?

    Friend Shared Function Limit(value As Double, minimum As Double, maximum As Double) As Double
        Return Math.Max(minimum, Math.Min(value, maximum))
    End Function
End Class

''' <summary>Deterministic bounded layout in semantic order. Nothing means at least one required
''' label cannot fit. Callout anchors are reserved together, including coincident points.</summary>
Public NotInheritable Class ChartLabelPlacement
    Public Const MaximumLabels As Integer = 128
    Private Const Margin As Integer = 2
    Private Const RowStep As Integer = 17
    Private Const RowCount As Integer = 5

    Private Sub New()
    End Sub

    Public Shared Function Place(requests As IReadOnlyList(Of ChartLabelRequest),
                                 Optional reserved As IReadOnlyList(Of ChartLabelBounds) = Nothing,
                                 Optional cancellation As CancellationToken = Nothing) As IReadOnlyList(Of ChartPlacedLabel)
        cancellation.ThrowIfCancellationRequested()
        If requests.Count > MaximumLabels OrElse (reserved IsNot Nothing AndAlso reserved.Count > MaximumLabels) Then Return Nothing
        Dim placed As New List(Of ChartPlacedLabel)(requests.Count)
        Dim ids As New HashSet(Of String)(StringComparer.Ordinal)
        Dim anchors As New List(Of ChartVectorPoint)()
        For Each request In requests
            ChartSnapshot.Require(ids.Add(request.Id), "chart.duplicate-id", request.Id)
            If request.Position = ChartLabelPosition.Callout Then anchors.Add(request.Anchor)
        Next
        For Each request In requests
            cancellation.ThrowIfCancellationRequested()
            Dim found = False
            For Each candidate In Candidates(request)
                cancellation.ThrowIfCancellationRequested()
                Dim label As New ChartPlacedLabel(request, candidate)
                If Blocked(label, placed, anchors, reserved) Then Continue For
                placed.Add(label)
                found = True
                Exit For
            Next
            If Not found Then Return Nothing
        Next
        Return placed.AsReadOnly()
    End Function


    ''' <summary>Places labels around clipped scientific marks and routes identifiable connectors.
    ''' Marks have a separate work budget from the label list.</summary>
    Public Shared Function PlaceProtected(requests As IReadOnlyList(Of ChartLabelRequest),
                                           marks As IReadOnlyList(Of ChartLabelStroke), clip As ChartLabelBounds,
                                           Optional cancellation As CancellationToken = Nothing) As IReadOnlyList(Of ChartPlacedLabel)
        cancellation.ThrowIfCancellationRequested()
        If requests.Count > MaximumLabels OrElse marks.Count > 32768 Then Return Nothing
        Dim budget As New MarkSearch(marks, clip, cancellation)
        Dim anchors As New List(Of ChartVectorPoint)()
        Dim ids As New HashSet(Of String)(StringComparer.Ordinal)
        For Each request In requests
            ChartSnapshot.Require(ids.Add(request.Id), "chart.duplicate-id", request.Id)
            If request.Position = ChartLabelPosition.Callout Then anchors.Add(request.Anchor)
        Next

        ' Semantics determine display order. A second attempt can reserve the largest panels first.
        Dim natural = Enumerable.Range(0, requests.Count).ToArray()
        Dim largestFirst = natural.OrderBy(Function(i) requests(i).Position).
            ThenByDescending(Function(i) requests(i).Size.Width * requests(i).Size.Height).ToArray()
        For Each order In {natural, largestFirst}
            Dim placed As New List(Of ChartPlacedLabel)(requests.Count)
            Dim result(requests.Count - 1) As ChartPlacedLabel
            For Each index In order
                cancellation.ThrowIfCancellationRequested()
                Dim request = requests(index)
                Dim nextLabel = FindProtected(request, placed, anchors, budget)
                If nextLabel Is Nothing Then Exit For
                result(index) = nextLabel
                placed.Add(nextLabel)
            Next
            If placed.Count = requests.Count Then Return Array.AsReadOnly(result)
            If budget.Exhausted OrElse natural.SequenceEqual(largestFirst) Then Exit For
        Next
        Return Nothing
    End Function

    ''' <summary>Places optional point labels in semantic order with a fixed set of nearby
    ''' positions. All marks remain protected, including marks whose labels were omitted.</summary>
    Public Shared Function PlaceOptionalPoints(requests As IReadOnlyList(Of ChartLabelRequest),
                                                marks As IReadOnlyList(Of ChartLabelStroke), clip As ChartLabelBounds,
                                                Optional cancellation As CancellationToken = Nothing) As IReadOnlyList(Of ChartPlacedLabel)
        cancellation.ThrowIfCancellationRequested()
        If requests.Count > MaximumLabels OrElse marks.Count > 32768 Then Return Array.Empty(Of ChartPlacedLabel)()
        Dim search As New MarkSearch(marks, clip, cancellation)
        Dim placed As New List(Of ChartPlacedLabel)(requests.Count)
        Dim ids As New HashSet(Of String)(StringComparer.Ordinal)
        For Each request In requests
            cancellation.ThrowIfCancellationRequested()
            If search.Exhausted Then Exit For
            If request.Position <> ChartLabelPosition.Callout Then Throw New ArgumentException(NameOf(requests))
            ChartSnapshot.Require(ids.Add(request.Id), "chart.duplicate-id", request.Id)
            For Each bounds In Candidates(request)
                cancellation.ThrowIfCancellationRequested()
                If search.Exhausted Then Exit For
                Dim candidate As New ChartPlacedLabel(request, bounds)
                Dim leader = candidate.Leader.Value
                If bounds.Contains(request.Anchor, Margin) OrElse placed.Any(
                    Function(label) bounds.Intersects(label.Bounds, 4, 3) OrElse Crosses(label.Leader, bounds) OrElse
                        Crosses(leader, label.Bounds) OrElse Ambiguous(leader, label.Leader.Value)) Then Continue For
                If search.Covers(bounds) OrElse Not search.AllowsPointLeader(leader) Then Continue For
                placed.Add(candidate)
                Exit For
            Next
        Next
        Return placed.AsReadOnly()
    End Function

    Private Shared Function FindProtected(request As ChartLabelRequest, placed As List(Of ChartPlacedLabel),
                                         anchors As List(Of ChartVectorPoint), budget As MarkSearch) As ChartPlacedLabel
        If request.Position = ChartLabelPosition.AlignedStart Then
            For Each bounds In Candidates(request)
                Dim label As New ChartPlacedLabel(request, bounds)
                If Not Blocked(label, placed, anchors, Nothing) Then Return label
            Next
            Return Nothing
        End If
        Dim anchor = request.Anchor
        Dim best As ChartPlacedLabel = Nothing
        Dim bestCost = Double.PositiveInfinity
        For Each possibility In ProtectedCandidates(request).
            Select(Function(bounds) (Bounds:=bounds, Distance:=DistanceTo(anchor, bounds))).
            OrderBy(Function(item) item.Distance)
            budget.Cancellation.ThrowIfCancellationRequested()
            If possibility.Distance >= bestCost OrElse budget.Exhausted Then Exit For
            Dim bounds = possibility.Bounds
            If placed.Any(Function(label) bounds.Intersects(label.Bounds, 4, 3) OrElse Crosses(label.Leader, bounds)) OrElse
                anchors.Any(Function(p) bounds.Contains(p, Margin)) OrElse budget.Covers(bounds) Then Continue For

            Dim midX = bounds.X + bounds.Width / 2, midY = bounds.Y + bounds.Height / 2
            Dim attachX = ChartPlacedLabel.Limit(anchor.X, bounds.X, bounds.Right)
            Dim attachY = ChartPlacedLabel.Limit(anchor.Y, bounds.Y, bounds.Bottom)
            Dim ends = {New ChartVectorPoint(attachX, attachY),
                        New ChartVectorPoint(bounds.X, midY), New ChartVectorPoint(bounds.Right, midY),
                        New ChartVectorPoint(midX, bounds.Y), New ChartVectorPoint(midX, bounds.Bottom),
                        New ChartVectorPoint(bounds.X, bounds.Y), New ChartVectorPoint(bounds.Right, bounds.Y),
                        New ChartVectorPoint(bounds.X, bounds.Bottom), New ChartVectorPoint(bounds.Right, bounds.Bottom)}
            For Each finish In ends
                Dim dx = Math.Abs(finish.X - anchor.X), dy = Math.Abs(finish.Y - anchor.Y)
                If Math.Min(dx, dy) < Math.Max(6, Math.Max(dx, dy) * 0.16) Then Continue For
                Dim length = Math.Sqrt(dx * dx + dy * dy)
                If length >= bestCost OrElse length > 320 Then Continue For
                Dim leader As New ChartVectorConnector(anchor, finish)
                If placed.Any(Function(label) Crosses(leader, label.Bounds) OrElse
                    (label.Leader.HasValue AndAlso Ambiguous(leader, label.Leader.Value))) Then Continue For
                Dim crossings = budget.CrossingCost(leader)
                Dim cost = length + 18 * crossings
                If cost >= bestCost Then Continue For
                best = New ChartPlacedLabel(request, bounds, leader)
                bestCost = cost
            Next
        Next
        Return best
    End Function

    Private Shared Iterator Function ProtectedCandidates(request As ChartLabelRequest) As IEnumerable(Of ChartLabelBounds)
        Dim region = request.Allowed, size = request.Size, anchor = request.Anchor
        If Not region.Contains(anchor) OrElse size.Width > region.Width - 2 * Margin OrElse
            size.Height > region.Height - 2 * Margin Then Return
        Dim right = region.Right - size.Width - Margin, bottom = region.Bottom - size.Height - Margin
        Dim left = region.X + Margin, top = region.Y + Margin
        Dim xs = CandidateAxis(left, right, 24, {anchor.X + 8, anchor.X - size.Width - 8, anchor.X - size.Width / 2})
        Dim ys = CandidateAxis(top, bottom, 17, {anchor.Y + 8, anchor.Y - size.Height - 8, anchor.Y - size.Height / 2})
        For Each y In ys
            For Each x In xs
                Yield New ChartLabelBounds(x, y, size.Width, size.Height)
            Next
        Next
    End Function

    Private Shared Function CandidateAxis(low As Double, high As Double, stepSize As Double,
                                          focus As Double()) As IEnumerable(Of Double)
        ' Cap samples even if another host chooses a very large drawing coordinate system.
        Dim count = CInt(Math.Min(32, Math.Ceiling((high - low) / stepSize)))
        Return focus.Select(Function(value) ChartPlacedLabel.Limit(value, low, high)).
            Concat(Enumerable.Range(0, count + 1).Select(
                Function(i) If(count = 0, low, low + (high - low) * (i / CDbl(count))))).Distinct()
    End Function

    Private Shared Function DistanceTo(anchor As ChartVectorPoint, bounds As ChartLabelBounds) As Double
        Dim x = anchor.X - ChartPlacedLabel.Limit(anchor.X, bounds.X, bounds.Right)
        Dim y = anchor.Y - ChartPlacedLabel.Limit(anchor.Y, bounds.Y, bounds.Bottom)
        Return Math.Sqrt(x * x + y * y)
    End Function

    Private Shared Function Ambiguous(first As ChartVectorConnector, second As ChartVectorConnector) As Boolean
        Dim mark As New ChartLabelStroke(second.Start, second.Finish, 0)
        Return ParallelOverlap(first, mark) OrElse TransverseCrossing(first, mark, 0.001)
    End Function

    ' A near-parallel mark within the leader's narrow corridor may be mistaken for part of it.
    ' Ignore the first few units where the leader must meet the statistical point.
    Private Shared Function ParallelOverlap(leader As ChartVectorConnector, mark As ChartLabelStroke) As Boolean
        Dim x = leader.Finish.X - leader.Start.X, y = leader.Finish.Y - leader.Start.Y
        Dim length = Math.Sqrt(x * x + y * y)
        Dim ux = x / length, uy = y / length
        Dim ax = mark.Start.X - leader.Start.X, ay = mark.Start.Y - leader.Start.Y
        Dim bx = mark.Finish.X - leader.Start.X, by = mark.Finish.Y - leader.Start.Y
        Dim alongA = ax * ux + ay * uy, alongB = bx * ux + by * uy
        Dim sideA = ax * uy - ay * ux, sideB = bx * uy - by * ux
        If Math.Abs(sideB - sideA) > 0.2 * Math.Abs(alongB - alongA) Then Return False
        Dim lo = 0.0, hi = 1.0
        Dim radius = mark.Radius + 1.25
        If Not ChartLabelStroke.ClipInterval(sideA, sideB, -radius, radius, lo, hi) Then Return False
        Dim u = alongA + (alongB - alongA) * lo, v = alongA + (alongB - alongA) * hi
        Return Math.Min(length, Math.Max(u, v)) - Math.Max(6, Math.Min(u, v)) > 6
    End Function

    Private Shared Function TransverseCrossing(leader As ChartVectorConnector, mark As ChartLabelStroke,
                                                minimumParameter As Double) As Boolean
        Dim x = leader.Finish.X - leader.Start.X, y = leader.Finish.Y - leader.Start.Y
        Dim s = mark.Finish.X - mark.Start.X, t = mark.Finish.Y - mark.Start.Y
        Dim determinant = x * t - y * s
        If Math.Abs(determinant) < 0.000001 Then Return False
        Dim dx = mark.Start.X - leader.Start.X, dy = mark.Start.Y - leader.Start.Y
        Dim leaderParameter = (dx * t - dy * s) / determinant
        Dim markParameter = (dx * y - dy * x) / determinant
        Return leaderParameter > minimumParameter AndAlso leaderParameter < 1 AndAlso markParameter >= 0 AndAlso markParameter <= 1
    End Function

    Private NotInheritable Class MarkSearch
        Private ReadOnly visible As New List(Of ChartLabelStroke)()
        Private remaining As Integer = 2500000
        Friend ReadOnly Property Cancellation As CancellationToken

        Friend Sub New(marks As IReadOnlyList(Of ChartLabelStroke), clip As ChartLabelBounds, cancellation As CancellationToken)
            Me.Cancellation = cancellation
            For Each mark In marks
                cancellation.ThrowIfCancellationRequested()
                Dim part = mark.Clip(clip)
                If part.HasValue Then visible.Add(part.Value)
            Next
        End Sub

        Friend ReadOnly Property Exhausted As Boolean
            Get
                Return remaining <= 0
            End Get
        End Property

        Private Function CheckBudget() As Boolean
            remaining -= 1
            If (remaining And 63) = 0 Then Cancellation.ThrowIfCancellationRequested()
            Return remaining > 0
        End Function

        Friend Function Covers(bounds As ChartLabelBounds) As Boolean
            For Each mark In visible
                If Not CheckBudget() OrElse mark.Intersects(bounds, 2) Then Return True
            Next
            Return False
        End Function

        Friend Function CrossingCost(leader As ChartVectorConnector) As Double
            Dim crossings = 0
            For Each mark In visible
                If Not CheckBudget() OrElse ParallelOverlap(leader, mark) Then Return Double.PositiveInfinity
                If TransverseCrossing(leader, mark, 0.02) Then crossings += 1
            Next
            Return crossings
        End Function

        Friend Function AllowsPointLeader(leader As ChartVectorConnector) As Boolean
            For Each mark In visible
                If Not CheckBudget() OrElse ParallelOverlap(leader, mark) Then Return False
                If mark.Start.X <> mark.Finish.X OrElse mark.Start.Y <> mark.Finish.Y Then Continue For
                Dim radius = mark.Radius + 1
                Dim start = leader.Start
                If Math.Abs(mark.Start.X - start.X) <= radius AndAlso Math.Abs(mark.Start.Y - start.Y) <= radius Then Continue For
                If Crosses(leader, New ChartLabelBounds(mark.Start.X - radius, mark.Start.Y - radius, 2 * radius, 2 * radius)) Then Return False
            Next
            Return True
        End Function
    End Class


    Private Shared Iterator Function Candidates(request As ChartLabelRequest) As IEnumerable(Of ChartLabelBounds)
        Dim region = request.Allowed, size = request.Size, anchor = request.Anchor
        If Not region.Contains(anchor) Then Return
        If request.Position = ChartLabelPosition.AlignedStart Then
            If region.Contains(New ChartVectorPoint(anchor.X + size.Width, anchor.Y + size.Height)) Then
                Yield New ChartLabelBounds(anchor.X, anchor.Y, size.Width, size.Height)
            End If
            Return
        End If
        If size.Width > region.Width - 2 * Margin OrElse size.Height > region.Height - 2 * Margin Then Return
        Dim left = ChartPlacedLabel.Limit(anchor.X - size.Width - 8, region.X + Margin, region.Right - size.Width - Margin)
        Dim right = ChartPlacedLabel.Limit(anchor.X + 8, region.X + Margin, region.Right - size.Width - Margin)
        Dim sides = If(anchor.X <= region.X + region.Width / 2, {right, left}, {left, right})
        For row = 0 To RowCount - 1
            Dim offset = RowStep * row
            For Each y In {anchor.Y - 6 - size.Height - offset, anchor.Y + 6 + offset}
                Dim top = ChartPlacedLabel.Limit(y, region.Y + Margin, region.Bottom - size.Height - Margin)
                For Each x In sides
                    Yield New ChartLabelBounds(x, top, size.Width, size.Height)
                Next
            Next
        Next
    End Function

    Private Shared Function Blocked(candidate As ChartPlacedLabel, placed As List(Of ChartPlacedLabel),
                                    anchors As List(Of ChartVectorPoint), reserved As IReadOnlyList(Of ChartLabelBounds)) As Boolean
        For Each label In placed
            If candidate.Bounds.Intersects(label.Bounds, 4, 3) OrElse Crosses(candidate.Leader, label.Bounds) OrElse
                Crosses(label.Leader, candidate.Bounds) Then Return True
        Next
        For Each anchor In anchors
            If candidate.Bounds.Contains(anchor, Margin) Then Return True
        Next
        If reserved IsNot Nothing Then
            For Each region In reserved
                If candidate.Bounds.Intersects(region, 0, 0) OrElse Crosses(candidate.Leader, region) Then Return True
            Next
        End If
        Return False
    End Function

    Private Shared Function Crosses(leader As ChartVectorConnector?, bounds As ChartLabelBounds) As Boolean
        If Not leader.HasValue Then Return False
        Dim line = leader.Value
        Dim start = line.Start, finish = line.Finish
        Dim lower = 0.0, upper = 1.0
        Return ChartLabelStroke.ClipInterval(start.X, finish.X, bounds.X, bounds.Right, lower, upper) AndAlso
            ChartLabelStroke.ClipInterval(start.Y, finish.Y, bounds.Y, bounds.Bottom, lower, upper)
    End Function

End Class
