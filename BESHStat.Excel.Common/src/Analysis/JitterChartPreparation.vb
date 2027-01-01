Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

Namespace ChartPreparation
    Public NotInheritable Class JitterWorksheetPoint
        Friend Sub New(source As String, sourceRow As Integer, sourceColumn As Integer, value As Double, offset As Double,
                       center As Integer, horizontal As Boolean)
            Me.Source = source
            Me.SourceRow = sourceRow
            Me.SourceColumn = sourceColumn
            Me.Value = value
            Me.Offset = offset
            X = If(horizontal, value, center + offset)
            Y = If(horizontal, center + offset, value)
        End Sub

        Public ReadOnly Property Source As String
        Public ReadOnly Property SourceRow As Integer
        Public ReadOnly Property SourceColumn As Integer
        Public ReadOnly Property Value As Double
        Public ReadOnly Property Offset As Double
        Public ReadOnly Property X As Double
        Public ReadOnly Property Y As Double
    End Class

    Public NotInheritable Class JitterWorksheetGroup
        Friend Sub New(center As Integer, caption As String, firstPointRow As Integer, points As JitterWorksheetPoint())
            Me.Center = center
            Me.Caption = caption
            Me.FirstPointRow = firstPointRow
            Me.Points = Array.AsReadOnly(points)
        End Sub

        Public ReadOnly Property Center As Integer
        Public ReadOnly Property Caption As String
        Public ReadOnly Property KeyedCaption As String
            Get
                Return Center.ToString(CultureInfo.InvariantCulture) & " | " & Caption
            End Get
        End Property
        ''' <summary>Zero-based row in the point table, including its single header row.</summary>
        Public ReadOnly Property FirstPointRow As Integer
        Public ReadOnly Property Points As IReadOnlyList(Of JitterWorksheetPoint)
    End Class

    Public NotInheritable Class JitterWorksheetReport
        Friend Sub New(groups As List(Of JitterWorksheetGroup), excluded As Integer, emptyGroups As Integer,
                       low As Double, high As Double, horizontal As Boolean, culture As CultureInfo)
            Me.Groups = groups.AsReadOnly()
            Me.Excluded = excluded
            Me.EmptyGroups = emptyGroups
            Me.Minimum = low
            Me.Maximum = high
            Me.Horizontal = horizontal
            Me.Culture = culture
        End Sub

        Friend ReadOnly Property Culture As CultureInfo
        Public ReadOnly Property Groups As IReadOnlyList(Of JitterWorksheetGroup)
        Public ReadOnly Property Excluded As Integer
        Public ReadOnly Property EmptyGroups As Integer
        Public ReadOnly Property Minimum As Double
        Public ReadOnly Property Maximum As Double
        Public ReadOnly Property Horizontal As Boolean
        Public ReadOnly Property FiniteAxis As Boolean
            Get
                Return Minimum < Maximum AndAlso Not Double.IsInfinity(Maximum - Minimum)
            End Get
        End Property
        Public ReadOnly Property PointCount As Integer
            Get
                Return Groups.Sum(Function(group) group.Points.Count)
            End Get
        End Property
    End Class

    Public Module JitterChartPreparation
        Public Const PointsId As String = "jitter-plot-points"
        Public Const GroupsId As String = "jitter-plot-groups"
        Public Const XColumn As Integer = 4
        Public Const YColumn As Integer = 5
        Public Const DefaultMarkerSize As Integer = 5
        Public Const DefaultWidth As Integer = 720
        Public Const DefaultHeight As Integer = 440
        Public Const MarkerEdge As Integer = &H242424

        Private ReadOnly Palettes As Integer()() = {
            New Integer() {&H1F77B4, &HFF7F0E, &H2CA02C, &HD62728, &H9467BD, &H8C564B, &HE377C2, &H7F7F7F, &HBCBD22, &H17BECF},
            New Integer() {&HE69F00, &H56B4E9, &H9E73, &HF0E442, &H72B2, &HD55E00, &HCC79A7, &H0},
            New Integer() {&HE41A1C, &H377EB8, &H4DAF4A, &H984EA3, &HFF7F00, &HFFFF33, &HA65628, &HF781BF, &H999999},
            New Integer() {&H404040, &H606060, &H808080, &HA0A0A0, &HC0C0C0, &HE0E0E0}
        }

        Private NotInheritable Class CandidateGroup
            Friend Sub New(identity As Object, caption As String)
                Me.Identity = identity
                Me.Caption = caption
            End Sub

            Friend ReadOnly Identity As Object
            Friend ReadOnly Caption As String
            Friend ReadOnly Values As New List(Of Double)()
            Friend ReadOnly Rows As New List(Of Integer)()
            Friend Column As Integer
        End Class

        Public Function Color(palette As Integer, center As Integer) As Integer
            Dim colors = Palettes(palette)
            Return colors((center - 1) Mod colors.Length)
        End Function

        Public Function Local(culture As CultureInfo, english As String, slovak As String) As String
            Return If(culture.TwoLetterISOLanguageName = "sk", slovak, english)
        End Function

        Public Function TrySpread(text As String, culture As CultureInfo, ByRef spread As Double) As Boolean
            Return TryFiniteNumber(text, culture, spread) AndAlso spread >= 0 AndAlso spread <= JitterPlotCore.MaximumSpread
        End Function

        Private Function TryFiniteNumber(text As String, culture As CultureInfo, ByRef value As Double) As Boolean
            Return Double.TryParse(text, NumberStyles.Float, culture, value) AndAlso
                Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function

        Public Function Prepare(measurements As SpreadsheetRangeData, ids As SpreadsheetRangeData,
                                heading As SpreadsheetHeaderMode, layout As JitterPlotLayout, spread As Double,
                                horizontal As Boolean, sampleSizes As Boolean, culture As CultureInfo,
                                Optional cancellation As CancellationToken = Nothing,
                                Optional numericCulture As CultureInfo = Nothing) As JitterWorksheetReport
            numericCulture = If(numericCulture, culture)
            If Not ValidRange(measurements) OrElse Not [Enum].IsDefined(GetType(SpreadsheetHeaderMode), heading) Then
                Throw New ArgumentException(Local(culture, "Select a continuous measurement range and a heading choice.",
                                                   "Vyberte súvislý rozsah meraní a spôsob čítania hlavičky."))
            End If
            If ids IsNot Nothing AndAlso (Not ValidRange(ids) OrElse measurements.ColumnCount <> 1 OrElse ids.ColumnCount <> 1 OrElse
                ids.StartRow <> measurements.StartRow OrElse ids.RowCount <> measurements.RowCount OrElse
                Not String.Equals(ids.WorksheetId, measurements.WorksheetId, StringComparison.Ordinal) OrElse
                Not String.Equals(ids.WorkbookId, measurements.WorkbookId, StringComparison.Ordinal) OrElse
                Not String.Equals(ids.WorksheetName, measurements.WorksheetName, StringComparison.Ordinal) OrElse
                Not String.Equals(ids.WorkbookName, measurements.WorkbookName, StringComparison.Ordinal)) Then
                Throw New ArgumentException(Local(culture, "Select one ID column and one measurement column on the same sheet with matching row bounds.",
                    "Vyberte jeden stĺpec ID a jeden stĺpec meraní na tom istom hárku s rovnakými hranicami riadkov."))
            End If
            Dim policy As New SpreadsheetCellPolicyOptions With {
                .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText,
                .Errors = SpreadsheetErrorPolicy.TreatAsMissing,
                .NumericText = SpreadsheetNumericTextPolicy.ExplicitCulture,
                .NumericCultureName = numericCulture.Name
            }
            If numericCulture.Name.Length = 0 Then policy.NumericText = SpreadsheetNumericTextPolicy.Invariant
            Dim candidates As New List(Of CandidateGroup)()
            Dim excluded = 0
            Dim emptyGroups = 0
            If ids Is Nothing Then
                ReadColumns(measurements, heading, policy, candidates, excluded, emptyGroups, cancellation)
            Else
                ReadPairs(measurements, ids, heading, policy, culture, candidates, excluded, emptyGroups, cancellation)
            End If
            If candidates.Count = 0 Then
                Throw New ArgumentException(String.Format(culture,
                    Local(culture, "The selection contains no usable observations. Excluded: {0}. Omitted empty groups: {1}.",
                          "Výber neobsahuje použiteľné pozorovania. Vynechané pozorovania: {0}. Prázdne skupiny: {1}."),
                    excluded, emptyGroups))
            End If

            Dim captions = TypedGroupCaptions.Resolve(candidates.Select(Function(g) g.Caption).ToArray(),
                candidates.Select(Function(g) g.Identity).ToArray(), culture)
            Dim values = candidates.Select(Function(g) g.Values.ToArray()).ToArray()
            Dim offsets = JitterPlotCore.Offsets(values, layout, spread, cancellation)
            Dim groups As New List(Of JitterWorksheetGroup)()
            Dim row = 1
            Dim cell = SpreadsheetRangeAddress.Parse("A1", measurements.WorksheetName)
            cell.WorkbookName = measurements.WorkbookName
            Dim minimum = Double.PositiveInfinity, maximum = Double.NegativeInfinity
            For g = 0 To candidates.Count - 1
                Dim group = candidates(g)
                Dim column = measurements.StartColumn + group.Column
                Dim letters = SpreadsheetRangeAddress.ColumnLetters(column)
                Dim points(values(g).Length - 1) As JitterWorksheetPoint
                For i = 0 To points.Length - 1
                    cancellation.ThrowIfCancellationRequested()
                    Dim physicalRow = measurements.StartRow + group.Rows(i)
                    cell.Address = letters & physicalRow.ToString(CultureInfo.InvariantCulture)
                    Dim value = values(g)(i)
                    points(i) = New JitterWorksheetPoint(cell.QualifiedAddress, physicalRow, column, value, offsets(g)(i), g + 1, horizontal)
                    minimum = Math.Min(minimum, value)
                    maximum = Math.Max(maximum, value)
                Next
                Dim caption = captions(g)
                If sampleSizes Then caption &= " (n = " & points.Length.ToString(culture) & ")"
                groups.Add(New JitterWorksheetGroup(g + 1, caption, row, points))
                row += points.Length
            Next
            Dim span = maximum - minimum
            Dim pad = If(span = 0, If(minimum = 0, 1.0R, Math.Abs(minimum) * 0.1R), span * 0.06R)
            pad = Math.Max(Double.Epsilon, Math.Max(pad, Math.Max(Math.Abs(minimum), Math.Abs(maximum)) * 0.000000000000001R))
            Return New JitterWorksheetReport(groups, excluded, emptyGroups, minimum - pad, maximum + pad, horizontal, culture)
        End Function

        Private Function ValidRange(data As SpreadsheetRangeData) As Boolean
            Return data IsNot Nothing AndAlso data.StartRow > 0 AndAlso data.StartColumn > 0 AndAlso data.RowCount > 0 AndAlso
                data.ColumnCount > 0 AndAlso data.Rows IsNot Nothing AndAlso data.Rows.Count = data.RowCount AndAlso
                data.Rows.All(Function(row) row IsNot Nothing AndAlso row.Count = data.ColumnCount)
        End Function

        Private Function TextHeading(cell As SpreadsheetCellValue) As Boolean
            Return cell IsNot Nothing AndAlso cell.Kind = SpreadsheetCellKind.Text AndAlso Not String.IsNullOrWhiteSpace(cell.TextValue)
        End Function

        Private Function TryNumber(cell As SpreadsheetCellValue, policy As SpreadsheetCellPolicyOptions, ByRef value As Double) As Boolean
            If cell IsNot Nothing AndAlso cell.Kind = SpreadsheetCellKind.Number AndAlso
                (Double.IsNaN(cell.NumberValue) OrElse Double.IsInfinity(cell.NumberValue)) Then Return False
            Dim evaluated = SpreadsheetCellValuePolicy.Evaluate(cell, policy)
            value = evaluated.NumericValue
            If evaluated.HasNumericValue AndAlso Not evaluated.IsMissing Then Return True
            If Not TextHeading(cell) Then Return False

            ' Accept both supported decimal conventions without interpreting thousands separators.
            ' Changing the pane language must preserve the admitted sample.
            Return TryFiniteNumber(cell.TextValue, CultureInfo.InvariantCulture, value) OrElse
                TryFiniteNumber(cell.TextValue, CultureInfo.GetCultureInfo("sk-SK"), value)
        End Function

        Private Sub ReadColumns(data As SpreadsheetRangeData, heading As SpreadsheetHeaderMode, policy As SpreadsheetCellPolicyOptions,
                                groups As List(Of CandidateGroup), ByRef excluded As Integer, ByRef emptyGroups As Integer,
                                cancellation As CancellationToken)
            For column = 0 To data.ColumnCount - 1
                Dim first = data.Rows(0)(column)
                Dim skip = heading = SpreadsheetHeaderMode.Required OrElse (heading = SpreadsheetHeaderMode.Auto AndAlso TextHeading(first))
                Dim name = SpreadsheetRangeAddress.ColumnLetters(data.StartColumn + column)
                If skip AndAlso TextHeading(first) Then name = first.TextValue
                Dim group As New CandidateGroup(name, name) With {.Column = column}
                For row = If(skip, 1, 0) To data.RowCount - 1
                    cancellation.ThrowIfCancellationRequested()
                    AddPoint(group, data.Rows(row)(column), row, policy, excluded)
                Next
                If group.Values.Count = 0 Then
                    emptyGroups += 1
                Else
                    groups.Add(group)
                End If
            Next
        End Sub

        Private Sub ReadPairs(data As SpreadsheetRangeData, ids As SpreadsheetRangeData, heading As SpreadsheetHeaderMode,
                              policy As SpreadsheetCellPolicyOptions, culture As CultureInfo, groups As List(Of CandidateGroup),
                              ByRef excluded As Integer, ByRef emptyGroups As Integer, cancellation As CancellationToken)
            Dim firstValue As Double
            Dim first = data.Rows(0)(0)
            Dim skip = heading = SpreadsheetHeaderMode.Required OrElse
                (heading = SpreadsheetHeaderMode.Auto AndAlso TextHeading(first) AndAlso Not TryNumber(first, policy, firstValue))
            Dim byId As New Dictionary(Of Object, CandidateGroup)()
            For row = If(skip, 1, 0) To data.RowCount - 1
                cancellation.ThrowIfCancellationRequested()
                Dim id = ids.Rows(row)(0)
                Dim identity As Object = Nothing
                Dim caption As String = Nothing
                If TextHeading(id) Then
                    identity = id.TextValue
                    caption = id.TextValue
                ElseIf id IsNot Nothing AndAlso id.Kind = SpreadsheetCellKind.Number AndAlso
                    Not Double.IsNaN(id.NumberValue) AndAlso Not Double.IsInfinity(id.NumberValue) Then
                    identity = id.NumberValue
                    caption = id.NumberValue.ToString("G15", culture)
                End If
                If identity Is Nothing Then
                    excluded += 1
                    Continue For
                End If
                Dim group As CandidateGroup = Nothing
                If Not byId.TryGetValue(identity, group) Then
                    group = New CandidateGroup(identity, caption)
                    byId.Add(identity, group)
                End If
                If AddPoint(group, data.Rows(row)(0), row, policy, excluded) AndAlso group.Values.Count = 1 Then groups.Add(group)
            Next
            emptyGroups = byId.Count - groups.Count
        End Sub

        Private Function AddPoint(group As CandidateGroup, cell As SpreadsheetCellValue, row As Integer,
                                  policy As SpreadsheetCellPolicyOptions, ByRef excluded As Integer) As Boolean
            Dim value As Double
            If Not TryNumber(cell, policy, value) Then
                excluded += 1
                Return False
            End If
            group.Values.Add(value)
            group.Rows.Add(row)
            Return True
        End Function

        Public Function Summary(report As JitterWorksheetReport) As OutputTableArtifact
            Dim c = report.Culture
            Dim cells(report.Groups.Count, 2) As Object
            cells(0, 0) = Local(c, "Group ID", "ID skupiny")
            cells(0, 1) = Local(c, "Group", "Skupina")
            cells(0, 2) = Local(c, "Observations", "Pozorovania")
            For Each group In report.Groups
                cells(group.Center, 0) = group.Center
                cells(group.Center, 1) = group.Caption
                cells(group.Center, 2) = group.Points.Count
            Next
            Return New OutputTableArtifact(GroupsId, New ResultTableOutputModel(cells, 1, 0, 0, isResultTable:=True),
                                           Local(c, "Jitter groups", "Skupiny bodového grafu"))
        End Function

        Public Function PointTable(report As JitterWorksheetReport) As OutputTableArtifact
            Dim c = report.Culture
            Dim headers As String() = {Local(c, "Group", "Skupina"), Local(c, "Source cell", "Zdrojová bunka"),
                Local(c, "Measurement", "Meranie"), Local(c, "Offset", "Posun"), Local(c, "Chart X (editable)", "X grafu (upraviteľné)"),
                Local(c, "Chart Y (editable)", "Y grafu (upraviteľné)")}
            Dim cells(report.PointCount, headers.Length - 1) As Object
            For column = 0 To headers.Length - 1
                cells(0, column) = headers(column)
            Next
            For Each group In report.Groups
                Dim row = group.FirstPointRow
                For Each point In group.Points
                    cells(row, 0) = group.Caption
                    cells(row, 1) = point.Source
                    cells(row, 2) = point.Value
                    cells(row, 3) = point.Offset
                    cells(row, XColumn) = point.X
                    cells(row, YColumn) = point.Y
                    row += 1
                Next
            Next
            Return New OutputTableArtifact(PointsId, New ResultTableOutputModel(cells, 1, 0, 0, isResultTable:=True),
                Local(c, "Jitter points", "Body grafu"))
        End Function

        Public Function Notice(report As JitterWorksheetReport) As String
            Return String.Format(report.Culture,
                Local(report.Culture, "Excluded observations or pairs: {0}. Omitted empty groups: {1}.",
                      "Vynechané pozorovania alebo páry: {0}. Vynechané prázdne skupiny: {1}."),
                report.Excluded, report.EmptyGroups)
        End Function
    End Module
End Namespace
