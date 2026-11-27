Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Security
Imports System.Text

Namespace ExcelCommon
    ''' <summary>Measured vector instruction in points; shared by Excel and SVG.</summary>
    Public NotInheritable Class FriedmanPrimitive52
        Public Sub New(id As String, kind As String, role As String, x As Double, y As Double,
                       x2 As Double, y2 As Double, Optional text As String = "", Optional weight As Double = 1,
                       Optional dashed As Boolean = False)
            Me.Id = id : Me.Kind = kind : Me.Role = role : Me.X = x : Me.Y = y
            Me.X2 = x2 : Me.Y2 = y2 : Me.Text = text : Me.Weight = weight : Me.Dashed = dashed
        End Sub
        Public ReadOnly Property Id As String
        Public ReadOnly Property Kind As String
        Public ReadOnly Property Role As String
        Public ReadOnly Property X As Double
        Public ReadOnly Property Y As Double
        Public ReadOnly Property X2 As Double
        Public ReadOnly Property Y2 As Double
        Public ReadOnly Property Text As String
        Public ReadOnly Property Weight As Double
        Public ReadOnly Property Dashed As Boolean
    End Class

    Public NotInheritable Class FriedmanPlotScene52
        Private ReadOnly data As FriedmanPrimitive52()
        Private Sub New(spec As FriedmanPlotSpec52, meanRank As Boolean, width As Double, height As Double, primitives As IEnumerable(Of FriedmanPrimitive52))
            Me.SourceIdentity = spec.SourceIdentity : Me.MeanRankPlot = meanRank
            Me.SourceSpec = spec
            Me.Width = width : Me.Height = height : data = primitives.ToArray()
        End Sub
        Public ReadOnly Property SourceIdentity As String
        Public ReadOnly Property SourceSpec As FriedmanPlotSpec52
        Public ReadOnly Property MeanRankPlot As Boolean
        Public ReadOnly Property Width As Double
        Public ReadOnly Property Height As Double
        Public ReadOnly Property Primitives As FriedmanPrimitive52()
            Get
                Return CType(data.Clone(), FriedmanPrimitive52())
            End Get
        End Property

        Public Shared Function GroupLabel(group As FriedmanRankGroup52, index As Integer) As String
            Dim ids = group.Members.OrderBy(Function(n) n).ToArray(), ranges As New List(Of String)
            Dim start = 0
            While start < ids.Length
                Dim last = start
                While last + 1 < ids.Length AndAlso ids(last + 1) = ids(last) + 1
                    last += 1
                End While
                ranges.Add(ids(start).ToString(CultureInfo.InvariantCulture) & If(last > start, "–" & ids(last).ToString(CultureInfo.InvariantCulture), ""))
                start = last + 1
            End While
            Return "G" & (index + 1).ToString(CultureInfo.InvariantCulture) & " [" & String.Join(",", ranges) & "]"
        End Function
        Private Shared Function LabelWidth(spec As FriedmanPlotSpec52) As Double
            Dim length = spec.Points.Max(Function(p) p.Label.Length)
            For i = 0 To spec.Groups.Length - 1
                length = Math.Max(length, GroupLabel(spec.Groups(i), i).Length)
            Next
            Return Math.Max(320, 14.0 * length + 20)
        End Function
        Public Shared Function MinimumWidth(spec As FriedmanPlotSpec52) As Double
            Return 100 + Math.Max(600, 40 * (spec.DomainMaximum - 1)) + LabelWidth(spec)
        End Function
        Public Shared Function MinimumHeight(spec As FriedmanPlotSpec52) As Double
            Return 350 + 26.0 * (spec.TreatmentCount + spec.Groups.Length) + 20.0 * Math.Ceiling(spec.Diagnostic.Length / Math.Max(1.0, (MinimumWidth(spec) - 64) / 8))
        End Function

        Public Shared Function Build(spec As FriedmanPlotSpec52, meanRank As Boolean,
                                     Optional width As Double = 0, Optional height As Double = 0) As FriedmanPlotScene52
            If spec Is Nothing Then Throw New ArgumentNullException(NameOf(spec))
            If Not spec.IsAvailable OrElse spec.Version <> 1 Then Throw New ArgumentException("A valid version-1 chart specification is required.")
            Dim points = spec.Points, groups = spec.Groups
            If points.Length <> spec.TreatmentCount OrElse spec.TreatmentCount < 3 OrElse spec.TreatmentCount > 200 OrElse Not spec.CD.HasValue OrElse Not FriedmanPlotSpec52.Finite(spec.CD.Value) OrElse spec.CD.Value <= 0 OrElse Not FriedmanPlotSpec52.Finite(spec.Alpha) OrElse spec.Alpha <= 0 OrElse spec.Alpha >= 1 OrElse Not FriedmanPlotSpec52.Finite(spec.DomainMaximum) OrElse spec.DomainMaximum <> Math.Max(CDbl(spec.TreatmentCount), 1 + spec.CD.Value) Then Throw New ArgumentException("Invalid rank-axis specification.")
            If points.Select(Function(p) p.Ordinal).Distinct().Count() <> points.Length Then Throw New ArgumentException("Duplicate rank identity.")
            For Each p In points
                If Not FriedmanPlotSpec52.Finite(p.MeanRank) OrElse p.MeanRank < 1 OrElse p.MeanRank > spec.TreatmentCount OrElse p.NormalizedX <> (p.MeanRank - 1) / (spec.DomainMaximum - 1) Then Throw New ArgumentException("Invalid rank coordinate.")
            Next
            For i = 0 To groups.Length - 1
                Dim g = groups(i), ids = g.Members
                If g.Lane <> i OrElse ids.Length < 2 OrElse ids.Distinct().Count() <> ids.Length OrElse ids.Any(Function(id) Not points.Any(Function(p) p.Ordinal = id)) Then Throw New ArgumentException("Invalid group identity/lane.")
                Dim members = points.Where(Function(p) ids.Contains(p.Ordinal)).ToArray()
                If g.LeftRank <> members.First().MeanRank OrElse g.RightRank <> members.Last().MeanRank Then Throw New ArgumentException("Invalid group endpoints.")
            Next
            If width = 0 Then width = Math.Ceiling(MinimumWidth(spec))
            If height = 0 Then height = Math.Ceiling(MinimumHeight(spec))
            If Not FriedmanPlotSpec52.Finite(width) OrElse Not FriedmanPlotSpec52.Finite(height) OrElse width < MinimumWidth(spec) OrElse height < MinimumHeight(spec) Then Throw New ArgumentOutOfRangeException(NameOf(width), "Layout must retain label lanes and a calibrated rank axis.")
            Dim output As New List(Of FriedmanPrimitive52)
            Dim left = LabelWidth(spec) + 60, plotWidth = width - left - 40
            ' The typed rank spec is unchanged. Only the display domain extends
            ' to retain the entire visual CD span, including beyond ranks 1..k.
            Dim domainMin = If(meanRank, Math.Min(1.0, points.First().MeanRank - spec.CD.Value / 2), 1.0)
            Dim domainMax = If(meanRank, Math.Max(spec.DomainMaximum, points.Last().MeanRank + spec.CD.Value / 2), spec.DomainMaximum)
            Dim map As Func(Of Double, Double) = Function(rank) BulletMeasuredGeometryCore.MapX((rank - domainMin) / (domainMax - domainMin), left, plotWidth)
            Dim addText As Action(Of String, String, Double, Double, String) =
                Sub(id, role, x, y, text) output.Add(New FriedmanPrimitive52(id, "text", role, x, y, width - x - 32, FriedmanPublicationStyle52.FontSize(role) + 8, text))
            addText("title", "title", 32, 16, If(meanRank, "Mean ranks", "Critical-difference diagram"))
            addText("method", "method", 32, 44, "Friedman–Nemenyi | " & spec.BlockCount.ToString(CultureInfo.InvariantCulture) & " blocks, " & spec.TreatmentCount.ToString(CultureInfo.InvariantCulture) & " treatments")
            addText("alpha", "nominal-level", 32, 66, "alpha = " & spec.Alpha.ToString("G4", CultureInfo.InvariantCulture) & "; nominal familywise 1-alpha = " & (1 - spec.Alpha).ToString("P2", CultureInfo.InvariantCulture) & " (asymptotic)")
            addText("cd-label", "cd-ruler-label", 32, 92, "Critical Difference = " & spec.CD.Value.ToString("G6", CultureInfo.InvariantCulture) & " mean-rank units")
            output.Add(New FriedmanPrimitive52("cd-ruler", "line", "cd-ruler", map(1), 124, map(1 + spec.CD.Value), 124, weight:=1.8))
            For Each endpoint In New Double() {1, 1 + spec.CD.Value}
                output.Add(New FriedmanPrimitive52("cd-cap-" & endpoint.ToString("R", CultureInfo.InvariantCulture), "line", "cd-ruler-cap", map(endpoint), 119, map(endpoint), 129, weight:=1.8))
            Next
            Dim rowsStart = 172.0 + If(meanRank, 0, groups.Length * 26.0)
            Dim axisY = rowsStart + (points.Length - 1) * 26 + 30
            If Not meanRank Then
                For i = 0 To groups.Length - 1
                    Dim g = groups(i), y = 160.0 + g.Lane * 26
                    output.Add(New FriedmanPrimitive52("group-" & i, If(g.LeftRank = g.RightRank, "diamond", "line"), "non-rejected-group", map(g.LeftRank), y, map(g.RightRank), y, weight:=2))
                    output.Add(New FriedmanPrimitive52("group-label-" & i, "text", "group-membership", 32, y - 10, LabelWidth(spec) - 12, 21, GroupLabel(g, i)))
                Next
            End If
            For rank = 1 To spec.TreatmentCount
                output.Add(New FriedmanPrimitive52("grid-" & rank, "line", "rank-grid", map(rank), rowsStart - 12, map(rank), axisY, weight:=0.5))
                output.Add(New FriedmanPrimitive52("tick-" & rank, "line", "rank-tick", map(rank), axisY - 4, map(rank), axisY + 4))
                Dim caption = rank.ToString(CultureInfo.InvariantCulture)
                output.Add(New FriedmanPrimitive52("tick-label-" & rank, "text", "rank-tick-label", map(rank) - 3.5 * caption.Length, axisY + 8, 7 * caption.Length + 4, 20, caption))
            Next
            output.Add(New FriedmanPrimitive52("rank-axis", "line", "rank-axis", map(1), axisY, map(spec.TreatmentCount), axisY, weight:=1.2))
            addText("axis-label", "axis-label", left, axisY + 32, "Mean rank (ascending)")
            Dim rows = ComparisonCoordinatesCore.OrdinalY(points.Length)
            For i = 0 To points.Length - 1
                Dim p = points(i), x = map(p.MeanRank), y = rowsStart + 26 * (points.Length - rows(i))
                If meanRank Then
                    Dim lo = map(p.MeanRank - spec.CD.Value / 2), hi = map(p.MeanRank + spec.CD.Value / 2)
                    output.Add(New FriedmanPrimitive52("span-" & p.Ordinal, "line", "visual-cd-span", lo, y, hi, y, "Mean rank +/- CD/2; visual CD span, not a confidence interval", weight:=2))
                    For Each endpoint In New Double() {lo, hi}
                        output.Add(New FriedmanPrimitive52("span-cap-" & p.Ordinal & "-" & If(endpoint = lo, "left", "right"), "line", "visual-cd-span-cap", endpoint, y - 4, endpoint, y + 4, weight:=1.2))
                    Next
                End If
                output.Add(New FriedmanPrimitive52("marker-" & p.Ordinal, "circle", "treatment-marker", x, y, x, y, weight:=2))
                output.Add(New FriedmanPrimitive52("label-" & p.Ordinal, "text", "treatment-label", 32, y - 10, LabelWidth(spec) - 12, 22, p.Label))
            Next
            Dim footer = axisY + 70
            Dim notes = If(meanRank, "Row spans = mean rank +/- CD/2: visual CD spans, not confidence intervals. Span overlap does not replace stored pair decisions. ",
                "Bar = every displayed member pairwise not rejected by Nemenyi at alpha. Overlapping maximal groups remain separate; non-rejection is not transitive. ") &
                "Non-rejection is not equivalence or exact confidence coverage. Smaller ranks mean smaller responses, not universal preference. " & spec.Diagnostic
            Dim maxChars = CInt(Math.Floor((width - 64) / 8))
            Dim words = notes.Split(" "c), line As New StringBuilder
            Dim lineIndex = 0
            For Each word In words
                If line.Length + word.Length + 1 > maxChars Then
                    addText("note-" & lineIndex, "diagnostic", 32, footer + 20 * lineIndex, line.ToString())
                    lineIndex += 1 : line.Clear()
                End If
                If line.Length > 0 Then line.Append(" ")
                line.Append(word)
            Next
            addText("note-" & lineIndex, "diagnostic", 32, footer + 20 * lineIndex, line.ToString())
            Return New FriedmanPlotScene52(spec, meanRank, width, height, output)
        End Function

        Public Function ToSvg() As String
            Dim f As Func(Of Double, String) = Function(v) v.ToString("G17", CultureInfo.InvariantCulture)
            Dim xml As New StringBuilder("<svg xmlns=""http://www.w3.org/2000/svg"" viewBox=""0 0 " & f(Width) & " " & f(Height) & """ role=""img"" data-source=""" & SourceIdentity & """ data-spec-version=""1"" data-style=""" & FriedmanPublicationStyle52.Identifier & """ style=""background:#ffffff"">")
            xml.Append("<title>Portable schematic: Friedman–Nemenyi; not a native Excel screenshot</title>")
            xml.Append("<desc>Publication-style rendering. Visual CD spans are not confidence intervals. Non-rejection is not equivalence.</desc>")
            For Each p In data
                Dim prefix = " id=""" & SecurityElement.Escape(p.Id) & """ data-role=""" & p.Role & """ aria-label=""" & SecurityElement.Escape(p.Role & "; " & p.Text) & """"
                Dim stroke = FriedmanPublicationStyle52.SvgColor(FriedmanPublicationStyle52.Stroke(p.Role))
                Dim fill = FriedmanPublicationStyle52.SvgColor(FriedmanPublicationStyle52.Fill(p.Kind))
                Dim radius = FriedmanPublicationStyle52.Radius(p.Kind)
                Select Case p.Kind
                    Case "text"
                        xml.Append("<text" & prefix & " x=""" & f(p.X) & """ y=""" & f(p.Y + FriedmanPublicationStyle52.FontSize(p.Role)) & """ font-family=""" & FriedmanPublicationStyle52.FontFamily & """ font-size=""" & f(FriedmanPublicationStyle52.FontSize(p.Role)) & """ font-weight=""" & If(FriedmanPublicationStyle52.Bold(p.Role), "bold", "normal") & """ fill=""" & FriedmanPublicationStyle52.SvgColor(FriedmanPublicationStyle52.TextColor(p.Role)) & """>" & SecurityElement.Escape(p.Text) & "</text>")
                    Case "diamond"
                        xml.Append("<polygon" & prefix & " points=""" & f(p.X) & "," & f(p.Y - radius) & " " & f(p.X + radius) & "," & f(p.Y) & " " & f(p.X) & "," & f(p.Y + radius) & " " & f(p.X - radius) & "," & f(p.Y) & """ fill=""" & fill & """ stroke=""" & stroke & """ stroke-width=""" & f(p.Weight) & """/>")
                    Case "circle"
                        xml.Append("<circle" & prefix & " cx=""" & f(p.X) & """ cy=""" & f(p.Y) & """ r=""" & f(radius) & """ fill=""" & fill & """ stroke=""" & stroke & """ stroke-width=""" & f(p.Weight) & """/>")
                    Case Else
                        xml.Append("<line" & prefix & " x1=""" & f(p.X) & """ y1=""" & f(p.Y) & """ x2=""" & f(p.X2) & """ y2=""" & f(p.Y2) & """ stroke=""" & stroke & """ stroke-width=""" & f(p.Weight) & """" & If(p.Dashed, " stroke-dasharray=""6 4""", "") & "/>")
                End Select
            Next
            Return xml.Append("</svg>").ToString()
        End Function
    End Class
End Namespace
