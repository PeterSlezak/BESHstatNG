Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.parametric

Namespace ExcelCommon
    ''' <summary>Opt-in independent-group constrained MCB; no control selection.
    ''' Programmatic chart request is independent and defaults off.</summary>
    Public NotInheritable Class HsuMcbOptions57
        Public Sub New(direction As BestDirection, Optional simultaneousBoundPlot As Boolean = False)
            Me.Direction = direction : Me.SimultaneousBoundPlot = simultaneousBoundPlot
        End Sub
        Public ReadOnly Property Direction As BestDirection
        Public ReadOnly Property SimultaneousBoundPlot As Boolean
        Public Sub Validate(alpha As Double)
            If Direction <> BestDirection.HighestMean AndAlso Direction <> BestDirection.LowestMean Then Throw New ArgumentException("HSU_MCB_DIRECTION: choose highest or lowest mean as best.")
            If Not Dunnett53.Finite(alpha) OrElse alpha < 0.000001 OrElse alpha > 0.5 Then Throw New ArgumentException("HSU_MCB_ALPHA: alpha must be 0.000001..0.5.")
        End Sub
    End Class

    Public NotInheritable Class HsuMcbPrepared57
        Friend Sub New(result As HsuMcbResult56)
            Me.New(result, False)
        End Sub
        Friend Sub New(result As HsuMcbResult56, plot As Boolean)
            Me.Result = result
            If plot Then BoundSpec = HsuMcbBoundSpec58.Build(result)
            Dim output = BuildTables(result)
            If plot Then output(0).AddFootnote("Hsu MCB bound plot: " & If(BoundSpec.Available, "neutral spec available; Windows standard MCP chart requested after successful report write (native validation NOT_RUN)", BoundSpec.Diagnostic))
            Tables = Array.AsReadOnly(output.Select(Function(t, i) New AnovaReportTable(i, t)).ToArray())
        End Sub
        Public ReadOnly Property Result As HsuMcbResult56
        Public ReadOnly Property BoundSpec As HsuMcbBoundSpec58
        Public ReadOnly Property Tables As IReadOnlyList(Of AnovaReportTable)
        Public Shared Function DirectionText(direction As BestDirection) As String
            Return If(direction = BestDirection.HighestMean, "Highest mean is best", "Lowest mean is best")
        End Function
        Public Shared Function Display(group As DunnettGroup53) As String
            Return If(group.Label, "") & " [" & group.Id & "]"
        End Function
        Public Shared Function CandidateText(result As HsuMcbResult56, row As HsuMcbComparison56) As String
            If Not row.Retained Then Return "Excluded candidate (resolved negative margin)"
            If row.Boundary Then Return "Retained at exact/unresolved numerical boundary"
            Return If(result.CandidateIds.Count = 1, "Only retained candidate", "Retained candidate")
        End Function
        Private Shared Function Numeric(value As Double) As Object
            Return If(Dunnett53.Finite(value), CType(value, Object), Nothing)
        End Function
        Private Shared Function BuildTables(result As HsuMcbResult56) As List(Of ResultTable)
            Dim output As New List(Of ResultTable), summary As New ResultTable
            summary.AddHeaderTopRow({"Hsu multiple comparisons with the best", "Value"})
            summary.SetBody(New Object(,) {
                {"Method / unequal-n construction", result.Method}, {"Best direction", DirectionText(result.Direction)},
                {"Family size", result.Groups.Count}, {"Alpha", result.Alpha}, {"Simultaneous confidence", 1 - result.Alpha},
                {"Pooled error df", If(result.DegreesOfFreedom>0,Numeric(result.DegreesOfFreedom),Nothing)}, {"Pooled SSE", Numeric(result.WithinSse)}, {"Pooled MSE", Numeric(result.MeanSquareError)},
                {"Retained candidate count", If(result.Available, CType(result.CandidateIds.Count, Object), Nothing)},
                {"Availability", If(result.Available, "Available", "Unavailable")}, {"Diagnostic", result.Diagnostic},
                {"Checked work", result.Work}, {"Elapsed milliseconds", result.ElapsedMilliseconds}})
            summary.AddFootnote("Independent normal one-way errors, common positive variance, pooled residual error; one-sided calibration in each possible-best partition. No omnibus rejection prerequisite.")
            output.Add(summary)
            If Not result.Available Then Return output
            Dim names = result.Groups.ToDictionary(Function(g) g.Id, AddressOf Display, StringComparer.Ordinal)
            Dim rows = result.Comparisons, body(rows.Count - 1, 10) As Object
            For i = 0 To rows.Count - 1
                Dim row = rows(i)
                body(i, 0) = Display(row.Group) : body(i, 1) = row.Group.Count : body(i, 2) = row.Group.Mean
                body(i, 3) = String.Join("; ", row.BestOtherIds.Select(Function(id) names(id))) : body(i, 4) = row.BestOtherMean
                body(i, 5) = row.Estimate : body(i, 6) = row.Lower : body(i, 7) = row.Upper
                body(i, 8) = CandidateText(result, row) : body(i, 9) = row.ObservedBest
                body(i, 10) = row.CandidateMargin
            Next
            Dim comparison As New ResultTable
            comparison.AddHeaderTopRow({"Hsu MCB group [identity]", "n", "Mean", "Observed best of OTHER groups [identities]", "Best-other mean", "Mean minus best other", "Simultaneous lower bound", "Simultaneous upper bound", "Candidate status", "Observed best", "Oriented partition margin"})
            comparison.SetBody(body)
            comparison.AddFootnote("All constrained bounds contain zero. Zero is a weak directional endpoint, not equivalence or an ordinary CI rejection. Highest positive / lowest negative is favorable; exact ties retain all reference identities.")
            comparison.AddFootnote("An only-retained candidate is not proof of strict uniqueness or positive advantage. Tied true bests: coverage retains a designated best, not necessarily every tied best simultaneously. Stored unrounded margins and numerical boundary status govern membership.")
            output.Add(comparison)
            Dim audit(result.Calibrations.Count - 1, 8) As Object
            For i = 0 To result.Calibrations.Count - 1
                Dim c = result.Calibrations(i), row = rows(i)
                audit(i, 0) = names(c.GroupId) : audit(i, 1) = c.Lower : audit(i, 2) = c.Upper
                audit(i, 3) = c.Probability.ErrorBound : audit(i, 4) = c.Work : audit(i, 5) = c.Reused
                audit(i, 6) = String.Join("; ", row.LowerCandidateIds.Select(Function(id) names(id)))
                audit(i, 7) = String.Join("; ", row.UpperCandidateIds.Select(Function(id) names(id)))
                audit(i, 8) = String.Join("; ", row.MarginCompetitorIds.Select(Function(id) names(id)))
            Next
            Dim calibration As New ResultTable
            calibration.AddHeaderTopRow({"Candidate partition", "Critical bracket lower", "Conservative critical upper", "Estimated tail error", "Work", "Reused count signature", "Lower-bound candidate(s)", "Upper-bound candidate(s)", "Margin competitor(s)"})
            calibration.SetBody(audit)
            calibration.AddFootnote("Criticals are one-sided finite-df maximum-t calibrations, not nonlinear contrast SEs or p-values. Estimated integration errors are computational diagnostics, not formal error confidence bounds. Bounds use the resolved conservative upper critical endpoint.")
            output.Add(calibration)
            Return output
        End Function
        Public Shared Function Prepare(input As AssumptionReportInput, options As HsuMcbOptions57, alpha As Double,
                                       anova As OneWayAnovaApplicationResult, Optional cancellation As CancellationToken = Nothing) As HsuMcbPrepared57
            options.Validate(alpha)
            Dim groups = input.Groups, names = input.Names
            Dim summaries = groups.Select(Function(values, i) Dunnett53.Summarize("admitted:" & i.ToString(CultureInfo.InvariantCulture), names(i), values)).ToArray()
            Dim table = anova.Table, cells = table.Values, residual = table.TitleRows + table.HeaderTopRows + 1
            Dim df = Convert.ToDouble(cells(residual, table.HeaderLeftColumns + 1), CultureInfo.InvariantCulture)
            Dim mse = Convert.ToDouble(cells(residual, table.HeaderLeftColumns + 2), CultureInfo.InvariantCulture)
            If df <> summaries.Sum(Function(g) CDbl(g.Count) - 1) Then Throw New InvalidOperationException("HSU_MCB_DF: admitted ANOVA residual df disagrees with group family.")
            Return New HsuMcbPrepared57(HsuMcb56.Analyze(summaries, options.Direction, alpha, cancellation, admittedAnovaMse:=mse), options.SimultaneousBoundPlot)
        End Function
    End Class
End Namespace
