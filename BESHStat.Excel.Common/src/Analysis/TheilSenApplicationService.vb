Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.nonparametric

Public NotInheritable Class TheilSenAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional alpha As Double = 0.05R, Optional includeDescriptive As Boolean = True,
                   Optional header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.None,
                   Optional unexpectedCells As UnexpectedNumericCellPolicy = UnexpectedNumericCellPolicy.Ignore)
        If Not TheilSenApplicationService.Finite(alpha) OrElse alpha < 0.001R OrElse alpha > 0.999R Then
            Throw New ArgumentOutOfRangeException(NameOf(alpha), "Alpha must be between .001 and .999.")
        End If
        If header <> SpreadsheetHeaderMode.None AndAlso header <> SpreadsheetHeaderMode.Required Then
            Throw New ArgumentOutOfRangeException(NameOf(header), "Choose whether the first cells are headers.")
        End If
        If Not [Enum].IsDefined(GetType(UnexpectedNumericCellPolicy), unexpectedCells) Then Throw New ArgumentOutOfRangeException(NameOf(unexpectedCells))
        Me.Alpha = alpha
        Me.IncludeDescriptive = includeDescriptive
        Me.Header = header
        Me.UnexpectedCells = unexpectedCells
    End Sub

    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property IncludeDescriptive As Boolean
    Public ReadOnly Property Header As SpreadsheetHeaderMode
    Public ReadOnly Property UnexpectedCells As UnexpectedNumericCellPolicy
End Class

Public NotInheritable Class TheilSenAnalysisResult
    Friend Sub New(input As SpreadsheetPairedNumericInput, options As TheilSenAnalysisOptions,
                   xTies As Long, slope As Double, intercept As Double, equation As String, lower As Double?, upper As Double?,
                   tables As IEnumerable(Of AnalysisTableArtifact), warnings As IEnumerable(Of AnalysisWarning),
                   plot As OutputPlotArtifact, writeBlockReason As String)
        Me.Input = input
        Me.Options = options
        Me.XTies = xTies
        Me.Slope = slope
        Me.Intercept = intercept
        Me.Equation = equation
        Me.ConfidenceLower = lower
        Me.ConfidenceUpper = upper
        Me.Tables = Array.AsReadOnly(tables.ToArray())
        Me.Warnings = Array.AsReadOnly(warnings.ToArray())
        Me.PlotArtifact = plot
        Me.WriteBlockReason = writeBlockReason
    End Sub

    Public ReadOnly Property Input As SpreadsheetPairedNumericInput
    Public ReadOnly Property Options As TheilSenAnalysisOptions
    Public ReadOnly Property XTies As Long
    Public ReadOnly Property PairCount As Long
        Get
            Return CLng(Input.Count) * (Input.Count - 1L) \ 2L
        End Get
    End Property
    Public ReadOnly Property SlopeCount As Long
        Get
            Return PairCount - XTies
        End Get
    End Property
    Public ReadOnly Property Slope As Double
    Public ReadOnly Property Intercept As Double
    Public ReadOnly Property Equation As String
    Public ReadOnly Property ConfidenceLower As Double?
    Public ReadOnly Property ConfidenceUpper As Double?
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property PlotArtifact As OutputPlotArtifact
    Public ReadOnly Property WriteBlockReason As String
End Class

Public NotInheritable Class TheilSenApplicationService
    Friend Const PlotKey As String = "theil-sen-fit"
    Friend Const PlotTitle As String = "Theil-Sen nonparametric regression plot"
    Friend Const ReportTitle As String = "Theil-Sen nonparametric linear regression"
    Friend Const IntervalUnavailable As String = "Approximate slope confidence limits are unavailable for these measurements."
    Friend Const LowerLabel As String = "Approximate slope confidence lower"
    Friend Const UpperLabel As String = "Approximate slope confidence upper"
    Private Const MaximumObservations As Integer = 2000

    Private Sub New()
    End Sub

    Public Shared Function Run(input As SpreadsheetPairedRangeInput, options As TheilSenAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As TheilSenAnalysisResult
        Dim selected = If(options, New TheilSenAnalysisOptions())
        Dim skipped As IReadOnlyList(Of SpreadsheetValidationIssue) = Nothing
        Dim parsed = PairedRankWorkflowSupport.AdmitWithDiagnostics(input, selected.Header, selected.UnexpectedCells, skipped, cancellation)
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Run(parsed.Data, selected, cancellation)
    End Function

    Public Shared Sub ValidateDesign(input As SpreadsheetPairedNumericInput, Optional cancellation As CancellationToken = Nothing)
        If input Is Nothing OrElse input.Count < 2 Then Throw New ArgumentException("Select at least two complete predictor and response pairs.", NameOf(input))
        cancellation.ThrowIfCancellationRequested()
        If input.Count > MaximumObservations Then
            Throw New ArgumentException("Select at most 2,000 complete pairs for Theil-Sen regression.", NameOf(input))
        End If
        PairedRankWorkflowSupport.VerifyPairs(input, cancellation)
        Dim first = input.Pairs(0).First.Value
        If Not input.Pairs.Any(Function(pair) pair.First.Value <> first) Then
            Throw New ArgumentException("Select predictor X values with at least two distinct measurements.", NameOf(input))
        End If
    End Sub

    Public Shared Function Run(input As SpreadsheetPairedNumericInput, options As TheilSenAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As TheilSenAnalysisResult
        Dim selected = If(options, New TheilSenAnalysisOptions())
        ValidateDesign(input, cancellation)
        If (selected.Header = SpreadsheetHeaderMode.Required) <> input.HasHeader.GetValueOrDefault() Then
            Throw New ArgumentException("The header selection differs from the admitted paired data.", NameOf(input))
        End If
        Dim x(input.Count - 1) As Double, y(input.Count - 1) As Double, native(input.Count - 1, 1) As Double
        For i = 0 To input.Count - 1
            x(i) = input.Pairs(i).First.Value
            y(i) = input.Pairs(i).Second.Value
            native(i, 0) = y(i)
            native(i, 1) = x(i)
        Next
        cancellation.ThrowIfCancellationRequested()
        Dim model As New TheilSen(native, {input.SecondName, input.FirstName})
        Dim fit = model.ComputeWithCancellation(selected.Alpha, cancellation)
        cancellation.ThrowIfCancellationRequested()

        Dim warnings = PairedRankWorkflowSupport.AdmissionWarnings(input.Provenance, "theil-sen.input")
        Dim lower As Double? = If(fit.HasSlopeInterval, CType(fit.LLslope, Double?), Nothing)
        Dim upper As Double? = If(fit.HasSlopeInterval, CType(fit.ULslope, Double?), Nothing)
        If Not fit.HasSlopeInterval Then warnings.Add(New AnalysisWarning("theil-sen.interval-unavailable", IntervalUnavailable))
        Dim equation = If(fit.HasPointFit, FormatEquation(input.FirstName, input.SecondName, fit.MedianSlope, fit.Intercept, CultureInfo.CurrentCulture), Nothing)
        Dim cells As Object(,) = {{ReportTitle, Nothing},
            {"Number of data points", input.Count},
            {"Number of X-ties", CLng(fit.lNoTies)},
            {"Median slope", OptionalFinite(fit.MedianSlope)},
            {"Intercept", OptionalFinite(fit.Intercept)},
            {"Equation", equation},
            {LowerLabel, lower},
            {UpperLabel, upper},
            {"Significance level", selected.Alpha},
            {"Valid slopes", fit.ValidSlopeCount}}
        Dim tables As New List(Of AnalysisTableArtifact) From {
            New AnalysisTableArtifact(0, New ResultTableOutputModel(cells, headerLeftColumns:=1, titleRows:=1))
        }
        If selected.IncludeDescriptive Then
            Dim desc = PairedRankWorkflowSupport.PrepareDescriptive(y, x, input.SecondName, input.FirstName).ToOutputModel()
            If PairedRankWorkflowSupport.BlankNonfinite(desc) Then
                warnings.Add(New AnalysisWarning("theil-sen.descriptive-unavailable", "Unrepresentable descriptive values are blank."))
            End If
            tables.Add(New AnalysisTableArtifact(1, desc))
        End If

        Dim plot = PreparePlot(input, model.GetPlotData())
        cancellation.ThrowIfCancellationRequested()
        Dim block As String = Nothing
        If plot Is Nothing Then
            block = If(fit.HasPointFit, "Change measurement units so the fitted endpoints can be represented before writing.", fit.Diagnostic)
            warnings.Add(New AnalysisWarning(If(fit.HasPointFit, "theil-sen.plot-unavailable", "theil-sen.fit-unavailable"), block))
        End If
        Return New TheilSenAnalysisResult(input, selected, fit.lNoTies, fit.MedianSlope, fit.Intercept, equation, lower, upper, tables, warnings, plot, block)
    End Function

    Private Shared Function OptionalFinite(value As Double) As Double?
        Return If(Finite(value), CType(value, Double?), Nothing)
    End Function

    Private Shared Function FormatEquation(xName As String, yName As String, slope As Double, intercept As Double, culture As CultureInfo) As String
        Return yName & " = " & slope.ToString("R", culture) & " " & xName &
            If(intercept < 0.0R, " - ", " + ") & Math.Abs(intercept).ToString("R", culture)
    End Function

    Friend Shared Function PointLabel(row As Integer, ordinal As Integer) As String
        Return If(row > 0, "Row " & row.ToString(CultureInfo.InvariantCulture), "Pair " & ordinal.ToString(CultureInfo.InvariantCulture))
    End Function

    Private Shared Function PreparePlot(input As SpreadsheetPairedNumericInput, data As TheilSenPlotData) As OutputPlotArtifact
        If data Is Nothing OrElse Not Finite(data.FittedYAtMinX) OrElse Not Finite(data.FittedYAtMaxX) Then Return Nothing
        Dim labels = input.Pairs.Select(Function(pair, index) PointLabel(pair.First.WorksheetRow, index + 1)).ToArray()
        Dim lineX = {data.MinX, data.MaxX}, lineY = {data.FittedYAtMinX, data.FittedYAtMaxX}
        Dim ymin = Math.Min(data.YValues.Min(), lineY.Min()), ymax = Math.Max(data.YValues.Max(), lineY.Max())
        Try
            Dim xAxis = FitAxis(data.MinX, data.MaxX)
            Dim yAxis = FitAxis(ymin, ymax)
            Dim spec As New StatisticalPlotSpec(PlotKey, PlotTitle, data.XName, data.YName,
                Math.Min(data.MinX, xAxis.Min), Math.Max(data.MaxX, xAxis.Max), xAxis.Scale,
                Math.Min(ymin, yAxis.Min), Math.Max(ymax, yAxis.Max), yAxis.Scale, False,
                {New StatisticalPlotSeries("Observed pairs", data.XValues, data.YValues, True, False, labels, &H646464),
                 New StatisticalPlotSeries("Nonparametric Fit", lineX, lineY, False, True, color:=&HFF0000)})
            Dim description = ChartSemanticDescription.Create(PlotTitle, AccessibleAxis(data.XName), AccessibleAxis(data.YName),
                "Observed predictor and response pairs and the fitted Theil-Sen line between the smallest and largest predictor values.")
            Return New OutputPlotArtifact("plot-" & PlotKey, PlotKey, PlotTitle, OutputPlotData.FromTheilSenPlot(spec), PlotTitle, description)
        Catch ex As ArgumentException
            Return Nothing
        Catch ex As OverflowException
            Return Nothing
        End Try
    End Function

    Private Shared Function AccessibleAxis(label As String) As String
        If label.Length <= 200 Then Return label
        Dim text = New StringInfo(label)
        Return If(text.LengthInTextElements > 100, text.SubstringByTextElements(0, 100) & "…", label)
    End Function

    Private Shared Function FitAxis(minimum As Double, maximum As Double) As ChartAxisScaleResult
        Dim usual = ChartAxisScalingCore.Compute(minimum, maximum)
        If Finite(usual.Min) AndAlso Finite(usual.Max) AndAlso Finite(usual.Scale) AndAlso usual.Scale > 0.0R AndAlso usual.Min < usual.Max Then
            Return usual
        End If
        If minimum = maximum Then
            Dim padding = Math.Max(Double.Epsilon, Math.Abs(minimum) * 0.01R)
            minimum = Math.Max(-Double.MaxValue, minimum - padding)
            maximum = Math.Min(Double.MaxValue, maximum + padding)
        End If
        Dim span = maximum - minimum
        Dim major = If(Finite(span), Math.Max(Double.Epsilon, span / 4.0R), maximum / 4.0R - minimum / 4.0R)
        Return New ChartAxisScaleResult(minimum, maximum, major)
    End Function

    Friend Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function
End Class
