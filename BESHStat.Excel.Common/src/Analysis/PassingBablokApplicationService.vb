Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

''' <summary>The native method-comparison workflow uses 95% coefficient intervals.</summary>
Public NotInheritable Class PassingBablokAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public ReadOnly Property Alpha As Double = 0.05R
End Class

''' <summary>The worksheet presentation and chart projected from the same completed fit.</summary>
Public NotInheritable Class PassingBablokAnalysisResult
    Friend Sub New(fit As AgreementPreparedReport, options As PassingBablokAnalysisOptions,
                   tables As IEnumerable(Of AnalysisTableArtifact), warnings As IEnumerable(Of AnalysisWarning),
                   plotArtifact As OutputPlotArtifact)
        Me.Fit = fit
        Me.Options = options
        Me.Tables = Array.AsReadOnly(tables.ToArray())
        Me.Warnings = Array.AsReadOnly(warnings.ToArray())
        Me.PlotArtifact = plotArtifact
    End Sub

    Public ReadOnly Property Fit As AgreementPreparedReport
    Public ReadOnly Property Options As PassingBablokAnalysisOptions
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property PlotArtifact As OutputPlotArtifact
End Class

Public NotInheritable Class PassingBablokApplicationService
    Private Const PlotKey As String = "passing-bablok-fit"
    Friend Const LowerUnboundedStatus As String = "The lower confidence limit is unbounded."
    Friend Const UpperUnboundedStatus As String = "The upper confidence limit is unbounded."

    Private Sub New()
    End Sub

    ''' <summary>Raw registered input uses headerless reference, test and optional group columns in that order.</summary>
    Public Shared Function RunRange(input As SpreadsheetRangeData, options As PassingBablokAnalysisOptions,
                                    cancellation As CancellationToken) As PassingBablokAnalysisResult
        cancellation.ThrowIfCancellationRequested()
        Dim capture = SpreadsheetSelectionTransport.Capture(input)
        If Not capture.Success Then Throw New SpreadsheetInputValidationException(capture.Validation)
        Dim columnCount = capture.Data.Data.ColumnCount
        If columnCount < 2 OrElse columnCount > 3 Then
            Throw New ArgumentException("Select the reference and test columns, with one optional group column.", NameOf(input))
        End If
        Dim roles As New AgreementPairRoles(0, 1, If(columnCount = 3, CType(2, Integer?), Nothing))
        Dim pairs = AgreementPairPreparation.PreparePassingBablok(capture.Data, roles, SpreadsheetHeaderMode.None,
            UnexpectedNumericCellPolicy.Warn, cancellation:=cancellation)
        If Not pairs.Success Then Throw New SpreadsheetInputValidationException(pairs.Validation)
        Return Run(pairs.Data, options, cancellation)
    End Function

    Public Shared Function Run(input As PreparedAgreementPairs, options As PassingBablokAnalysisOptions,
                               cancellation As CancellationToken) As PassingBablokAnalysisResult
        cancellation.ThrowIfCancellationRequested()
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        Dim roles = input.Roles
        If Not input.IsNumeric OrElse (roles IsNot Nothing AndAlso
            (roles.ReferenceSdColumn.HasValue OrElse roles.TestSdColumn.HasValue)) Then
            Throw New ArgumentException("Passing–Bablok requires numeric measurement pairs and accepts only an optional group role.", NameOf(input))
        End If
        Dim selected = If(options, New PassingBablokAnalysisOptions())
        Dim grouped = roles IsNot Nothing AndAlso roles.KeyColumn.HasValue
        Dim fit As AgreementPreparedReport
        Try
            fit = AgreementExecution.PassingBablok(input, selected.Alpha, grouped, input.KeyName, cancellation)
        Catch ex As InvalidOperationException When ex.Message = "The shifted median does not identify a finite Passing-Bablok slope."
            Throw New ArgumentException("The selected pairs have no supported shifted median slope. Check the reference and test roles and the spread of usable measurements.", NameOf(input), ex)
        Catch ex As InvalidOperationException When ex.Message = "A nonvertical Passing-Bablok slope cannot be represented." OrElse
            ex.Message = "The fit does not identify a finite Passing-Bablok intercept."
            Throw New ArgumentException("A slope or intercept cannot be represented for this spread of measurement values.", NameOf(input), ex)
        Catch ex As InvalidOperationException When ex.Message = "No valid pairwise slopes could be computed." OrElse
            ex.Message = "No valid cross-group pairwise slopes could be computed."
            Throw New ArgumentException(If(grouped,
                "No eligible cross-group slopes are available. Check the group labels and look for differing measurement pairs.",
                "No eligible slopes are available. Check that the selected measurements contain differing pairs."),
                NameOf(input), ex)
        End Try

        Dim warnings = input.Validation.Issues.Where(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Warning).
            Select(Function(issue) New AnalysisWarning(issue.Code, issue.Message, issue.FieldPath)).ToList()
        Dim tables = fit.Tables.ToArray()
        tables(1) = CoefficientTable(fit, warnings)
        Dim plot = PreparePlot(fit, warnings)
        Return New PassingBablokAnalysisResult(fit, selected, tables, warnings, plot)
    End Function

    Private Shared Function CoefficientTable(fit As AgreementPreparedReport, warnings As ICollection(Of AnalysisWarning)) As AnalysisTableArtifact
        Dim body(If(fit.Settings.Grouped, 4, 3), 5) As Object
        body(0, 0) = "Passing-Bablok"
        body(1, 0) = "Coefficient"
        body(1, 1) = "Estimate"
        body(1, 2) = "95% CI lower"
        body(1, 3) = "95% CI upper"
        body(1, 4) = "Meaning"
        body(1, 5) = "Status"
        SetCoefficient(body, 2, fit.Intervals.Single(Function(interval) interval.Name = "Slope"),
            "Proportional differences", warnings)
        SetCoefficient(body, 3, fit.Intervals.Single(Function(interval) interval.Name = "Intercept"),
            "Systematic differences", warnings)
        If fit.Settings.Grouped Then body(4, 0) = "Group var = " & fit.PairInput.KeyName
        Return New AnalysisTableArtifact(1, New ResultTableOutputModel(body, headerTopRows:=1, headerLeftColumns:=1,
            footerRows:=If(fit.Settings.Grouped, 1, 0), titleRows:=1))
    End Function

    Private Shared Sub SetCoefficient(body As Object(,), row As Integer, interval As AgreementInterval,
                                      meaning As String, warnings As ICollection(Of AnalysisWarning))
        body(row, 0) = interval.Name
        body(row, 1) = interval.Estimate
        body(row, 4) = meaning
        Dim reason = IntervalStatus(interval)
        If reason Is Nothing OrElse reason = UpperUnboundedStatus Then
            body(row, 2) = interval.Lower
        End If
        If reason Is Nothing OrElse reason = LowerUnboundedStatus Then
            body(row, 3) = interval.Upper
        End If
        If reason IsNot Nothing Then
            body(row, 5) = reason
            warnings.Add(New AnalysisWarning("agreement.passing-bablok.interval-unavailable", interval.Name & ": " & reason))
        End If
    End Sub

    ''' <summary>Qualifies CI bounds separately from the point estimate and preserves a finite one-sided limit.</summary>
    Friend Shared Function IntervalStatus(interval As AgreementInterval) As String
        If Not interval.Estimate.HasValue Then Return "The fitted coefficient is unavailable."
        If interval.Lower.HasValue AndAlso interval.UpperUnbounded Then Return UpperUnboundedStatus
        If interval.LowerUnbounded AndAlso interval.Upper.HasValue Then Return LowerUnboundedStatus
        If interval.LowerUnbounded AndAlso interval.UpperUnbounded Then Return "Both confidence limits are unbounded."
        If Not interval.IntervalAvailable Then Return "The confidence limits are unavailable for the selected slope ranks or reference values."
        If interval.Lower.Value > interval.Upper.Value Then Return "The confidence limits are unavailable because the stored limits are reversed."
        Return Nothing
    End Function

    Private Shared Function PreparePlot(fit As AgreementPreparedReport, warnings As ICollection(Of AnalysisWarning)) As OutputPlotArtifact
        Dim payload = fit.Plot
        If payload.Availability <> AgreementPlotAvailability.Available Then
            warnings.Add(New AnalysisWarning("agreement.passing-bablok.plot-unavailable", payload.Reason))
            Return Nothing
        End If
        Dim observed = payload.Series(0), fitted = payload.Series(1), unity = payload.Series(2)
        Dim labels = observed.Contributors.Select(Function(indices) ObservationLabel(fit.PairInput.Pairs(indices.Single()))).ToArray()
        Dim series As StatisticalPlotSeries() = {
            New StatisticalPlotSeries(observed.Name, observed.XValues, observed.YValues, True, False, labels, color:=&H646464),
            New StatisticalPlotSeries(fitted.Name, fitted.XValues, fitted.YValues, False, True, color:=&HFF0000),
            New StatisticalPlotSeries(unity.Name, unity.XValues, unity.YValues, False, True, color:=&H0000FF, dashed:=True)
        }
        Dim xmin = observed.XValues.Min(), xmax = observed.XValues.Max()
        Dim ymin = payload.Series.Min(Function(item) item.YValues.Min()), ymax = payload.Series.Max(Function(item) item.YValues.Max())
        'Native runs the shared X-axis scaling policy. Office also needs explicit independent Y bounds.
        Dim xAxis = ChartAxisScalingCore.Compute(xmin, xmax)
        Dim yAxis = ChartAxisScalingCore.Compute(ymin, ymax)
        Try
            Dim plot As New StatisticalPlotSpec(PlotKey, payload.Title, payload.XLabel, payload.YLabel,
                Math.Min(xAxis.Min, xmin), Math.Max(xAxis.Max, xmax), xAxis.Scale,
                Math.Min(yAxis.Min, ymin), Math.Max(yAxis.Max, ymax), yAxis.Scale, False, series)
            Dim identity = Array.AsReadOnly({New PreparedAgreementChartIdentity(observed, fit.PairInput),
                New PreparedAgreementChartIdentity(fitted, fit.PairInput), New PreparedAgreementChartIdentity(unity, fit.PairInput)})
            Return New OutputPlotArtifact("plot-" & PlotKey, PlotKey, "Method comparison", OutputPlotData.FromAgreementPlot(plot, identity),
                payload.Title, payload.AccessibleDescription)
        Catch ex As ArgumentException
            warnings.Add(New AnalysisWarning("agreement.passing-bablok.plot-unavailable",
                "The scatter geometry exceeds the plot format's supported coordinates or size. The coefficient report is available."))
            Return Nothing
        End Try
    End Function

    Private Shared Function ObservationLabel(pair As AgreementPairRecord) As String
        Dim reference = pair.Reference.Origin, test = pair.Test.Origin
        If reference IsNot Nothing AndAlso test IsNot Nothing AndAlso
            reference.WorksheetRow > 0 AndAlso reference.WorksheetRow = test.WorksheetRow AndAlso
            reference.WorksheetColumn > 0 AndAlso test.WorksheetColumn > 0 Then
            Return String.Format(CultureInfo.InvariantCulture, "Row {0} (columns {1}, {2})",
                reference.WorksheetRow, reference.WorksheetColumn, test.WorksheetColumn)
        End If
        Return String.Format(CultureInfo.InvariantCulture, "Captured row {0}", pair.CaptureOrdinal)
    End Function
End Class
