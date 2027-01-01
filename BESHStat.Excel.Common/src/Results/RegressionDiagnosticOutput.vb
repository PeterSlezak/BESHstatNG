Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core

''' <summary>Optional post-fit presentation. Native table options remain independent.</summary>
Public NotInheritable Class RegressionDiagnosticOptions
    Public Shared ReadOnly None As New RegressionDiagnosticOptions()

    Public Sub New(Optional fitted As Boolean = False, Optional plots As Boolean = False)
        Me.Fitted = fitted
        Me.Plots = plots
    End Sub

    Public ReadOnly Property Fitted As Boolean
    Public ReadOnly Property Plots As Boolean
    Friend ReadOnly Property Requested As Boolean
        Get
            Return Fitted OrElse Plots
        End Get
    End Property

    Friend Function Matches(other As RegressionDiagnosticOptions) As Boolean
        Return Fitted = other.Fitted AndAlso Plots = other.Plots
    End Function
End Class

Public MustInherit Class RegressionSpreadsheetAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Private _diagnostics As RegressionDiagnosticOptions = RegressionDiagnosticOptions.None
    Private _prediction As RegressionPredictionRequest
    Private _selection As BESHStatNG.Core.regression.StepwiseOptions
    Private _selectionProgress As Action(Of Integer)

    Friend ReadOnly Property SelectionProgress As Action(Of Integer)
        Get
            Return _selectionProgress
        End Get
    End Property

    Public ReadOnly Property Selection As BESHStatNG.Core.regression.StepwiseOptions
        Get
            Return _selection
        End Get
    End Property

    Public Function WithSelection(options As BESHStatNG.Core.regression.StepwiseOptions,
                                  Optional progress As Action(Of Integer) = Nothing) As RegressionSpreadsheetAnalysisOptions
        Dim copy = DirectCast(MemberwiseClone(), RegressionSpreadsheetAnalysisOptions)
        copy._selection = options
        copy._selectionProgress = progress
        Return copy
    End Function
    Public ReadOnly Property Diagnostics As RegressionDiagnosticOptions
        Get
            Return _diagnostics
        End Get
    End Property

    Public Function WithDiagnostics(options As RegressionDiagnosticOptions) As RegressionSpreadsheetAnalysisOptions
        Dim copy = DirectCast(MemberwiseClone(), RegressionSpreadsheetAnalysisOptions)
        copy._diagnostics = If(options, RegressionDiagnosticOptions.None)
        Return copy
    End Function

    Public ReadOnly Property Prediction As RegressionPredictionRequest
        Get
            Return _prediction
        End Get
    End Property

    Public Function WithPrediction(request As RegressionPredictionRequest) As RegressionSpreadsheetAnalysisOptions
        Dim copy = DirectCast(MemberwiseClone(), RegressionSpreadsheetAnalysisOptions)
        copy._prediction = request
        Return copy
    End Function
End Class

Friend Interface IRegressionDiagnosticResult
    ReadOnly Property DiagnosticPlots As IReadOnlyList(Of OutputPlotArtifact)
End Interface

''' <summary>One finite, model-specific observation table and its derived chart series.</summary>
Friend NotInheritable Class RegressionDiagnosticOutput
    Friend Const TableId As String = "table-regression-diagnostic-rows"
    Friend Const PlotKind As String = "regression-scatter"
    Friend Const FittedHeader As String = "Fitted response"
    Friend Const ObservedHeader As String = "Observed response"
    Friend Const WeightedResidualHeader As String = "Weighted residual (√weight × response residual)"
    Friend Const ResidualHeader As String = "Response residual"
    Friend Const LeverageHeader As String = "Leverage"
    Friend Const InfluenceHeader As String = "Cook distance"
    Friend Const ProbabilityPrefix As String = "Class probability | "
    Friend Const MaxPoints As Integer = 3000
    Friend Const MaxNumericCells As Integer = 9000
    Private ReadOnly _model As SpreadsheetModelInput
    Private ReadOnly _order As Integer()
    Private ReadOnly _positions As Integer()
    Private ReadOnly _headers As New List(Of String) From {"Source row", "Selected row", "Fit position"}
    Private ReadOnly _columns As New List(Of Object())()

    Friend Sub New(model As SpreadsheetModelInput, ids As Integer(), Optional fitOrder As Integer() = Nothing)
        _model = model
        Dim n = model.ObservationCount
        If ids Is Nothing OrElse ids.Length <> n OrElse n = 0 OrElse
           Not ids.SequenceEqual(model.SourceRows.Select(AddressOf SourceRow)) OrElse ids.Distinct().Count() <> n OrElse
           model.SourceRows.Select(Function(row) row.SelectedRow).Distinct().Count() <> n Then
            Throw New ArgumentException("Regression observation identities do not match the fitted vector.", NameOf(ids))
        End If
        If fitOrder IsNot Nothing AndAlso (fitOrder.Length <> n OrElse
           fitOrder.Distinct().Count() <> n OrElse fitOrder.Any(Function(i) i < 0 OrElse i >= n)) Then
            Throw New ArgumentException("Regression fit positions are not a permutation.", NameOf(fitOrder))
        End If
        _order = Enumerable.Range(0, n).OrderBy(Function(i) model.SourceRows(i).SelectedRow).ToArray()
        ReDim _positions(n - 1)
        For i As Integer = 0 To n - 1
            _positions(If(fitOrder Is Nothing, i, fitOrder(i))) = i + 1
        Next
        _columns.Add(ids.Select(Function(i) CObj(i)).ToArray())
        _columns.Add(model.SourceRows.Select(Function(row) CObj(row.SelectedRow)).ToArray())
        _columns.Add(_positions.Select(Function(i) CObj(i)).ToArray())
    End Sub

    Friend Shared Function SourceRow(row As SpreadsheetModelSourceRow) As Integer
        Return If(row.WorksheetRow > 0, row.WorksheetRow, row.SelectedRow)
    End Function

    Friend Sub AddNumbers(header As String, values As Double())
        If values IsNot Nothing Then AddValues(header, values.Select(Function(v) CObj(v)).ToArray())
    End Sub

    Friend Sub AddMatrixColumn(header As String, values As Object(,), column As Integer, headerRows As Integer)
        If values Is Nothing Then Return
        If column < 0 OrElse column >= values.GetLength(1) OrElse values.GetLength(0) <> _order.Length + headerRows Then
            Throw New ArgumentException("Regression diagnostic dimensions do not match the source rows.", NameOf(values))
        End If
        AddValues(header, Enumerable.Range(headerRows, _order.Length).Select(Function(i) values(i, column)).ToArray())
    End Sub

    Friend Sub AddFitted(values As Double(,))
        If values IsNot Nothing Then
            If values.GetLength(1) <> 1 Then Throw New ArgumentException("Expected one fitted response column.", NameOf(values))
            AddNumbers(FittedHeader, Enumerable.Range(0, values.GetLength(0)).Select(Function(i) values(i, 0)).ToArray())
        End If
    End Sub

    Friend Sub AddValues(header As String, values As Object())
        If values Is Nothing Then Return
        If values.Length <> _order.Length OrElse _headers.Contains(header, StringComparer.Ordinal) Then
            Throw New ArgumentException("Regression diagnostic values or column identity do not match the observation map.", NameOf(values))
        End If
        _headers.Add(header)
        _columns.Add(values.Select(Function(v) If(TypeOf v Is Double AndAlso Not RegressionRequestPolicy.Finite(CDbl(v)), Nothing, v)).ToArray())
    End Sub

    Friend Function Table() As OutputTableArtifact
        Dim values(_order.Length, _headers.Count - 1) As Object
        For column As Integer = 0 To _headers.Count - 1
            values(0, column) = _headers(column)
            For row As Integer = 0 To _order.Length - 1
                values(row + 1, column) = _columns(column)(_order(row))
            Next
        Next
        Return New OutputTableArtifact(TableId, New ResultTableOutputModel(values, headerTopRows:=1, headerLeftColumns:=1),
            "Fitted observations and source mapping")
    End Function

    Friend Function Charts(modelName As String, categorical As Boolean) As IReadOnlyList(Of OutputPlotArtifact)
        Dim result As New List(Of OutputPlotArtifact)
        If categorical Then
            Dim ordinals = Enumerable.Range(0, _headers.Count).Where(
                Function(i) _headers(i).StartsWith(ProbabilityPrefix, StringComparison.Ordinal)).ToArray()
            AddPlot(result, "probability", modelName & " fitted class probabilities", 0, ordinals, "Source row", "Class probability")
        Else
            Dim fitted = _headers.IndexOf(FittedHeader), observed = _headers.IndexOf(ObservedHeader)
            AddPlot(result, "observed-fitted", modelName & " observed versus fitted", fitted, {observed},
                "Fitted response (response scale)", "Observed response")
            AddPlot(result, "residual-fitted", modelName & " response residuals versus fitted", fitted,
                {_headers.IndexOf(ResidualHeader)}, "Fitted response (response scale)", "Response residual")
            Dim weightedResidual = _headers.IndexOf(WeightedResidualHeader)
            If weightedResidual >= 0 Then AddPlot(result, "weighted-residual-fitted", modelName & " weighted residuals versus fitted",
                fitted, {weightedResidual}, "Fitted response (response scale)", WeightedResidualHeader)
            Dim influence = _headers.IndexOf(InfluenceHeader)
            If influence >= 0 Then AddPlot(result, "influence", modelName & " influence versus leverage", _headers.IndexOf(LeverageHeader),
                {influence}, "Leverage", "Cook distance")
        End If
        Return result.AsReadOnly()
    End Function

    Friend Sub AddTo(tables As List(Of OutputTableArtifact), warnings As List(Of AnalysisWarning),
                     options As RegressionDiagnosticOptions, modelName As String, categorical As Boolean,
                     ByRef plots As IReadOnlyList(Of OutputPlotArtifact), ByRef writeHold As String,
                     Optional useWorksheetStaging As Boolean = False)
        Dim positions = CLng(_order.Length + 1) * _headers.Count
        Dim total = tables.Sum(Function(table) CLng(table.RowCount) * table.ColumnCount) + positions
        If (useWorksheetStaging AndAlso (total > OfficeOutputPlanAdapter.MaximumPreparedCells OrElse
                _order.Length >= SpreadsheetRangeAddress.ExcelMaxRows)) OrElse
           (Not useWorksheetStaging AndAlso (positions > MaxNumericCells OrElse total > 10000L)) Then
            Const message As String = "The complete fitted-observation report exceeds the Office table budget. Reduce the input or clear optional output."
            warnings.Add(New AnalysisWarning("regression.diagnostics.table-budget", message, "output.diagnostics"))
            writeHold = If(writeHold, message)
            Return
        End If
        tables.Add(Table())
        If options.Plots AndAlso writeHold Is Nothing Then plots = Charts(modelName, categorical)
        For Each chart In If(plots, Array.Empty(Of OutputPlotArtifact)())
            If chart.Data.Diagnostic.Length > 0 Then warnings.Add(New AnalysisWarning("regression.diagnostics.plot-omissions",
                chart.Data.Diagnostic, chart.Id))
        Next
    End Sub

    Private Sub AddPlot(result As List(Of OutputPlotArtifact), suffix As String, title As String,
                        x As Integer, ys As Integer(), xTitle As String, yTitle As String)
        Dim key = "regression-" & suffix
        Dim series As New List(Of StatisticalPlotSeries)
        Dim sources As New List(Of UnivariateObservationSource)
        Dim potential = CLng(_order.Length) * ys.Length
        Dim diagnostic As String
        Dim plot As StatisticalPlotSpec
        If x < 0 OrElse ys.Length = 0 OrElse ys.Any(Function(i) i < 0) Then
            diagnostic = "The fitting model did not provide the requested quantities."
        ElseIf potential > MaxPoints Then
            diagnostic = "This chart exceeds the 3,000-point budget. All fitted observations remain in the table."
        Else
            For Each y In ys
                Dim indices = _order.Where(Function(i) Numeric(_columns(x)(i)) AndAlso Numeric(_columns(y)(i))).ToArray()
                If indices.Length = 0 Then Continue For
                Dim label = If(suffix = "probability", _headers(y).Substring(ProbabilityPrefix.Length), _headers(y))
                Dim group = series.Count
                series.Add(New StatisticalPlotSeries(label, indices.Select(Function(i) CDbl(_columns(x)(i))),
                    indices.Select(Function(i) CDbl(_columns(y)(i))), True, False,
                    indices.Select(Function(i) PointLabel(i)), color:=SeriesColour(group)))
                For Each i In indices
                    Dim row = _model.SourceRows(i)
                    sources.Add(New UnivariateObservationSource(group, _positions(i) - 1, row.SelectedRow, 0,
                        row.WorksheetRow, 0, _model.WorkbookId, _model.WorksheetId, "", ""))
                Next
            Next
            diagnostic = If(sources.Count = potential, "", (potential - sources.Count).ToString(CultureInfo.InvariantCulture) &
                " point(s) omitted because at least one plotted value is unavailable.")
        End If
        If series.Count = 0 Then
            diagnostic = If(diagnostic.Length > 0, diagnostic, "No observations have both plotted values available.")
            plot = StatisticalPlotSpec.Unavailable(key, title, diagnostic)
        Else
            Dim xa = Bounds(series.SelectMany(Function(s) s.XValues)), ya = Bounds(series.SelectMany(Function(s) s.YValues))
            If suffix = "probability" Then ya = Tuple.Create(0.0R, 1.0R)
            If suffix = "residual-fitted" OrElse suffix = "weighted-residual-fitted" Then
                ya = Tuple.Create(Math.Min(0.0R, ya.Item1), Math.Max(0.0R, ya.Item2))
                series.Add(New StatisticalPlotSeries("Zero residual reference", {xa.Item1, xa.Item2}, {0.0R, 0.0R},
                    False, True, color:=&H52647A, dashed:=True))
            End If
            plot = New StatisticalPlotSpec(key, title, xTitle, yTitle, xa.Item1, xa.Item2, Unit(xa),
                ya.Item1, ya.Item2, Unit(ya), False, series, diagnostic)
        End If
        Dim description = title & ". " & sources.Count.ToString(CultureInfo.InvariantCulture) &
            " plotted points. Coordinates and source rows are in the fitted-observation table."
        If diagnostic.Length > 0 Then description &= " " & diagnostic
        result.Add(New OutputPlotArtifact("plot-" & key, key, "Regression diagnostics",
            OutputPlotData.FromRegressionPlot(plot, sources), title, description))
    End Sub

    Private Function PointLabel(i As Integer) As String
        Dim label = "Row " & SourceRow(_model.SourceRows(i)).ToString(CultureInfo.InvariantCulture)
        For Each header In {"Observed category", "Cluster", "Visit label"}
            Dim col = _headers.IndexOf(header)
            If col >= 0 AndAlso _columns(col)(i) IsNot Nothing Then
                label &= " · " & header & " " & Convert.ToString(_columns(col)(i), CultureInfo.InvariantCulture)
            End If
        Next
        Return label
    End Function

    Private Shared Function Numeric(value As Object) As Boolean
        Return (TypeOf value Is Double OrElse TypeOf value Is Integer) AndAlso RegressionRequestPolicy.Finite(CDbl(value))
    End Function

    Friend Shared Function Bounds(values As IEnumerable(Of Double)) As Tuple(Of Double, Double)
        Dim minimum = values.Min(), maximum = values.Max()
        If minimum = maximum Then
            Dim padding = If(minimum = 0, 1.0R, Math.Max(Double.Epsilon, Math.Abs(minimum) * 0.05R))
            minimum = Math.Max(-Double.MaxValue, minimum - padding)
            maximum = Math.Min(Double.MaxValue, maximum + padding)
        End If
        Return Tuple.Create(minimum, maximum)
    End Function

    Friend Shared Function Unit(axis As Tuple(Of Double, Double)) As Double
        Return Math.Max(Double.Epsilon, axis.Item2 / 4.0R - axis.Item1 / 4.0R)
    End Function

    Private Shared Function SeriesColour(group As Integer) As Integer
        Dim colours = {&H136A84, &H9F4D12, &H6C4199, &H247247, &HB92F54, &H3759A0}
        Return colours(group Mod colours.Length)
    End Function
End Class
