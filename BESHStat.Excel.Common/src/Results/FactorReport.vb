Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Multivariate

Public NotInheritable Class FactorReport
    Public Const ScreePlotId As String = "factor-scree"
    Public Const LoadingPlotId As String = "factor-loadings"
    Public Const Loading3DPlotId As String = "factor-loadings-3d"
    Public Const VarianceTableId As String = "factor-variance"
    Public Const PatternTableId As String = "factor-pattern"
    Public Const DataTableId As String = "factor-data"
    Public Const RowsTableId As String = "factor-source-rows"
    Public Const ScoresTableId As String = "factor-scores"
    Public Const CoefficientsTableId As String = "factor-score-coefficients"
    Public Const StatusTableId As String = "factor-fit-status"

    Private Sub New()
    End Sub

    Friend Shared Function Create(fit As FactorAnalysis, input As FactorInputValidation, projection As MultivariateFactorProjection,
                                  requestedRows As Integer, requestedColumns As Integer, cancellation As CancellationToken) As OutputDocument
        Dim windows = projection.ProjectReport(fit.wrapResults())
        Dim artifacts As New List(Of OutputArtifact)
        Dim hadUnrepresentable As Boolean
        For Each table In windows.Report.Document.Tables
            cancellation.ThrowIfCancellationRequested()
            Dim model = table.Model
            Dim title = CStr(model.Values(0, 0))
            If table.Index = 0 Then model.Values(7, 1) = input.ExcludedRows.Count
            BlankNonfinite(model.Values, hadUnrepresentable, cancellation)
            artifacts.Add(New OutputTableArtifact(TableId(title), model, title))
        Next
        artifacts.Add(FitStatus(fit, projection.Request, cancellation))
        artifacts.Add(CommonCovariance(fit, cancellation))
        artifacts.Add(SourceSummary(input, requestedRows, requestedColumns))
        AddSourceTables(artifacts, input, projection, cancellation)
        If requestedRows > input.SourceRows Then
            AddWarning(artifacts, "input-truncated", "Only the authorized prefix of complete worksheet rows was fitted.")
        End If
        If input.ExcludedRows.Count > 0 Then
            AddWarning(artifacts, "rows-excluded", "Rows with blank measurements were excluded. The source row map identifies each excluded row.")
        End If
        If Not fit.ExtractionConverged Then
            AddWarning(artifacts, "extraction-unconverged", "Extraction did not converge. The reported estimates are provisional.")
        End If
        If Not fit.RotationConverged Then
            AddWarning(artifacts, "rotation-unconverged", "Rotation did not converge. The rotated estimates are provisional.")
        End If
        If fit.ScoresUnavailable Then
            If fit.ScoreAvailabilityCode Is Nothing Then
                AddWarning(artifacts, "scores-unavailable", "Factor scores are unavailable for this fitted model.")
            Else
                AddWarning(artifacts, fit.ScoreAvailabilityCode.Substring("factor.".Length), fit.ScoreAvailabilityReason)
            End If
        End If
        If hadUnrepresentable Then
            AddWarning(artifacts, "diagnostics-unavailable", "Unavailable diagnostic values are shown as blank cells.")
        End If
        For Each notice In fit.Factorability.Notices
            AddWarning(artifacts, notice.Key, notice.Value)
        Next
        If fit.NumericalRank < fit.VariableCount Then
            AddWarning(artifacts, "rank-deficient", "The working matrix is numerically rank deficient. Retention uses its qualified rank.")
        End If
        If fit.InitialSpectrumMagnitudeCount <> fit.NumericalRank Then
            AddWarning(artifacts, "initial-spectrum-rank", "The number of initial spectral magnitudes above the roundoff floor differs from the qualified working-matrix rank. Retention uses the qualified rank.")
        End If
        If Not Object.ReferenceEquals(fit.ImpliedCommonCovariance, fit.CommonVarianceMatrix) Then
            AddWarning(artifacts, "bounded-communalities",
                "The shared model bounded one or more communalities by the working variance. The common covariance shows the unbounded loading product.")
        End If
        Dim variance = artifacts.OfType(Of OutputTableArtifact)().Single(Function(table) table.Id = VarianceTableId)
        Dim pattern = artifacts.OfType(Of OutputTableArtifact)().Single(Function(table) table.Id = PatternTableId)
        AddPlots(artifacts, fit, input, variance, pattern, cancellation)
        Return New OutputDocument(artifacts)
    End Function

    Private Shared Function TableId(title As String) As String
        Select Case title
            Case "Correlation Matrix", "Covariance Matrix" : Return "factor-working-matrix"
            Case "Factorability Diagnostics" : Return "factor-factorability"
            Case "KMO / Measure of Sampling Adequacy by Variable" : Return "factor-msa"
            Case "Anti-Image Correlation Matrix" : Return "factor-anti-image"
            Case "Variance Explained" : Return VarianceTableId
            Case "Communalities" : Return "factor-communalities"
            Case "Unrotated Loadings" : Return "factor-unrotated"
            Case "Factor Correlation Matrix" : Return "factor-phi"
            Case "Rotation Transformation Matrix" : Return "factor-transform"
            Case "Reproduced Matrix" : Return "factor-reproduced"
            Case "Residual Matrix" : Return "factor-residual"
        End Select
        If title.StartsWith("Factor Analysis Summary", StringComparison.Ordinal) Then Return "factor-summary"
        If title.StartsWith("Rotated Pattern Matrix", StringComparison.Ordinal) Then Return PatternTableId
        If title.StartsWith("Structure Matrix", StringComparison.Ordinal) Then Return "factor-structure"
        If title.StartsWith("Factor Score Coefficients", StringComparison.Ordinal) Then Return CoefficientsTableId
        If title.StartsWith("Factor Scores", StringComparison.Ordinal) Then Return ScoresTableId
        Throw New InvalidOperationException("The factor analysis report has an unrecognized section.")
    End Function

    Private Shared Sub BlankNonfinite(values(,) As Object, ByRef hadUnrepresentable As Boolean, cancellation As CancellationToken)
        For row = 0 To values.GetUpperBound(0)
            cancellation.ThrowIfCancellationRequested()
            For column = 0 To values.GetUpperBound(1)
                If Not TypeOf values(row, column) Is Double Then Continue For
                Dim number = CDbl(values(row, column))
                If Double.IsNaN(number) OrElse Double.IsInfinity(number) Then
                    values(row, column) = Nothing
                    hadUnrepresentable = True
                End If
            Next
        Next
    End Sub

    Private Shared Function FitStatus(fit As FactorAnalysis, request As MultivariateFactorRequest,
                                      cancellation As CancellationToken) As OutputTableArtifact
        Dim options = request.Options
        Dim values As New List(Of Object()) From {
            New Object() {"Retention rule", options.Retention.ToString()},
            New Object() {"Requested count or cutoff", options.RetentionValue},
            New Object() {"Count selected by rule", fit.RuleSelectedFactors},
            New Object() {"Factors fitted", fit.NumberOfFactors},
            New Object() {"Effective rank of working matrix", fit.NumericalRank},
            New Object() {"Extraction termination", fit.ExtractionTermination},
            New Object() {"Rotation termination", fit.RotationTermination},
            New Object() {"Scores", If(options.Scores = FactorAnalysisScoreMethod.None, "Not requested",
                                       If(fit.ScoresUnavailable, "Unavailable", "Available"))}}
        If options.Extraction = FactorAnalysisExtractionMethod.Image Then
            values.Add(New Object() {"Initial communalities", "Determined by the certified inverse for image factoring"})
        ElseIf FactorInputApplicationService.UsesCommunality(options.Extraction) Then
            values.Add(New Object() {"Initial communalities", options.Communality.ToString()})
        End If
        If FactorInputApplicationService.UsesKaiser(options.Rotation) Then
            values.Add(New Object() {"Kaiser normalization", options.KaiserNormalization})
        End If
        If FactorInputApplicationService.UsesPromax(options.Rotation) Then
            values.Add(New Object() {"Promax power", options.PromaxPower})
        End If
        Dim gls = fit.GeneralizedLeastSquaresDiagnostics
        If gls IsNot Nothing Then
            Dim atFloor = Enumerable.Range(0, fit.VariableCount).
                Count(Function(i) fit.Uniquenesses(i) <= JointCovarianceGls.RelativeUniquenessFloor * fit.WorkingMatrix(i, i))
            values.Add(New Object() {"GLS uniquenesses at the lower bound", atFloor})
            values.Add(New Object() {"GLS selected spectral gap", gls.EigenGap})
            values.Add(New Object() {"GLS minimum tested free curvature", gls.MinimumFreeCurvature})
            values.Add(New Object() {"GLS minimum selected spectral gap", JointCovarianceGls.MinimumSelectedGap})
            values.Add(New Object() {"GLS free-curvature allowance", JointCovarianceGls.FreeCurvatureAllowance})
            values.Add(New Object() {"GLS sample condition estimate", gls.SampleConditionEstimate})
            values.Add(New Object() {"GLS starts attempted", gls.StartsAttempted})
            values.Add(New Object() {"GLS iteration cap per start", gls.MaximumIterationsPerStart})
            values.Add(New Object() {"GLS requested tolerance", gls.RequestedTolerance})
            values.Add(New Object() {"GLS effective projected-gradient tolerance", gls.EffectiveTolerance})
        End If
        Dim grid(values.Count, 1) As Object
        grid(0, 0) = "Measure"
        grid(0, 1) = "Value"
        For i = 0 To values.Count - 1
            grid(i + 1, 0) = values(i)(0)
            grid(i + 1, 1) = values(i)(1)
        Next
        Dim unused As Boolean
        BlankNonfinite(grid, unused, cancellation)
        Return CreateTable(StatusTableId, request.ResultsSheetName, grid)
    End Function

    Private Shared Function CommonCovariance(fit As FactorAnalysis, cancellation As CancellationToken) As OutputTableArtifact
        Dim matrix = fit.ImpliedCommonCovariance
        Dim names = fit.VariableNames
        Dim values(names.Length, names.Length) As Object
        values(0, 0) = "Variable"
        For i = 0 To names.Length - 1
            cancellation.ThrowIfCancellationRequested()
            values(i + 1, 0) = names(i)
            values(0, i + 1) = names(i)
            For j = 0 To names.Length - 1
                values(i + 1, j + 1) = matrix(i, j)
            Next
        Next
        Return CreateTable("factor-common", "Common Covariance Matrix", values)
    End Function

    Private Shared Function SourceSummary(input As FactorInputValidation, requestedRows As Integer, requestedColumns As Integer) As OutputTableArtifact
        Return CreateTable("factor-source", "Source and admitted dimensions", {
            {"Measure", "Value"},
            {"Source workbook", input.WorkbookDisplayName}, {"Source worksheet", input.WorksheetName}, {"Admitted range", input.SourceAddress},
            {"Requested worksheet rows", requestedRows}, {"Requested worksheet columns", requestedColumns},
            {"Admitted worksheet rows", input.SourceRows}, {"Admitted worksheet columns", input.SourceColumns},
            {"Headings", input.HasHeader}, {"Selected variables", input.SelectedColumns.Count},
            {"Retained observations", input.RetainedRows.Count}, {"Excluded observations", input.ExcludedRows.Count}})
    End Function

    Private Shared Sub AddSourceTables(artifacts As List(Of OutputArtifact), input As FactorInputValidation,
                                      projection As MultivariateFactorProjection, cancellation As CancellationToken)
        Dim firstRow = If(input.HasHeader, 1, 0)
        Dim rowCount = input.SourceRows - firstRow
        Dim names = input.SelectedColumns.Select(Function(column) column.Name).ToArray()
        Dim positions = input.SelectedColumns.Select(Function(column) column.SelectedColumn - 1).ToArray()
        Dim source = input.SourceFrame
        Dim original(rowCount - 1, positions.Length - 1) As Object
        Dim rowIds(rowCount - 1) As Integer
        Dim rowMap(rowCount, 1) As Object
        rowMap(0, 0) = "OriginalRow"
        rowMap(0, 1) = "Retained observation"
        Dim retained = projection.ActiveObservations.ToDictionary(Function(row) row.CoreRowId, Function(row) row.ActiveOrdinal)
        For i = 0 To rowCount - 1
            cancellation.ThrowIfCancellationRequested()
            Dim row = source.Rows(i + firstRow)
            Dim firstCell = row(positions(0))
            Dim rowId = If(firstCell.WorksheetRow > 0, firstCell.WorksheetRow, firstCell.SelectedRow)
            rowIds(i) = rowId
            rowMap(i + 1, 0) = rowId
            Dim ordinal As Integer
            If retained.TryGetValue(rowId, ordinal) Then rowMap(i + 1, 1) = ordinal
            For j = 0 To positions.Length - 1
                Dim cell = row(positions(j))
                If cell.Kind = SpreadsheetCellKind.Number Then original(i, j) = cell.NumberValue
            Next
        Next
        Dim data = MultivariateWorkflowPolicy.ClusterInputTable(original, names, rowIds, Nothing)
        artifacts.Add(CreateTable(DataTableId, projection.Request.DataSection.SheetName, data))
        artifacts.Add(CreateTable(RowsTableId, "Original and retained observations", rowMap))
    End Sub

    Private Shared Function CreateTable(id As String, title As String, values(,) As Object) As OutputTableArtifact
        Dim titled(values.GetLength(0), values.GetUpperBound(1)) As Object
        titled(0, 0) = title
        Array.Copy(values, 0, titled, values.GetLength(1), values.Length)
        Return New OutputTableArtifact(id, New ResultTableOutputModel(titled, titleRows:=1, headerTopRows:=1, headerLeftColumns:=1), title)
    End Function

    Private Shared Sub AddWarning(artifacts As List(Of OutputArtifact), code As String, message As String)
        artifacts.Add(New OutputDiagnosticArtifact("factor-warning-" & code, OutputDiagnosticSeverity.Warning, "factor." & code, message))
    End Sub

    Private Shared Sub AddPlots(artifacts As List(Of OutputArtifact), fit As FactorAnalysis, input As FactorInputValidation,
                                variance As OutputTableArtifact, pattern As OutputTableArtifact, cancellation As CancellationToken)
        Dim pct = MultivariatePlotGeometry.InitialFactorPercent(fit.InitialEigenvalues, fit.WorkingMatrix)
        Dim points = pct.Select(Function(value, i) New ChartPoint(i + 1, value))
        Dim series As New ChartSeries("initial-variance", "Initial eigenvalues (% of variance)", ChartSeriesRole.Fit,
                                     ChartConnection.Disconnected, ChartMarker.Point, points, cancellation:=cancellation)
        artifacts.Add(XY(ScreePlotId, "Factor scree plot", "Initial eigenvalues as percentages of the total working variance.",
            New ChartAxis(ChartScale.Linear, "Factor", minimum:=0, maximum:=pct.Length + 1,
                          majorUnit:=Math.Max(1.0, Math.Ceiling((pct.Length + 1.0) / 12.0))),
            New ChartAxis(ChartScale.Linear, "Explained variance (%)", minimum:=0), series,
            New ChartTableDependency(variance.Id, 3, 1, variance.RowCount, 3), cancellation))

        Const title As String = "Factor loadings"
        Dim matrix = fit.PatternMatrix
        Dim resolved = fit.IsNumericallyResolvedFactor(0) AndAlso fit.IsNumericallyResolvedFactor(1)
        If resolved Then
            Dim x = MultivariatePlotGeometry.Column(matrix, 0)
            Dim y = MultivariatePlotGeometry.Column(matrix, 1)
            Dim axes = MultivariatePlotGeometry.SymmetricAxes(x, y)
            Dim rotationPercent = MultivariatePlotGeometry.FactorPercent(matrix, fit.StructureMatrix, fit.WorkingMatrix)
            Dim coordinates = input.SelectedColumns.Select(Function(column, i) New ChartPoint(x(i), y(i),
                label:=column.Name, observationKey:="column-" & column.SelectedColumn.ToString(CultureInfo.InvariantCulture)))
            Dim loadings As New ChartSeries("pattern", "Variables", ChartSeriesRole.Observation,
                                           ChartConnection.Disconnected, ChartMarker.Point, coordinates, cancellation:=cancellation)
            artifacts.Add(XY(LoadingPlotId, title, "Variable coordinates from the first two columns of the rotated pattern matrix.",
                New ChartAxis(ChartScale.Linear, MultivariateChartPresentation.FactorCaption("Factor 1", rotationPercent(0)),
                              minimum:=axes.X.Min, maximum:=axes.X.Max, majorUnit:=axes.X.Scale),
                New ChartAxis(ChartScale.Linear, MultivariateChartPresentation.FactorCaption("Factor 2", rotationPercent(1)),
                              minimum:=axes.Y.Min, maximum:=axes.Y.Max, majorUnit:=axes.Y.Scale), loadings,
                New ChartTableDependency(pattern.Id, 3, 1, pattern.RowCount, 3), cancellation))
        Else
            artifacts.Add(Unavailable(LoadingPlotId, title, "Two numerically resolved retained factors are required for the loading plot.",
                                      ChartAvailability.ScientificUnavailable, cancellation))
        End If
        Dim eligible3D = resolved AndAlso fit.IsNumericallyResolvedFactor(2)
        artifacts.Add(Unavailable(Loading3DPlotId, "Factor loadings 3D",
            If(eligible3D, "Three-dimensional factor loading charts are available in Excel-DNA.",
               "Three numerically resolved retained factors are required for the 3D loading plot."),
            If(eligible3D, ChartAvailability.UnsupportedProjection, ChartAvailability.ScientificUnavailable), cancellation))
    End Sub

    Private Shared Function XY(id As String, title As String, description As String, x As ChartAxis, y As ChartAxis,
                               series As ChartSeries, dependency As ChartTableDependency, cancellation As CancellationToken) As OutputPlotArtifact
        Dim chart As New ChartDescription(id, id, id, title, title, title, description, ChartKind.XY, ChartAvailability.Available,
                                          x, y, {series}, dependencies:={dependency})
        Return New OutputPlotArtifact(id, id, title, OutputPlotData.FromPreparedXY(chart, cancellation), title, description)
    End Function

    Private Shared Function Unavailable(id As String, title As String, explanation As String, availability As ChartAvailability,
                                        cancellation As CancellationToken) As OutputPlotArtifact
        Dim chart As New ChartDescription(id, id, id, title, title, title, explanation, ChartKind.XY, availability,
                                          Nothing, Nothing, Nothing, diagnostic:=explanation)
        Return New OutputPlotArtifact(id, id, title, OutputPlotData.FromPreparedXY(chart, cancellation), title, explanation)
    End Function
End Class
