Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Multivariate

Public NotInheritable Class PcaReport
    Public Const ScorePlotId As String = "pca-scores"
    Public Const LoadingPlotId As String = "pca-loadings"
    Public Const ScreePlotId As String = "pca-scree"
    Public Const BiplotId As String = "pca-biplot"
    Public Const ScoreTableId As String = "pca-score-table"
    Public Const LoadingTableId As String = "pca-loading-table"
    Public Const ComponentTableId As String = "pca-component-table"
    Private Const SummaryId As String = "pca-summary"
    Private Const BasicScoreFields As Integer = 2
    Private Const ScoreFieldsWithRoles As Integer = 5
    Private Const VariableFields As Integer = 3
    Private Const FirstBodyRow As Integer = 2
    Private Const MaximumPlotPoints As Integer = 5000
    Private Const MaximumScoreGroups As Integer = 24

    Private Sub New()
    End Sub

    Friend Shared Function Create(fit As PcaFitResult, matrix As SpreadsheetMatrixInput, validation As SpreadsheetValidationReport,
                                  includePlots As Boolean, cancellation As CancellationToken) As OutputDocument
        Dim summary As Object(,) = {{"Measure", "Value"},
            {"Matrix", If(fit.Correlation, "Correlation", "Covariance")},
            {"Selection rule", fit.Extraction}, {"Requested count or cutoff", fit.ExtractionValue},
            {"Retained components", fit.RetainedCount}, {"Numerical rank", fit.NumericalRank},
            {"Complete observations", fit.ObservationCount}, {"Excluded observations", matrix.Source.RowCount - fit.ObservationCount},
            {"Variables", fit.VariableCount}, {"Source workbook", MultivariateSourcePresentation.WorkbookDisplayName(matrix.Source.WorkbookName)},
            {"Source worksheet", matrix.Source.WorksheetName}, {"Source range", matrix.Source.SourceAddress}}
        Dim artifacts As New List(Of OutputArtifact) From {
            Table(SummaryId, "Principal component analysis", summary), Components(fit),
            VariableMatrix(LoadingTableId, "Selected loadings (eigenvector coefficients)", matrix.Columns, fit.RetainedCount, AddressOf fit.Coefficient, cancellation),
            Variables(fit, matrix.Columns), AnalyzedMatrix(fit, matrix.Columns, cancellation),
            VariableMatrix("pca-eigenvector-table", "Full eigenvector basis", matrix.Columns, fit.VariableCount, AddressOf fit.Coefficient, cancellation),
            VariableMatrix("pca-correlation-table", "Variable–component correlations", matrix.Columns, fit.RetainedCount,
                Function(variable, component) fit.VariableComponentCorrelation(variable, component), cancellation),
            Scores(fit, matrix, cancellation)}

        If validation.HasWarnings Then
            Dim issues = validation.Issues.Where(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Warning).ToArray()
            Dim details = Grid(issues.Length, {"Selection row", "Worksheet row", "Worksheet column", "Reason", "Worksheet error", "Native error code"})
            Dim firstSelectedRow = matrix.Source.Rows(0)(0).SelectedRow
            For i = 0 To issues.Length - 1
                cancellation.ThrowIfCancellationRequested()
                Dim issue = issues(i)
                Dim rowIndex = issue.SelectedRow - firstSelectedRow
                Dim columnIndex = issue.SelectedColumn - 1
                details(i + 1, 0) = Coordinate(issue.SelectedRow)
                details(i + 1, 1) = Coordinate(issue.WorksheetRow)
                details(i + 1, 2) = Coordinate(issue.WorksheetColumn)
                details(i + 1, 3) = issue.Message
                If rowIndex >= 0 AndAlso rowIndex < matrix.Source.RowCount AndAlso columnIndex >= 0 AndAlso columnIndex < matrix.Source.ColumnCount Then
                    Dim cell = matrix.Source.Cell(rowIndex, columnIndex)
                    If cell.Kind = SpreadsheetCellKind.CellError Then
                        details(i + 1, 4) = cell.TextValue
                        details(i + 1, 5) = cell.NativeErrorCode
                    End If
                End If
            Next
            artifacts.Add(Table("pca-source-notes", "Source rows and input notes", details))
            Dim excluded = matrix.Source.RowCount - fit.ObservationCount
            If excluded > 0 Then artifacts.Add(New OutputDiagnosticArtifact("pca-row-exclusions", OutputDiagnosticSeverity.Warning,
                "pca.row-excluded", Number(excluded) & " source rows were excluded. See the input notes for affected rows.", "data"))
            If issues.Any(Function(issue) issue.Code = "pca.label-unavailable" OrElse issue.Code = "pca.group-unavailable") Then
                artifacts.Add(New OutputDiagnosticArtifact("pca-auxiliary-notes", OutputDiagnosticSeverity.Warning,
                "pca.auxiliary-unavailable", "Some selected labels or groups are unavailable. See the source input notes.", "data"))
            End If
        End If
        Dim result As New OutputDocument(artifacts)
        Return If(includePlots, ReprojectPlots(result, 1, 2, cancellation), result)
    End Function

    Public Shared Function RetainedComponentCount(output As OutputDocument) As Integer
        If output Is Nothing Then Throw New ArgumentNullException(NameOf(output))
        Return Math.Max(0, FindTable(output, LoadingTableId).ColumnCount - VariableFields)
    End Function

    '''''' <summary>Changes numeric axes in the retained report without invoking PCA again.</summary>
    Public Shared Function ReprojectPlots(output As OutputDocument, xComponent As Integer, yComponent As Integer,
                                          Optional cancellation As CancellationToken = Nothing) As OutputDocument
        Return ReprojectPlots(output, xComponent, yComponent, Nothing, cancellation)
    End Function

    ''' <summary>Shows the chosen biplot scaling in place of the loading-only plot within the chart allowance.</summary>
    Public Shared Function ReprojectPlots(output As OutputDocument, xComponent As Integer, yComponent As Integer,
                                          biplotScaling As Double?, cancellation As CancellationToken) As OutputDocument
        cancellation.ThrowIfCancellationRequested()
        If biplotScaling.HasValue AndAlso Not {0.0R, 0.5R, 1.0R}.Contains(biplotScaling.Value) Then
            Throw New ArgumentOutOfRangeException(NameOf(biplotScaling))
        End If
        Dim retained = RetainedComponentCount(output)
        Dim summary = FindTable(output, SummaryId).Model.Values
        Dim rank = Convert.ToInt32(summary(6, 1), CultureInfo.InvariantCulture)
        Dim componentTable = FindTable(output, ComponentTableId)
        Dim spectrum = componentTable.Model.Values
        Dim scree = ScreePlot(spectrum, cancellation)
        Dim score As OutputPlotArtifact
        Dim loadings As OutputPlotArtifact
        Dim reason As String = Nothing
        If retained < 2 Then
            reason = "Score and loading plots need two different retained components. This fit retained one."
        ElseIf xComponent < 1 OrElse yComponent < 1 OrElse xComponent = yComponent OrElse Math.Max(xComponent, yComponent) > retained Then
            reason = "Choose two different retained components to display this plot."
        ElseIf Math.Max(xComponent, yComponent) > rank Then
            reason = "The selected axes require two numerically resolved components. Tables retain the fitted coordinates."
        End If
        If reason IsNot Nothing Then
            score = Unavailable(ScorePlotId, "PCA scores", reason, ChartAvailability.ScientificUnavailable, cancellation)
            loadings = Unavailable(If(biplotScaling.HasValue, BiplotId, LoadingPlotId),
                If(biplotScaling.HasValue, "PCA biplot", "PCA loadings"), reason, ChartAvailability.ScientificUnavailable, cancellation)
        Else
            score = ScorePlot(FindTable(output, ScoreTableId), retained, spectrum, xComponent, yComponent, cancellation)
            Dim loadingTable = FindTable(output, LoadingTableId)
            loadings = LoadingPlot(loadingTable, spectrum, xComponent, yComponent, cancellation)
            If biplotScaling.HasValue Then
                loadings = Biplot(score, loadings, spectrum, xComponent, yComponent, biplotScaling.Value, cancellation)
            End If
        End If
        Return New OutputDocument(output.Artifacts.Where(Function(artifact) artifact.Id <> ScorePlotId AndAlso
            artifact.Id <> LoadingPlotId AndAlso artifact.Id <> ScreePlotId AndAlso artifact.Id <> BiplotId).Concat(New OutputArtifact() {score, loadings, scree}))
    End Function

    Private Shared Function Biplot(scoreArtifact As OutputPlotArtifact, loadingArtifact As OutputPlotArtifact,
                                   spectrum(,) As Object, xComponent As Integer, yComponent As Integer,
                                   scaling As Double, cancellation As CancellationToken) As OutputPlotArtifact
        Dim title = "PCA biplot (c = " & scaling.ToString("0.#", CultureInfo.InvariantCulture) & ")"
        Dim charts = ChartDocumentProjection.Capture("pca-biplot-input", {scoreArtifact, loadingArtifact}, cancellation).Charts
        Dim scores = charts(0), loadings = charts(1)
        If scores.Availability <> ChartAvailability.Available Then
            Return Unavailable(BiplotId, title, scores.Diagnostic, scores.Availability, cancellation)
        End If
        Dim variables = loadings.Series(0).Points
        Dim observations = scores.Series.SelectMany(Function(item) item.Points).ToArray()
        If scores.Series.Count + 2 > MaximumScoreGroups OrElse observations.Length + 4 * variables.Count - 1 > MaximumPlotPoints Then
            Return Unavailable(BiplotId, title, "The complete biplot exceeds the drawing limit. All fitted coordinates are retained.",
                ChartAvailability.TransportUnavailable, cancellation)
        End If

        Dim scoreCoordinates = Coordinates(observations)
        Dim loadingCoordinates = Coordinates(variables)
        Dim eigenvalues = {CDbl(spectrum(xComponent + FirstBodyRow - 1, 1)), CDbl(spectrum(yComponent + FirstBodyRow - 1, 1))}
        Dim scaled = MultivariatePlotGeometry.Biplot(scoreCoordinates, loadingCoordinates, eigenvalues,
            observations.Length, variables.Count, scaling)
        Dim scoreX = scaled.ScoreX, scoreY = scaled.ScoreY, loadingX = scaled.LoadingX, loadingY = scaled.LoadingY
        Dim result As New List(Of ChartSeries)
        Dim ordinal = 0
        For Each group In scores.Series
            Dim groupPoints As New List(Of ChartPoint)
            For Each point In group.Points
                cancellation.ThrowIfCancellationRequested()
                groupPoints.Add(New ChartPoint(scoreX(ordinal), scoreY(ordinal), label:=point.Label,
                    sourceRow:=point.SourceRow, observationKey:=point.ObservationKey))
                ordinal += 1
            Next
            result.Add(New ChartSeries(group.Id, group.Name, ChartSeriesRole.Observation,
                ChartConnection.Disconnected, ChartMarker.Point, groupPoints, colorKey:=group.ColorKey, cancellation:=cancellation))
        Next
        Dim rays As New List(Of ChartPoint)
        Dim tips As New List(Of ChartPoint)
        For i = 0 To variables.Count - 1
            cancellation.ThrowIfCancellationRequested()
            If i > 0 Then rays.Add(New ChartPoint(0.0R, Nothing))
            rays.Add(New ChartPoint(0.0R, 0.0R))
            rays.Add(New ChartPoint(loadingX(i), loadingY(i)))
            tips.Add(New ChartPoint(loadingX(i), loadingY(i), label:=variables(i).Label, observationKey:=variables(i).ObservationKey))
        Next
        Dim legend = result.Select(Function(item) New ChartLabel(item.Id, item.Name)).ToList()
        result.Add(New ChartSeries("loading-vectors", "Loading vectors", ChartSeriesRole.Fit,
            ChartConnection.Straight, ChartMarker.NoMarker, rays, color:=&H93591A, cancellation:=cancellation))
        result.Add(New ChartSeries("loading-tips", "Variables", ChartSeriesRole.Observation,
            ChartConnection.Disconnected, ChartMarker.Plus, tips, color:=&H93591A, cancellation:=cancellation))
        legend.Add(New ChartLabel("loading-tips", "Variables"))
        Dim description = "Scores and loading vectors for the selected components use the same physical units with biplot scaling c = " &
            scaling.ToString("0.#", CultureInfo.InvariantCulture) & ". Vectors start at zero."
        Dim chart As New ChartDescription(BiplotId, BiplotId, BiplotId, title, title, title, description, ChartKind.XY,
            ChartAvailability.Available, scores.XAxis, scores.YAxis, result, showLegend:=True, legend:=legend,
            dependencies:=scores.Dependencies.Concat(loadings.Dependencies))
        Return New OutputPlotArtifact(BiplotId, BiplotId, title, OutputPlotData.FromPreparedXY(chart, cancellation), title, description)
    End Function

    Private Shared Function Coordinates(points As IReadOnlyList(Of ChartPoint)) As Double(,)
        Dim result(points.Count - 1, 1) As Double
        For i = 0 To points.Count - 1
            result(i, 0) = points(i).X.Value
            result(i, 1) = points(i).Y.Value
        Next
        Return result
    End Function

    Private Shared Function CoordinatesAxis(spectrum(,) As Object, component As Integer, Optional minimum As Double? = Nothing,
                                            Optional maximum As Double? = Nothing) As ChartAxis
        Dim title = ComponentName(component) & " (" & CDbl(spectrum(component + FirstBodyRow - 1, 2)).ToString("G4", CultureInfo.InvariantCulture) & "%)"
        Return New ChartAxis(ChartScale.Linear, title, minimum:=minimum, maximum:=maximum)
    End Function

    Private Shared Function ScorePlot(table As OutputTableArtifact, retained As Integer, spectrum(,) As Object, x As Integer, y As Integer,
                                      cancellation As CancellationToken) As OutputPlotArtifact
        Const title As String = "PCA scores"
        If table.RowCount - FirstBodyRow > MaximumPlotPoints Then
            Return Unavailable(ScorePlotId, title, "The complete score plot exceeds the 5,000 point drawing limit. All fitted scores are retained.",
                               ChartAvailability.TransportUnavailable, cancellation)
        End If
        Dim data = table.Model.Values
        Dim groups As New Dictionary(Of Integer, List(Of ChartPoint))
        Dim captions As New Dictionary(Of Integer, String)
        Dim order As New List(Of Integer)
        Dim scoreFields = table.ColumnCount - retained
        Dim hasRoles = scoreFields = ScoreFieldsWithRoles
        Dim xColumn = scoreFields + x - 1
        Dim yColumn = scoreFields + y - 1
        For row = FirstBodyRow To data.GetUpperBound(0)
            cancellation.ThrowIfCancellationRequested()
            Dim key = If(hasRoles, Convert.ToInt32(data(row, 4), CultureInfo.InvariantCulture), 0)
            Dim points As List(Of ChartPoint) = Nothing
            If Not groups.TryGetValue(key, points) Then
                If order.Count >= MaximumScoreGroups Then Return Unavailable(ScorePlotId, title,
                    "The complete score plot exceeds the 24 group drawing limit. All fitted scores are retained.", ChartAvailability.TransportUnavailable, cancellation)
                order.Add(key)
                points = New List(Of ChartPoint)
                groups.Add(key, points)
                captions.Add(key, If(key = 0, "Observations", CStr(data(row, 3))))
            End If
            Dim selectedRow = CInt(data(row, 0))
            Dim physicalRow = If(data(row, 1) Is Nothing, CType(Nothing, Integer?), CInt(data(row, 1)))
            Dim location = If(physicalRow.HasValue, "Worksheet row " & Number(physicalRow.GetValueOrDefault()), "Selection row " & Number(selectedRow))
            Dim label = If(hasRoles, TryCast(data(row, 2), String), Nothing)
            Dim provenance = If(String.IsNullOrEmpty(label), location, label & " · " & location)
            points.Add(New ChartPoint(CDbl(data(row, xColumn)), CDbl(data(row, yColumn)), label:=provenance,
                                      sourceRow:=physicalRow, observationKey:="row-" & Number(selectedRow)))
        Next
        Dim series = order.Select(Function(key) New ChartSeries("scores-" & Number(key), captions(key), ChartSeriesRole.Observation,
            ChartConnection.Disconnected, ChartMarker.Point, groups(key), colorKey:="group-" & Number(key), cancellation:=cancellation)).ToArray()
        Dim legend = If(order.Count = 1 AndAlso order(0) = 0, Nothing, series.Select(Function(item) New ChartLabel(item.Id, item.Name)).ToArray())
        Return XY(ScorePlotId, title, "Fitted component scores. Each point identifies its original source row.",
                  CoordinatesAxis(spectrum, x), CoordinatesAxis(spectrum, y), series, legend,
                  New ChartTableDependency(ScoreTableId, FirstBodyRow + 1, 1, table.RowCount, Math.Max(xColumn, yColumn) + 1), cancellation)
    End Function

    Private Shared Function LoadingPlot(table As OutputTableArtifact, spectrum(,) As Object, x As Integer, y As Integer,
                                        cancellation As CancellationToken) As OutputPlotArtifact
        Const title As String = "PCA loadings"
        Dim data = table.Model.Values
        Dim points As New List(Of ChartPoint)
        Dim xColumn = VariableFields + x - 1
        Dim yColumn = VariableFields + y - 1
        For row = FirstBodyRow To data.GetUpperBound(0)
            cancellation.ThrowIfCancellationRequested()
            Dim selected = CInt(data(row, 0))
            Dim location = If(data(row, 1) Is Nothing, "Selection column " & Number(selected),
                "Worksheet column " & SpreadsheetRangeAddress.ColumnLetters(CInt(data(row, 1))))
            Dim label = CStr(data(row, 2)) & " · " & location
            points.Add(New ChartPoint(CDbl(data(row, xColumn)), CDbl(data(row, yColumn)), label:=label, observationKey:="column-" & Number(selected)))
        Next
        Dim series As New ChartSeries("loadings", "Variables", ChartSeriesRole.Observation, ChartConnection.Disconnected,
                                     ChartMarker.Point, points, cancellation:=cancellation)
        Return XY(LoadingPlotId, title, "Variable coordinates are eigenvector coefficients. Direction is relative to the origin.",
                  CoordinatesAxis(spectrum, x, -1.0R, 1.0R), CoordinatesAxis(spectrum, y, -1.0R, 1.0R), {series}, Nothing,
                  New ChartTableDependency(LoadingTableId, FirstBodyRow + 1, 1, table.RowCount, Math.Max(xColumn, yColumn) + 1), cancellation)
    End Function

    Private Shared Function ScreePlot(spectrum(,) As Object, cancellation As CancellationToken) As OutputPlotArtifact
        Dim points = Enumerable.Range(1, spectrum.GetLength(0) - FirstBodyRow).
            Select(Function(component) New ChartPoint(component, CDbl(spectrum(component + FirstBodyRow - 1, 2)))).ToArray()
        Dim series As New ChartSeries("explained-variance", "Explained variance", ChartSeriesRole.Fit,
            ChartConnection.Disconnected, ChartMarker.Point, points, cancellation:=cancellation)
        Return XY(ScreePlotId, "PCA scree plot", "Explained variance for the complete fitted spectrum, in descending component order.",
            New ChartAxis(ChartScale.Linear, "Component", minimum:=0.0R, maximum:=points.Length + 1.0R,
                          majorUnit:=Math.Max(1.0R, Math.Ceiling((points.Length + 1.0R) / 12.0R))),
            New ChartAxis(ChartScale.Linear, "Explained variance (%)", minimum:=0.0R), {series}, Nothing,
            New ChartTableDependency(ComponentTableId, FirstBodyRow + 1, 1, spectrum.GetLength(0), 3), cancellation)
    End Function

    Private Shared Function XY(id As String, title As String, description As String, x As ChartAxis, y As ChartAxis,
                               series As IEnumerable(Of ChartSeries), legend As IEnumerable(Of ChartLabel), dependency As ChartTableDependency,
                               cancellation As CancellationToken) As OutputPlotArtifact
        Dim chart As New ChartDescription(id, id, id, title, title, title, description, ChartKind.XY, ChartAvailability.Available,
                                          x, y, series, showLegend:=legend IsNot Nothing, legend:=legend, dependencies:={dependency})
        Return New OutputPlotArtifact(id, id, title, OutputPlotData.FromPreparedXY(chart, cancellation), title, description)
    End Function

    Private Shared Function Unavailable(id As String, title As String, explanation As String, availability As ChartAvailability,
                                        cancellation As CancellationToken) As OutputPlotArtifact
        Dim chart As New ChartDescription(id, id, id, title, title, title, explanation, ChartKind.XY, availability,
                                          Nothing, Nothing, Nothing, diagnostic:=explanation)
        Return New OutputPlotArtifact(id, id, title, OutputPlotData.FromPreparedXY(chart, cancellation), title, explanation)
    End Function

    Private Shared Function Components(fit As PcaFitResult) As OutputTableArtifact
        Dim values = Grid(fit.VariableCount, {"Component", "Eigenvalue", "Explained variance (%)", "Cumulative explained variance (%)", "Retained"})
        For k = 0 To fit.VariableCount - 1
            values(k + 1, 0) = k + 1
            values(k + 1, 1) = fit.Eigenvalues(k)
            values(k + 1, 2) = fit.ExplainedPercent(k)
            values(k + 1, 3) = fit.CumulativePercent(k)
            values(k + 1, 4) = k < fit.RetainedCount
        Next
        Return Table(ComponentTableId, "Component spectrum", values)
    End Function

    Private Shared Function Scores(fit As PcaFitResult, matrix As SpreadsheetMatrixInput, cancellation As CancellationToken) As OutputTableArtifact
        Dim hasRoles = matrix.Rows(0).Label IsNot Nothing OrElse matrix.Rows(0).Group IsNot Nothing
        Dim scoreFields = If(hasRoles, ScoreFieldsWithRoles, BasicScoreFields)
        Dim headings = If(hasRoles, {"Selection row", "Worksheet row", "Observation label", "Group", "Group number"},
                                    {"Selection row", "Worksheet row"})
        Dim values = Grid(fit.ObservationCount, headings.Concat(Enumerable.Range(1, fit.RetainedCount).Select(AddressOf ComponentName)))
        Dim groups As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
        For i = 0 To fit.ObservationCount - 1
            cancellation.ThrowIfCancellationRequested()
            Dim row = matrix.Rows(i)
            values(i + 1, 0) = row.SelectedRow
            values(i + 1, 1) = Coordinate(row.WorksheetRow)
            If row.Label IsNot Nothing AndAlso row.Label.Kind <> SpreadsheetCellKind.Blank AndAlso row.Label.Kind <> SpreadsheetCellKind.CellError Then
                values(i + 1, 2) = New SpreadsheetCategoryValue(row.Label.ToCellValue()).DisplayText
            End If
            Dim groupNumber = 0
            If row.Group IsNot Nothing Then
                Dim key = If(row.LabelLevel Is Nothing, "M", row.LabelLevel.Key)
                If Not groups.TryGetValue(key, groupNumber) Then
                    groupNumber = groups.Count + 1
                    groups.Add(key, groupNumber)
                End If
                values(i + 1, 3) = If(row.LabelLevel Is Nothing, "Ungrouped", row.LabelLevel.DisplayText)
            End If
            If hasRoles Then values(i + 1, 4) = groupNumber
            For k = 0 To fit.RetainedCount - 1
                values(i + 1, scoreFields + k) = fit.Score(i, k)
            Next
        Next
        Return Table(ScoreTableId, "Scores (reduced data)", values)
    End Function

    Private Shared Function Variables(fit As PcaFitResult, columns As IReadOnlyList(Of SpreadsheetFrameColumn)) As OutputTableArtifact
        Dim values = Grid(columns.Count, {"Selection column", "Worksheet column", "Variable", "Mean", "Sample standard deviation", "Scale applied"})
        For i = 0 To columns.Count - 1
            WriteVariable(values, i + 1, columns(i))
            values(i + 1, 3) = fit.Means(i)
            values(i + 1, 4) = fit.SampleScales(i)
            values(i + 1, 5) = If(fit.Correlation, fit.SampleScales(i), 1.0R)
        Next
        Return Table("pca-variable-table", "Variable centering and scaling", values)
    End Function

    Private Shared Function AnalyzedMatrix(fit As PcaFitResult, columns As IReadOnlyList(Of SpreadsheetFrameColumn),
                                           cancellation As CancellationToken) As OutputTableArtifact
        Dim values = Grid(columns.Count, New String() {"Selection column", "Worksheet column", "Variable"}.Concat(columns.Select(Function(column) column.Name)))
        For i = 0 To columns.Count - 1
            cancellation.ThrowIfCancellationRequested()
            WriteVariable(values, i + 1, columns(i))
            For j = 0 To columns.Count - 1
                values(i + 1, VariableFields + j) = fit.MatrixEntry(i, j)
            Next
        Next
        Return Table("pca-analyzed-matrix", If(fit.Correlation, "Correlation matrix", "Sample covariance matrix"), values)
    End Function

    Private Shared Function VariableMatrix(id As String, caption As String, columns As IReadOnlyList(Of SpreadsheetFrameColumn), componentCount As Integer,
                                           entry As Func(Of Integer, Integer, Double?), cancellation As CancellationToken) As OutputTableArtifact
        Dim values = Grid(columns.Count, New String() {"Selection column", "Worksheet column", "Variable"}.
            Concat(Enumerable.Range(1, componentCount).Select(AddressOf ComponentName)))
        For i = 0 To columns.Count - 1
            cancellation.ThrowIfCancellationRequested()
            WriteVariable(values, i + 1, columns(i))
            For k = 0 To componentCount - 1
                values(i + 1, VariableFields + k) = entry(i, k)
            Next
        Next
        Return Table(id, caption, values)
    End Function

    Private Shared Sub WriteVariable(values(,) As Object, row As Integer, column As SpreadsheetFrameColumn)
        values(row, 0) = column.SelectedColumn
        values(row, 1) = Coordinate(column.WorksheetColumn)
        values(row, 2) = column.Name
    End Sub

    Private Shared Function Grid(rows As Integer, headers As IEnumerable(Of String)) As Object(,)
        Dim columns = headers.ToArray()
        Dim values(rows, columns.Length - 1) As Object
        For i = 0 To columns.Length - 1
            values(0, i) = columns(i)
        Next
        Return values
    End Function

    Private Shared Function FindTable(output As OutputDocument, id As String) As OutputTableArtifact
        Dim table = output.Artifacts.OfType(Of OutputTableArtifact)().SingleOrDefault(Function(artifact) artifact.Id = id)
        If table Is Nothing Then Throw New ArgumentException("The complete PCA report is required.", NameOf(output))
        Return table
    End Function

    Private Shared Function Table(id As String, caption As String, values As Object(,)) As OutputTableArtifact
        Dim titled(values.GetLength(0), values.GetUpperBound(1)) As Object
        titled(0, 0) = caption
        Array.Copy(values, 0, titled, values.GetLength(1), values.Length)
        Return New OutputTableArtifact(id, New ResultTableOutputModel(titled, titleRows:=1, headerTopRows:=1), caption)
    End Function

    Private Shared Function Coordinate(value As Integer) As Object
        Return If(value = 0, Nothing, CObj(value))
    End Function

    Private Shared Function Number(value As Integer) As String
        Return value.ToString(CultureInfo.InvariantCulture)
    End Function

    Private Shared Function ComponentName(value As Integer) As String
        Return "PC" & Number(value)
    End Function
End Class
