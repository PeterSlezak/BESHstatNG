Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.Multivariate

Friend NotInheritable Class CorrespondenceReport
    Private Const UnavailableValue As String = "Unavailable"
    Private Const MaximumPlotPoints As Integer = 5000

    Private Sub New()
    End Sub

    Public Shared Function Create(input As PreparedCorrespondenceInput, projection As MultivariateComponentProjection, fit As CA,
                                  includePlots As Boolean, cancellation As CancellationToken,
                                  Optional compact As Boolean = False,
                                  Optional reportProgress As Action = Nothing) As OutputDocument
        Dim prefix = If(fit.IsMultiple, "mca", "ca")
        Dim inertia = fit.Eigenvalues.Sum()
        Dim artifacts As New List(Of OutputArtifact)
        Dim compactBytes As Long = 0
        Dim addTable As Action(Of OutputTableArtifact) =
            Sub(table)
                cancellation.ThrowIfCancellationRequested()
                Dim retained = If(compact, table.CompactForCorrespondence(cancellation), table)
                If compact Then
                    compactBytes += retained.CompactCells.Bytes
                    If compactBytes > CorrespondenceCellBuffer.MaximumBytes Then Throw New CorrespondenceReportCapacityException()
                    If artifacts.Count Mod 8 = 0 OrElse table.Id = "mca-indicator" Then reportProgress?.Invoke()
                End If
                artifacts.Add(retained)
            End Sub
        addTable(Summary(prefix, fit, input, inertia, fit.ResolvedFactorCount))
        Dim native = CoreResultSequence(fit, UnavailableValue, cancellation)
        If Not fit.IsMultiple Then
            native = {MultivariateComponentProjectionPolicy.CaContingencyTable(projection, input.Counts)}.Concat(native)
        End If
        Using tables = native.GetEnumerator()
            AddNativeTable(If(fit.IsMultiple, "mca-burt", "ca-counts"), tables, addTable)
            AddNativeTable(prefix & "-spectrum", tables, addTable)
            If Not fit.IsMultiple Then
                addTable(SourceRows(input))
                addTable(SourceColumns(input))
                AddPointTables(tables, addTable, "ca-row", fit.FactorCount)
            Else
                addTable(SourceCategories(input, projection, fit))
            End If
            Dim columnPrefix = If(fit.IsMultiple, "mca-category", "ca-column")
            AddPointTables(tables, addTable, columnPrefix, fit.FactorCount)
            If tables.MoveNext() Then Throw New InvalidOperationException("Unexpected correspondence report section.")
        End Using

        If fit.IsMultiple Then addTable(McaData(input, fit, cancellation))
        If input.Validation.HasWarnings Then
            Dim count = input.Validation.Issues.Where(Function(issue) issue.Code = "mca.row-excluded").Count()
            artifacts.Add(New OutputDiagnosticArtifact("mca-exclusions", OutputDiagnosticSeverity.Warning, "mca.rows-excluded",
                Number(count) & " incomplete observations were excluded. See the input notes for affected rows.", "data"))
            addTable(InputNotes(input, cancellation))
        End If
        If includePlots Then
            Dim byId = artifacts.OfType(Of OutputTableArtifact)().ToDictionary(Function(table) table.Id, StringComparer.Ordinal)
            For Each binding In projection.PlotData
                cancellation.ThrowIfCancellationRequested()
                artifacts.Add(Plot(input, projection, fit, binding, byId, cancellation))
                If compact Then reportProgress?.Invoke()
            Next
        End If
        Return New OutputDocument(artifacts)
    End Function

    ' Presents the fitted diagnostics while retaining the native table structure and stored axes.
    Friend Shared Function CoreResultTables(fit As CA, unavailable As String,
                                            Optional cancellation As CancellationToken = Nothing) As List(Of ResultTable)
        Return CoreResultSequence(fit, unavailable, cancellation).ToList()
    End Function

    Private Shared Iterator Function CoreResultSequence(fit As CA, unavailable As String,
                                                         cancellation As CancellationToken) As IEnumerable(Of ResultTable)
        Dim index = 0
        Dim spectrumIndex = If(fit.IsMultiple, 1, 0)
        Dim rank = fit.ResolvedFactorCount
        Dim hasInertia = fit.Eigenvalues.Sum() > 0.0R
        For Each table In fit.EnumerateResultTables()
            cancellation.ThrowIfCancellationRequested()
            If index = spectrumIndex Then
                table.TransformBody(
                    Function(row, column, value)
                        If column >= 2 AndAlso Not hasInertia Then Return unavailable
                        If column = 2 AndAlso row >= rank AndAlso fit.Eigenvalues(row) > 0.0R Then Return unavailable
                        Return FiniteCell(value, unavailable)
                    End Function, cancellation)
            ElseIf index > spectrumIndex Then
                Dim pointSection = index - spectrumIndex - 1
                Dim sectionSize = fit.FactorCount + 1
                Dim axis = pointSection Mod sectionSize - 1
                Dim distance = If(Not fit.IsMultiple AndAlso pointSection < sectionSize, fit.RowDistance, fit.ColDistance)
                If axis < 0 Then
                    table.TransformBody(
                        Function(row, column, value)
                            If column = 0 AndAlso (distance(row) <= 0.0R OrElse rank = 0) Then Return unavailable
                            Return FiniteCell(value, unavailable)
                        End Function, cancellation)
                Else
                    Dim resolved = axis < rank
                    table.TransformBody(
                        Function(row, column, value)
                            If (column = 1 OrElse column = 3) AndAlso (distance(row) <= 0.0R OrElse Not resolved) Then Return unavailable
                            If column = 2 AndAlso Not resolved Then Return unavailable
                            Return FiniteCell(value, unavailable)
                        End Function, cancellation)
                End If
            End If
            Yield table
            index += 1
        Next
    End Function

    Private Shared Function FiniteCell(value As Object, unavailable As String) As Object
        If TypeOf value Is Double Then
            Dim number = CDbl(value)
            If Double.IsNaN(number) OrElse Double.IsInfinity(number) Then Return unavailable
        End If
        Return value
    End Function

    Private Shared Function Summary(prefix As String, fit As CA, input As PreparedCorrespondenceInput,
                                    inertia As Double, rank As Integer) As OutputTableArtifact
        Dim values As Object(,) = {
            {"Analysis", If(fit.IsMultiple, "Multiple correspondence analysis (indicator)", "Correspondence analysis")},
            {"Source workbook", MultivariateSourcePresentation.WorkbookDisplayName(input.Source.WorkbookName)},
            {"Source worksheet", input.Source.WorksheetName}, {"Source range", input.Source.SourceAddress},
            {"Retained " & If(fit.IsMultiple, "observations", "count rows"), input.Rows.Length},
            {If(fit.IsMultiple, "Variables", "Count columns"), input.Columns.Length},
            {If(fit.IsMultiple, "Indicator total", "Grand total"), input.GrandTotal},
            {"Stored axes", fit.FactorCount}, {"Resolved axes", rank}, {"Total inertia", inertia}}
        If fit.IsMultiple Then Return TitledTable(prefix & "-summary", "Multiple correspondence analysis", values)
        Dim extended(values.GetLength(0), 1) As Object
        Array.Copy(values, extended, values.Length)
        extended(values.GetLength(0), 0) = "Pearson chi-square"
        extended(values.GetLength(0), 1) = input.GrandTotal * inertia
        Return TitledTable(prefix & "-summary", "Correspondence analysis", extended)
    End Function

    Private Shared Sub AddPointTables(tables As IEnumerator(Of ResultTable), addTable As Action(Of OutputTableArtifact),
                                      prefix As String, count As Integer)
        AddNativeTable(prefix & "-profile", tables, addTable)
        For axis = 0 To count - 1
            AddNativeTable(prefix & "-axis-" & Number(axis + 1), tables, addTable)
        Next
    End Sub

    Private Shared Sub AddNativeTable(id As String, tables As IEnumerator(Of ResultTable),
                                      addTable As Action(Of OutputTableArtifact))
        If Not tables.MoveNext() Then Throw New InvalidOperationException("Missing correspondence report section.")
        Dim model = tables.Current.ToOutputModel()
        addTable(New OutputTableArtifact(id, model, CStr(model.Values(0, 0))))
    End Sub

    Private Shared Function SourceRows(input As PreparedCorrespondenceInput) As OutputTableArtifact
        Dim values = Grid(input.Rows.Length, {"Point key", "Selection row", "Worksheet row", "Row name"})
        For row = 0 To input.Rows.Length - 1
            Dim cell = input.SourceRow(row)
            values(row + 1, 0) = RowKey(cell)
            values(row + 1, 1) = cell.SelectedRow
            values(row + 1, 2) = Coordinate(cell.WorksheetRow)
            values(row + 1, 3) = input.RowLabels(row)
        Next
        Return TitledTable("ca-row-source", "Count row source", values, headerTopRows:=1)
    End Function

    Private Shared Function SourceColumns(input As PreparedCorrespondenceInput) As OutputTableArtifact
        Dim values = Grid(input.Columns.Length, {"Point key", "Selection column", "Worksheet column", "Column name"})
        For index = 0 To input.Columns.Length - 1
            Dim column = input.Columns(index)
            values(index + 1, 0) = ColumnKey(column)
            values(index + 1, 1) = column.SelectedColumn
            values(index + 1, 2) = Coordinate(column.WorksheetColumn)
            values(index + 1, 3) = column.Name
        Next
        Return TitledTable("ca-column-source", "Count column source", values, headerTopRows:=1)
    End Function

    Private Shared Function SourceCategories(input As PreparedCorrespondenceInput, projection As MultivariateComponentProjection,
                                             fit As CA) As OutputTableArtifact
        Dim categories = projection.Axis(MultivariateSemanticAxis.Categories).Items
        Dim values = Grid(categories.Count, {"Point key", "Selection column", "Worksheet column", "Variable", "Category"})
        For index = 0 To categories.Count - 1
            Dim item = categories(index)
            Dim column = input.Columns(item.SourcePosition.Value)
            values(index + 1, 0) = CategoryKey(item)
            values(index + 1, 1) = column.SelectedColumn
            values(index + 1, 2) = Coordinate(column.WorksheetColumn)
            values(index + 1, 3) = fit.BurtVarNames(index)
            values(index + 1, 4) = item.Name
        Next
        Return TitledTable("mca-category-source", "Category source", values, headerTopRows:=1)
    End Function

    Private Shared Function McaData(input As PreparedCorrespondenceInput, fit As CA,
                                    cancellation As CancellationToken) As OutputTableArtifact
        Const leadingFields As Integer = 2
        Dim rawColumns = input.Columns.Length
        Dim categories = fit.ColumNames
        Dim variables = fit.BurtVarNames
        Dim indicator = fit.DesignMatrix
        Dim values(input.Rows.Length + 1, leadingFields + rawColumns + categories.Length - 1) As Object
        values(0, 0) = "Selection row"
        values(0, 1) = "Worksheet row"
        For column = 0 To rawColumns - 1
            values(0, leadingFields + column) = input.Columns(column).Name
        Next
        For category = 0 To categories.Length - 1
            values(0, leadingFields + rawColumns + category) = variables(category)
            values(1, leadingFields + rawColumns + category) = categories(category)
        Next
        For row = 0 To input.Rows.Length - 1
            cancellation.ThrowIfCancellationRequested()
            Dim cell = input.SourceRow(row)
            values(row + 2, 0) = cell.SelectedRow
            values(row + 2, 1) = Coordinate(cell.WorksheetRow)
            For column = 0 To rawColumns - 1
                Dim original = input.Source.Cell(input.Rows(row), column)
                Select Case original.Kind
                    Case SpreadsheetCellKind.Number : values(row + 2, leadingFields + column) = original.NumberValue
                    Case SpreadsheetCellKind.Bool : values(row + 2, leadingFields + column) = original.BooleanValue
                    Case Else : values(row + 2, leadingFields + column) = original.TextValue
                End Select
            Next
            For category = 0 To categories.Length - 1
                values(row + 2, leadingFields + rawColumns + category) = indicator(row, category)
            Next
        Next
        Return TitledTable("mca-indicator", "Retained observations and indicator design", values, headerTopRows:=2)
    End Function

    Private Shared Function InputNotes(input As PreparedCorrespondenceInput, cancellation As CancellationToken) As OutputTableArtifact
        Dim issues = input.Validation.Issues.Where(Function(issue) issue.Code = "mca.row-excluded").ToArray()
        Dim values = Grid(issues.Length, {"Selection row", "Worksheet row", "Worksheet column", "Reason", "Cell error", "Native error code"})
        For i = 0 To issues.Length - 1
            cancellation.ThrowIfCancellationRequested()
            Dim issue = issues(i)
            Dim cell = input.Source.Cell(issue.SelectedRow - 1, issue.SelectedColumn - 1)
            values(i + 1, 0) = issue.SelectedRow
            values(i + 1, 1) = Coordinate(issue.WorksheetRow)
            values(i + 1, 2) = Coordinate(issue.WorksheetColumn)
            values(i + 1, 3) = issue.Message
            If cell.Kind = SpreadsheetCellKind.CellError Then
                values(i + 1, 4) = cell.TextValue
                values(i + 1, 5) = cell.NativeErrorCode
            End If
        Next
        Return TitledTable("mca-source-notes", "Source rows and input notes", values, headerTopRows:=1)
    End Function

    Private Shared Function Plot(input As PreparedCorrespondenceInput, projection As MultivariateComponentProjection, fit As CA,
                                 binding As MultivariatePlotDataProjection, tables As IReadOnlyDictionary(Of String, OutputTableArtifact),
                                 cancellation As CancellationToken) As OutputPlotArtifact
        Dim request = binding.Request
        Dim map = request.Kind = MultivariatePlotKind.Correspondence
        Dim prefix = If(fit.IsMultiple, "mca-category", If(request.RowContribution, "ca-row", "ca-column"))
        Dim id = If(map, If(fit.IsMultiple, "mca-map", "ca-map"), prefix & "-contribution-" & Number(request.Axis + 1))
        Dim title = If(map, MultivariateChartPresentation.CorrespondenceTitle,
            MultivariateChartPresentation.ContributionTitle(request.Axis) & If(request.RowContribution, " (Rows)", " (Columns)"))
        Dim kind = If(map, ChartKind.XY, ChartKind.Categorical)
        Dim reason As String = Nothing
        Dim diagnostic = MultivariateChartPresentation.CorrespondencePlotDiagnostic(request, fit, binding, reason, title)
        If diagnostic.Length > 0 Then
            Return PlotArtifact(New ChartDescription(id, id, id, title, title, title, diagnostic, kind,
                ChartAvailability.ScientificUnavailable, Nothing, Nothing, Nothing, diagnostic:=diagnostic,
                warnings:={New ChartLabel(reason, diagnostic)}), cancellation)
        End If
        Dim count = If(map, fit.ColMass.Length + If(fit.IsMultiple, 0, fit.RowMass.Length) + 4,
            If(request.RowContribution, fit.RowMass.Length, fit.ColMass.Length))
        If count > MaximumPlotPoints Then
            diagnostic = title & " unavailable: the complete plot exceeds the 5,000 point drawing limit."
            Return PlotArtifact(New ChartDescription(id, id, id, title, title, title, diagnostic, kind,
                ChartAvailability.TransportUnavailable, Nothing, Nothing, Nothing, diagnostic:=diagnostic,
                warnings:={New ChartLabel("correspondence.plot-capacity", diagnostic)}), cancellation)
        End If
        If map Then Return MapPlot(id, title, input, projection, fit, tables, cancellation)
        Return ContributionPlot(id, title, prefix, binding, input, projection, fit, tables, cancellation)
    End Function

    Private Shared Function MapPlot(id As String, title As String, input As PreparedCorrespondenceInput,
                                    projection As MultivariateComponentProjection, fit As CA,
                                    tables As IReadOnlyDictionary(Of String, OutputTableArtifact), cancellation As CancellationToken) As OutputPlotArtifact
        Dim series As New List(Of ChartSeries)
        Dim dependencies As New List(Of ChartTableDependency)
        Dim columnPrefix = If(fit.IsMultiple, "mca-category", "ca-column")
        series.Add(MapSeries(input, projection, fit, False, cancellation))
        dependencies.Add(Dependency(tables(columnPrefix & "-axis-1")))
        dependencies.Add(Dependency(tables(columnPrefix & "-axis-2")))
        If Not fit.IsMultiple Then
            series.Add(MapSeries(input, projection, fit, True, cancellation))
            dependencies.Add(Dependency(tables("ca-row-axis-1")))
            dependencies.Add(Dependency(tables("ca-row-axis-2")))
        End If
        Dim axes = MultivariatePlotGeometry.CorrespondenceAxes(fit)
        Dim percent = fit.Percents
        Dim x = MapAxis(axes.X, percent(0, 0), 1)
        Dim y = MapAxis(axes.Y, percent(1, 0), 2)
        Dim description = If(fit.IsMultiple,
            "Category principal coordinates from the indicator fit. Distances describe profiles within the category point set.",
            "Row and column principal coordinates. Interpret profile distances within each corresponding point set.")
        Dim legend = If(fit.IsMultiple, Nothing, series.Select(Function(item) New ChartLabel(item.Id, item.Name)).ToArray())
        series.Add(New ChartSeries("y-zero", MultivariateChartPresentation.YZeroName, ChartSeriesRole.Reference,
            ChartConnection.Straight, ChartMarker.NoMarker, {New ChartPoint(x.Minimum, 0), New ChartPoint(x.Maximum, 0)}, color:=0))
        series.Add(New ChartSeries("x-zero", MultivariateChartPresentation.XZeroName, ChartSeriesRole.Reference,
            ChartConnection.Straight, ChartMarker.NoMarker, {New ChartPoint(0, y.Minimum), New ChartPoint(0, y.Maximum)}, color:=0))
        Return PlotArtifact(New ChartDescription(id, id, id, title, title, title, description, ChartKind.XY,
            ChartAvailability.Available, x, y, series, showLegend:=Not fit.IsMultiple, legend:=legend, dependencies:=dependencies), cancellation)
    End Function

    Private Shared Function MapAxis(scale As ChartAxisScaleResult, percent As Double, axis As Integer) As ChartAxis
        Return New ChartAxis(ChartScale.Linear, MultivariateChartPresentation.CorrespondenceCaption(percent, axis),
            minimum:=Math.Min(scale.Min, 0.0R), maximum:=Math.Max(scale.Max, 0.0R), majorUnit:=scale.Scale)
    End Function

    Private Shared Function MapSeries(input As PreparedCorrespondenceInput, projection As MultivariateComponentProjection, fit As CA,
                                      row As Boolean, cancellation As CancellationToken) As ChartSeries
        Dim series = MultivariateChartPresentation.CorrespondenceSeries(fit, row)
        Dim x = series.XValues, y = series.YValues
        Dim labels = fit.PlotLabels(row, Nothing)
        Dim points As New List(Of ChartPoint)
        For i = 0 To x.Length - 1
            cancellation.ThrowIfCancellationRequested()
            points.Add(New ChartPoint(x(i), y(i), label:=labels(i), sourceRow:=PlotSourceRow(input, row, i),
                observationKey:=PointKey(input, projection, fit.IsMultiple, row, i)))
        Next
        Return New ChartSeries(If(row, "rows", "columns"), series.Name, ChartSeriesRole.Observation,
            ChartConnection.Disconnected, If(row, ChartMarker.Diamond, ChartMarker.Point), points,
            color:=If(row, &HC00000, &H275897), cancellation:=cancellation)
    End Function

    Private Shared Function ContributionPlot(id As String, title As String, prefix As String, binding As MultivariatePlotDataProjection,
                                             input As PreparedCorrespondenceInput, projection As MultivariateComponentProjection, fit As CA,
                                             tables As IReadOnlyDictionary(Of String, OutputTableArtifact),
                                             cancellation As CancellationToken) As OutputPlotArtifact
        Dim request = binding.Request
        Dim row = request.RowContribution
        Dim contributions = MultivariatePlotGeometry.Contribution(fit, request.Axis, row)
        Dim labels = fit.PlotLabels(row, Nothing)
        Dim categories As New List(Of ChartLabel)
        Dim points As New List(Of ChartPoint)
        For i = 0 To contributions.Length - 1
            cancellation.ThrowIfCancellationRequested()
            Dim key = PointKey(input, projection, fit.IsMultiple, row, i)
            categories.Add(New ChartLabel(key, labels(i)))
            points.Add(New ChartPoint(Nothing, contributions(i), categoryKey:=key,
                sourceRow:=PlotSourceRow(input, row, i), observationKey:=key))
        Next
        Dim axisDependency = Dependency(tables(prefix & "-axis-" & Number(request.Axis + 1)))
        Dim series As New ChartSeries("contribution", MultivariateChartPresentation.ContributionAxisTitle,
            ChartSeriesRole.Unspecified, ChartConnection.CategoryColumns, ChartMarker.NoMarker, points, cancellation:=cancellation)
        Dim description = "Unsigned fractions of the inertia of the selected axis, in the same point order as the correspondence report."
        Return PlotArtifact(New ChartDescription(id, id, id, title, title, title, description, ChartKind.Categorical,
            ChartAvailability.Available, New ChartAxis(ChartScale.Categories, If(fit.IsMultiple, "Category", If(row, "Rows", "Columns")),
                categories:=categories), New ChartAxis(ChartScale.Linear, MultivariateChartPresentation.ContributionAxisTitle, minimum:=0.0R),
            {series}, dependencies:={axisDependency}), cancellation)
    End Function

    Private Shared Function PlotArtifact(chart As ChartDescription, cancellation As CancellationToken) As OutputPlotArtifact
        Dim data = If(chart.Kind = ChartKind.XY, OutputPlotData.FromPreparedXY(chart, cancellation),
            OutputPlotData.FromPreparedCategorical(chart, cancellation))
        Return New OutputPlotArtifact(chart.ArtifactId, chart.ReferenceKey, chart.Purpose, data, chart.Caption, chart.Description)
    End Function

    Private Shared Function PlotSourceRow(input As PreparedCorrespondenceInput, row As Boolean, index As Integer) As Integer?
        If Not row Then Return Nothing
        Dim physical = input.SourceRow(index).WorksheetRow
        Return If(physical > 0, CType(physical, Integer?), Nothing)
    End Function

    Private Shared Function PointKey(input As PreparedCorrespondenceInput, projection As MultivariateComponentProjection,
                                     multiple As Boolean, row As Boolean, index As Integer) As String
        If multiple Then Return CategoryKey(projection.Axis(MultivariateSemanticAxis.Categories).Items(index))
        Return If(row, RowKey(input.SourceRow(index)), ColumnKey(input.Columns(index)))
    End Function

    Friend Shared Function ColumnKey(column As SpreadsheetFrameColumn) As String
        Return "column-" & Number(column.SelectedColumn)
    End Function

    Private Shared Function RowKey(cell As SpreadsheetFrameCell) As String
        Return "row-" & Number(cell.SelectedRow)
    End Function

    Private Shared Function CategoryKey(item As MultivariateAxisItem) As String
        Return item.SourceKey & "-level-" & Number(item.ResultIndex + 1)
    End Function

    Private Shared Function Dependency(table As OutputTableArtifact) As ChartTableDependency
        Return New ChartTableDependency(table.Id, table.TitleRows + table.HeaderTopRows + 1, 1,
            table.RowCount, table.ColumnCount)
    End Function

    Private Shared Function TitledTable(id As String, title As String, values As Object(,),
                                        Optional headerTopRows As Integer = 0) As OutputTableArtifact
        Dim titled(values.GetLength(0), values.GetUpperBound(1)) As Object
        titled(0, 0) = title
        Array.Copy(values, 0, titled, values.GetLength(1), values.Length)
        Return New OutputTableArtifact(id, New ResultTableOutputModel(titled, titleRows:=1, headerTopRows:=headerTopRows), title)
    End Function

    Private Shared Function Grid(rows As Integer, headers As String()) As Object(,)
        Dim values(rows, headers.Length - 1) As Object
        For column = 0 To headers.Length - 1
            values(0, column) = headers(column)
        Next
        Return values
    End Function

    Private Shared Function Coordinate(value As Integer) As Object
        Return If(value = 0, Nothing, CObj(value))
    End Function

    Private Shared Function Number(value As Integer) As String
        Return CorrespondenceApplicationService.Number(value)
    End Function
End Class
