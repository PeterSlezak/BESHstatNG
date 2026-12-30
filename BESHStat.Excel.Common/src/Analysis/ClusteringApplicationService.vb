Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Multivariate

Public NotInheritable Class ClusteringAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Property Hierarchical As Boolean
    Public Property Header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Required
    Public Property HasLabels As Boolean
    Public Property RequestedObservationRows As Integer
    Public Property Variables As Integer()
    Public Property Clusters As Integer = 3
    Public Property Standardization As ClusterStandardizationMode
    Public Property Missing As ClusterMissingValuePolicy
    Public Property Initialization As KMeansInitializationMethod = KMeansInitializationMethod.KMeansPlusPlus
    Public Property Starts As Integer = 10
    Public Property MaximumIterations As Integer = 100
    Public Property Tolerance As Double = 0.000001
    Public Property EmptyCluster As EmptyClusterHandlingStrategy = EmptyClusterHandlingStrategy.FarthestObservation
    Public Property ReportedDistance As KMeansDistanceMetric = KMeansDistanceMetric.SquaredEuclidean
    Public Property Seed As Integer = Integer.MinValue
    Public Property Linkage As HierarchicalLinkageMethod = HierarchicalLinkageMethod.Ward
    Public Property Distance As HierarchicalDistanceMetric = HierarchicalDistanceMetric.SquaredEuclidean
    Public Property MinkowskiPower As Double = 2
    Public Property Cut As HierarchicalMembershipDisplayMode
    Public Property CutHeight As Double
    Public Property Plot As Boolean = True
    Public Property HeightMode As DendrogramHeightMode = DendrogramHeightMode.MergeDistance
    Public Property Orientation As DendrogramOrientation
    Public Property LabelMode As DendrogramLabelMode = DendrogramLabelMode.DataLabels

    Public ReadOnly Property UsesCenters As Boolean
        Get
            Return Not Hierarchical AndAlso Initialization = KMeansInitializationMethod.UserSpecifiedCenters
        End Get
    End Property

    Friend Function Copy() As ClusteringAnalysisOptions
        Dim snapshot = DirectCast(MemberwiseClone(), ClusteringAnalysisOptions)
        If Variables IsNot Nothing Then snapshot.Variables = DirectCast(Variables.Clone(), Integer())
        Return snapshot
    End Function
End Class

Public NotInheritable Class ClusteringAnalysisResult
    Friend Sub New(projection As MultivariateClusteringProjection, output As OutputDocument,
                   kMeans As KMeansClusterResult, hierarchical As HierarchicalClusterResult)
        Me.Projection = projection
        Me.Output = output
        Me.KMeans = kMeans
        Me.Hierarchical = hierarchical
    End Sub

    Public ReadOnly Property Projection As MultivariateClusteringProjection
    Public ReadOnly Property Output As OutputDocument
    Public ReadOnly Property KMeans As KMeansClusterResult
    Public ReadOnly Property Hierarchical As HierarchicalClusterResult
End Class

Friend NotInheritable Class PreparedClusteringInput
    Public Property Frame As SpreadsheetRectangularDataFrameInput
    Public Property LabelFrame As SpreadsheetRectangularDataFrameInput
    Public Property CentersFrame As SpreadsheetRectangularDataFrameInput
    Public Property Intent As MultivariateInputIntent
    Public Property Data As Double(,)
    Public Property Original As Object(,)
    Public Property Centers As Double(,)
    Public Property MissingColumns As String()
    Public Property FirstRow As Integer
    Public Property Variables As Integer()
End Class

Public NotInheritable Class ClusteringApplicationService
    ' Keep the original cubic merge-work and distance-storage admission policy after
    ' optimizing the pair-update solver. These conservative limits retain the same admitted samples.
    Private Const MaximumDistanceBytes As Double = 64 * 1024 * 1024
    Private Const MaximumHierarchyWork As Double = 80000000
    Private Const MaximumKMeansWork As Double = 250000000
    Private Const MaximumRetainedPositions As Long = 450000
    Private Const MaximumIssues As Integer = 32

    Private Sub New()
    End Sub

    Public Shared Function Validate(input As SpreadsheetRangeSetData, options As ClusteringAnalysisOptions,
                                    Optional cancellation As CancellationToken = Nothing) As SpreadsheetValidationReport
        Try
            Prepare(input, options.Copy(), cancellation, materialize:=False)
            Return New SpreadsheetValidationReport(Array.Empty(Of SpreadsheetValidationIssue)())
        Catch ex As SpreadsheetInputValidationException
            Return ex.Report
        End Try
    End Function

    Public Shared Function Run(input As SpreadsheetRangeSetData, options As ClusteringAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As ClusteringAnalysisResult
        Return Run(input, options, If(options Is Nothing, False, options.Hierarchical), cancellation)
    End Function

    ''' <summary>Runs clustering with optional cumulative completed fit units for hierarchical models.</summary>
    Public Shared Function Run(input As SpreadsheetRangeSetData, options As ClusteringAnalysisOptions,
                               cancellation As CancellationToken, completedFitUnits As Action(Of Integer)) As ClusteringAnalysisResult
        Return Run(input, options, If(options Is Nothing, False, options.Hierarchical), cancellation, completedFitUnits)
    End Function

    Friend Shared Function Run(input As SpreadsheetRangeSetData, options As ClusteringAnalysisOptions,
                               hierarchical As Boolean, cancellation As CancellationToken) As ClusteringAnalysisResult
        Return Run(input, options, hierarchical, cancellation, Nothing)
    End Function

    Friend Shared Function Run(input As SpreadsheetRangeSetData, options As ClusteringAnalysisOptions,
                                hierarchical As Boolean, cancellation As CancellationToken,
                                completedFitUnits As Action(Of Integer)) As ClusteringAnalysisResult
        Dim selected = If(options?.Copy(), New ClusteringAnalysisOptions With {.Hierarchical = hierarchical})
        If selected.Hierarchical <> hierarchical Then Reject("clustering.options", "The options do not match this clustering method.", "options")
        Dim prepared = Prepare(input, selected, cancellation, materialize:=True)
        Dim projection As MultivariateClusteringProjection
        Dim km As KMeansClusterResult = Nothing
        Dim hc As HierarchicalClusterResult = Nothing
        Dim raw As Object(,)
        Dim cut As New MultivariateClusterCutRequest(selected.Cut, selected.Clusters, selected.CutHeight)
        If hierarchical Then
            Dim request As New MultivariateHierarchicalRequest(prepared.Intent, New MultivariateHierarchicalOptions With {
                .Linkage = selected.Linkage, .Distance = selected.Distance, .MinkowskiPower = selected.MinkowskiPower,
                .Standardization = selected.Standardization, .Missing = selected.Missing})
            Dim model As New HierarchicalClustering()
            model.dataInputs(prepared.Data, prepared.Intent.RowLabels, prepared.Intent.VariableNames)
            request.Configure(model)
            FitHierarchical(model, request, cancellation, completedFitUnits)
            cut.Configure(model)
            hc = model.Result
            projection = MultivariateClusteringProjectionPolicy.Hierarchical(request, cut, hc, model.wrapResults())
            raw = request.DataTable(prepared.Original)
        Else
            Dim centers = If(prepared.Centers Is Nothing, Nothing,
                             New MultivariateStartingCentersIntent(selected.Clusters, prepared.Data.GetLength(1)))
            Dim request As New MultivariateKMeansRequest(prepared.Intent, New MultivariateKMeansOptions With {
                .Clusters = selected.Clusters, .Initialization = selected.Initialization, .Starts = selected.Starts,
                .MaximumIterations = selected.MaximumIterations, .Tolerance = selected.Tolerance, .Distance = selected.ReportedDistance,
                .Standardization = selected.Standardization, .Missing = selected.Missing, .EmptyCluster = selected.EmptyCluster,
                .Seed = selected.Seed}, centers)
            Dim model As New KMeans()
            model.dataInputs(prepared.Data, prepared.Intent.RowLabels, prepared.Intent.VariableNames)
            If prepared.Centers IsNot Nothing Then model.startingCentersInputs(prepared.Centers)
            request.Configure(model)
            FitKMeans(model, cancellation)
            km = model.Result
            projection = MultivariateClusteringProjectionPolicy.KMeans(request, km, model.wrapResults())
            raw = request.DataTable(prepared.Original)
        End If
        cancellation.ThrowIfCancellationRequested()
        Return New ClusteringAnalysisResult(projection, ClusteringReport.Create(prepared, selected, projection, raw, km, hc, cut, cancellation), km, hc)
    End Function

    Private Shared Sub FitKMeans(model As KMeans, cancellation As CancellationToken)
        Try
            model.Fit(cancellation)
        Catch ex As ArgumentException
            Reject("clustering.numeric", ex.Message, "data")
        End Try
        If Not Finite(model.Result.TotalSS) OrElse Not Finite(model.Result.BetweenClusterSS) OrElse
            model.Result.CentersOriginalScale.Cast(Of Double)().Any(Function(x) Not Finite(x)) Then
            Reject("clustering.numeric", "The fit did not produce finite centers and sums of squares.", "data")
        End If
    End Sub

    Private Shared Sub FitHierarchical(model As HierarchicalClustering, request As MultivariateHierarchicalRequest,
                                       cancellation As CancellationToken, completedFitUnits As Action(Of Integer))
        Try
            model.Fit(cancellation, completedFitUnits)
        Catch ex As UndefinedClusteringProfileException
            Dim code = If(ex.RequiresTwoFeatures, "clustering.correlation-features",
                          If(ex.Metric = HierarchicalDistanceMetric.Cosine, "clustering.cosine-profile", "clustering.correlation-profile"))
            Reject(code, request.DescribeUndefinedProfiles(ex), "data")
        Catch ex As ArgumentException
            Reject("clustering.numeric", ex.Message, "data")
        End Try
    End Sub

    Private Shared Function Prepare(input As SpreadsheetRangeSetData, options As ClusteringAnalysisOptions,
                                    cancellation As CancellationToken, materialize As Boolean) As PreparedClusteringInput
        cancellation.ThrowIfCancellationRequested()
        If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
        ValidateOptions(options)
        Dim expected = 1 + If(options.HasLabels, 1, 0) + If(options.UsesCenters, 1, 0)
        If input?.Ranges Is Nothing OrElse input.Ranges.Count <> expected Then
            Reject("clustering.ranges", "Capture the feature range and each enabled auxiliary range.", "ranges")
        End If
        Dim source = input.Ranges(0)
        If source Is Nothing OrElse source.RowCount < 1 OrElse source.ColumnCount < 1 Then
            Reject("clustering.ranges", "Capture a rectangular feature range.", "range")
        End If
        Dim variables = If(options.Variables, Enumerable.Range(0, source.ColumnCount).ToArray())
        If variables.Length = 0 OrElse variables.Distinct().Count() <> variables.Length OrElse
            variables.Any(Function(index) index < 0 OrElse index >= source.ColumnCount) Then
            Reject("clustering.variables", "Enter distinct selected column positions in the desired feature order.", "variables")
        End If
        Dim firstRow = If(options.Header = SpreadsheetHeaderMode.Required, 1, 0)
        Dim rows = source.RowCount - firstRow
        Dim columns = variables.Length
        If rows < 1 Then Reject("clustering.sample", "The selection must contain observation rows.", "data")
        If options.RequestedObservationRows <> 0 AndAlso (options.RequestedObservationRows < rows OrElse
            options.RequestedObservationRows > SpreadsheetRangeAddress.ExcelMaxRows) Then
            Reject("clustering.coordinates", "The acquired prefix does not match the requested observation count.", "range")
        End If
        ' Bound the retained report before making dense copies. The native sections,
        ' original input, source-linked assignments, and chart transport are all retained.
        If EstimateRetainedPositions(options, rows, columns) > MaximumRetainedPositions OrElse
            Not FitsSourcePositions(input.Ranges) Then
            Reject("clustering.report-capacity", "The source or complete clustering report exceeds capacity. Select a smaller rectangle.", "range")
        End If
        Dim frame = Parse(source, cancellation)
        Dim labelFrame As SpreadsheetRectangularDataFrameInput = Nothing
        Dim centersFrame As SpreadsheetRectangularDataFrameInput = Nothing
        If options.HasLabels Then
            Dim labels = input.Ranges(1)
            If labels Is Nothing OrElse labels.ColumnCount <> 1 OrElse labels.RowCount <> rows OrElse
                (source.StartRow > 0 AndAlso labels.StartRow <> source.StartRow + firstRow) OrElse
                labels.WorksheetId <> source.WorksheetId OrElse labels.WorksheetName <> source.WorksheetName OrElse
                labels.WorkbookId <> source.WorkbookId Then
                Reject("clustering.labels-shape", "Select one label column on the same worksheet, aligned with the observation rows and excluding its heading.", "labels")
            End If
            If labels.StartColumn > 0 AndAlso variables.Any(Function(position) source.StartColumn + position = labels.StartColumn) Then
                Reject("clustering.label-feature", "Exclude the label column from the selected feature positions.", "variables")
            End If
            labelFrame = Parse(labels, cancellation)
        End If
        If options.UsesCenters Then
            Dim centers = input.Ranges(expected - 1)
            If centers Is Nothing OrElse centers.RowCount <> options.Clusters OrElse centers.ColumnCount <> columns OrElse centers.WorkbookId <> source.WorkbookId Then
                Reject("clustering.centers-shape", "Select a complete k by p starting-center rectangle in feature order, without headings.", "centers")
            End If
            centersFrame = Parse(centers, cancellation)
        End If

        Dim issues As New List(Of SpreadsheetValidationIssue)
        Dim names(columns - 1) As String, columnKeys(columns - 1) As String
        Dim sourceRows As Integer() = If(materialize, New Integer(rows - 1) {}, Nothing)
        Dim missingColumns As String() = If(materialize, New String(rows - 1) {}, Nothing)
        Dim labelsText = If(materialize AndAlso labelFrame IsNot Nothing, New String(rows - 1) {}, Nothing)
        Dim data As Double(,) = Nothing
        If materialize Then ReDim data(rows - 1, columns - 1)
        Dim active = 0
        For j = 0 To columns - 1
            Dim position = variables(j)
            Dim cell = frame.Cell(0, position)
            columnKeys(j) = "column-" & Number(cell.SelectedColumn)
            names(j) = If(firstRow = 0, Nothing, CellText(cell))
            If firstRow > 0 AndAlso cell.Kind = SpreadsheetCellKind.CellError Then
                AddIssue(issues, "clustering.header-error", "A feature header contains a worksheet error.", "header", cell)
            End If
            If String.IsNullOrWhiteSpace(names(j)) Then names(j) = "Var " & Number(j + 1)
        Next
        For row = 0 To rows - 1
            cancellation.ThrowIfCancellationRequested()
            If materialize Then
                Dim physical = frame.Cell(row + firstRow, variables(0))
                sourceRows(row) = If(physical.WorksheetRow > 0, physical.WorksheetRow, physical.SelectedRow)
            End If
            If labelFrame IsNot Nothing Then
                Dim label = labelFrame.Cell(row, 0)
                If label.Kind = SpreadsheetCellKind.CellError Then
                    AddIssue(issues, "clustering.label-error", "An observation label contains a worksheet error.", "labels", label)
                End If
                If materialize Then
                    labelsText(row) = CellText(label)
                    If String.IsNullOrWhiteSpace(labelsText(row)) Then labelsText(row) = "Row " & Number(sourceRows(row))
                End If
            End If
            Dim missing As Boolean = False
            Dim blankKeys As List(Of String) = Nothing
            For j = 0 To columns - 1
                If (j And 255) = 255 Then cancellation.ThrowIfCancellationRequested()
                Dim cell = frame.Cell(row + firstRow, variables(j))
                If cell.Kind = SpreadsheetCellKind.Blank Then
                    missing = True
                    If materialize Then
                        data(row, j) = Double.NaN
                        If blankKeys Is Nothing Then blankKeys = New List(Of String)
                        blankKeys.Add(columnKeys(j))
                    End If
                    If options.Missing = ClusterMissingValuePolicy.ErrorOnMissing Then
                        AddIssue(issues, "clustering.missing", "A feature is blank. Fill it or choose listwise deletion.", "data", cell)
                    End If
                Else
                    Dim value = Numeric(cell, "data", issues)
                    If materialize Then data(row, j) = value
                End If
            Next
            If Not missing Then active += 1
            If blankKeys IsNot Nothing Then missingColumns(row) = String.Join(", ", blankKeys)
        Next

        Dim starting As Double(,) = Nothing
        If centersFrame IsNot Nothing Then
            If materialize Then ReDim starting(options.Clusters - 1, columns - 1)
            For row = 0 To options.Clusters - 1
                cancellation.ThrowIfCancellationRequested()
                For j = 0 To columns - 1
                    Dim value = Numeric(centersFrame.Cell(row, j), "centers", issues)
                    If materialize Then starting(row, j) = value
                Next
            Next
        End If
        If issues.Count > 0 Then Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport(issues))
        Dim usesCount = Not options.Hierarchical OrElse options.Cut = HierarchicalMembershipDisplayMode.ByClusterCount
        If active < If(options.Hierarchical, 2, 1) OrElse (usesCount AndAlso options.Clusters > active) Then
            Reject("clustering.sample", "The active sample is too small for the method or requested cluster count.", "clusters")
        End If
        CheckCapacity(options, active, columns)
        If Not materialize Then Return Nothing

        ' Box the original report values only after the fit has passed admission.
        Dim original(rows - 1, columns - 1) As Object
        For row = 0 To rows - 1
            cancellation.ThrowIfCancellationRequested()
            For j = 0 To columns - 1
                Dim value = data(row, j)
                If Not Double.IsNaN(value) Then original(row, j) = value
            Next
        Next
        Dim kind = If(options.Hierarchical, MultivariateAnalysisKind.Hierarchical, MultivariateAnalysisKind.KMeans)
        Return New PreparedClusteringInput With {
            .Frame = frame, .LabelFrame = labelFrame, .CentersFrame = centersFrame, .FirstRow = firstRow, .Variables = variables,
            .Intent = New MultivariateInputIntent(kind, rows, columns, names, sourceRows, labelsText, sourceColumnKeys:=columnKeys),
            .Data = data, .Centers = starting, .Original = original, .MissingColumns = missingColumns}
    End Function

    Friend Shared Function EstimateRetainedPositions(options As ClusteringAnalysisOptions, rows As Integer, columns As Integer) As Double
        Return CDbl(rows) * (2.0R * columns + If(options.Hierarchical, 38, 28)) +
            If(options.Hierarchical, 0.0R, 3.0R * options.Clusters * (CDbl(columns) + 2.0R))
    End Function

    Private Shared Function FitsSourcePositions(ranges As IReadOnlyList(Of SpreadsheetRangeData)) As Boolean
        Dim remaining = MaximumRetainedPositions
        For Each range In ranges
            If range Is Nothing OrElse range.RowCount < 1 OrElse range.ColumnCount < 1 Then Continue For
            Dim positions = CLng(range.RowCount) * range.ColumnCount
            If positions > remaining Then Return False
            remaining -= positions
        Next
        Return True
    End Function

    Friend Shared Function EstimatePairStorage(rows As Integer) As Double
        Dim side = 2.0R * rows + 1.0R
        Return side * side * 8.0R
    End Function

    Friend Shared Function EstimateHierarchyWork(rows As Integer, columns As Integer, centroid As Boolean) As Double
        Dim n = CDbl(rows)
        Dim steps = n * (n - 1.0R) * (n + 1.0R) / 6.0R
        Return If(centroid, steps * columns, steps + n * (n - 1.0R) / 2.0R * columns)
    End Function

    Friend Shared Function EstimateKMeansWork(options As ClusteringAnalysisOptions, rows As Integer, columns As Integer) As Double
        ' Keep the existing conservative seeding allowance for k-means++.
        Dim seeding = If(options.Initialization = KMeansInitializationMethod.KMeansPlusPlus,
                         CDbl(options.Clusters) * (options.Clusters - 1) / 2, 0)
        Dim iterationWork = CDbl(options.Clusters) * options.MaximumIterations
        Return CDbl(rows) * columns * (iterationWork + seeding) * If(options.UsesCenters, 1, options.Starts)
    End Function

    Private Shared Sub CheckCapacity(options As ClusteringAnalysisOptions, n As Integer, p As Integer)
        If options.Hierarchical Then
            Dim centroid = CentroidFamily(options.Linkage)
            If (Not centroid AndAlso EstimatePairStorage(n) > MaximumDistanceBytes) OrElse
                EstimateHierarchyWork(n, p, centroid) > MaximumHierarchyWork Then
                Reject("clustering.hierarchical-capacity", "The active sample exceeds hierarchical pair storage or merge-work capacity. Select fewer observations or variables.", "data")
            End If
        Else
            If EstimateKMeansWork(options, n, p) > MaximumKMeansWork Then
                Reject("clustering.kmeans-capacity", "The requested fit exceeds the iteration-work capacity. Reduce starts, iterations, clusters or input size.", "options")
            End If
        End If
    End Sub

    Public Shared Function CentroidFamily(linkage As HierarchicalLinkageMethod) As Boolean
        Return linkage = HierarchicalLinkageMethod.Centroid OrElse linkage = HierarchicalLinkageMethod.Median OrElse
            linkage = HierarchicalLinkageMethod.Ward
    End Function

    Private Shared Sub ValidateOptions(o As ClusteringAnalysisOptions)
        If (o.Header <> SpreadsheetHeaderMode.None AndAlso o.Header <> SpreadsheetHeaderMode.Required) OrElse
            Not [Enum].IsDefined(GetType(ClusterStandardizationMode), o.Standardization) OrElse
            Not [Enum].IsDefined(GetType(ClusterMissingValuePolicy), o.Missing) Then
            Reject("clustering.options", "Choose valid headers, scaling, and missing-data settings.", "options")
        End If
        If (Not o.Hierarchical OrElse o.Cut = HierarchicalMembershipDisplayMode.ByClusterCount) AndAlso
            (o.Clusters < 1 OrElse o.Clusters > 1000) Then
            Reject("clustering.options", "Enter a cluster count from 1 to 1000.", "clusters")
        End If
        If Not o.Hierarchical Then
            If Not [Enum].IsDefined(GetType(KMeansInitializationMethod), o.Initialization) OrElse
                Not [Enum].IsDefined(GetType(KMeansDistanceMetric), o.ReportedDistance) OrElse
                Not [Enum].IsDefined(GetType(EmptyClusterHandlingStrategy), o.EmptyCluster) OrElse
                (Not o.UsesCenters AndAlso (o.Starts < 1 OrElse o.Starts > 10000)) OrElse
                o.MaximumIterations < 1 OrElse o.MaximumIterations > 100000 OrElse Not Finite(o.Tolerance) OrElse
                o.Tolerance < 0 OrElse Not Finite(o.Tolerance ^ 2) Then
                Reject("clustering.options", "Choose valid initialization, starts, iterations, tolerance, recovery, and reported distance.", "options")
            End If
            Return
        End If
        If Not [Enum].IsDefined(GetType(HierarchicalLinkageMethod), o.Linkage) OrElse
            Not [Enum].IsDefined(GetType(HierarchicalDistanceMetric), o.Distance) OrElse
            Not [Enum].IsDefined(GetType(HierarchicalMembershipDisplayMode), o.Cut) OrElse
            Not [Enum].IsDefined(GetType(DendrogramHeightMode), o.HeightMode) OrElse
            Not [Enum].IsDefined(GetType(DendrogramOrientation), o.Orientation) OrElse
            Not [Enum].IsDefined(GetType(DendrogramLabelMode), o.LabelMode) Then
            Reject("clustering.options", "Choose valid linkage, distance, cut, and dendrogram settings.", "options")
        End If
        If CentroidFamily(o.Linkage) AndAlso o.Distance <> HierarchicalDistanceMetric.Euclidean AndAlso
            o.Distance <> HierarchicalDistanceMetric.SquaredEuclidean Then
            Reject("clustering.linkage-distance", "Centroid, median and Ward require Euclidean or squared Euclidean distance.", "distance")
        End If
        If o.Distance = HierarchicalDistanceMetric.Minkowski AndAlso (Not Finite(o.MinkowskiPower) OrElse o.MinkowskiPower <= 0) Then
            Reject("clustering.minkowski", "Enter a finite positive Minkowski power.", "power")
        End If
        If o.Cut = HierarchicalMembershipDisplayMode.ByHeight AndAlso (Not Finite(o.CutHeight) OrElse o.CutHeight < 0) Then
            Reject("clustering.cut-height", "Enter a finite nonnegative cut height.", "cut")
        End If
    End Sub

    Private Shared Function Parse(source As SpreadsheetRangeData, cancellation As CancellationToken) As SpreadsheetRectangularDataFrameInput
        If Not CorrespondenceApplicationService.TryCaptureCoordinates(source) Then
            Reject("clustering.coordinates", "The captured cells do not match their worksheet range.", "range")
        End If
        Dim parsed = RectangularCategoricalParsers.ParseDataFrame(source, New SpreadsheetDataFrameParseOptions With {
            .Header = SpreadsheetHeaderMode.None, .RejectDuplicateNames = False}, cancellation)
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return parsed.Data
    End Function

    Private Shared Function Numeric(cell As SpreadsheetFrameCell, role As String, issues As List(Of SpreadsheetValidationIssue)) As Double
        If cell.Kind = SpreadsheetCellKind.Number AndAlso Finite(cell.NumberValue) Then Return cell.NumberValue
        AddIssue(issues, If(role = "centers", "clustering.center-value", "clustering.feature-value"),
                 "Use a finite numeric cell. Text, logical values and worksheet errors are invalid.", role, cell)
        Return Double.NaN
    End Function

    Private Shared Sub AddIssue(issues As List(Of SpreadsheetValidationIssue), code As String, message As String,
                                role As String, cell As SpreadsheetFrameCell)
        If issues.Count = MaximumIssues Then Return
        If cell.Kind = SpreadsheetCellKind.CellError AndAlso cell.NativeErrorCode.Length > 0 Then
            message &= " Worksheet error (" & cell.NativeErrorCode & ")."
        End If
        issues.Add(New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, role,
            cell.SelectedRow, cell.SelectedColumn, cell.WorksheetRow, cell.WorksheetColumn))
    End Sub

    Private Shared Sub Reject(code As String, message As String, role As String)
        Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
            New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, role)}))
    End Sub

    Private Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function

    Private Shared Function CellText(cell As SpreadsheetFrameCell) As String
        Return CorrespondenceApplicationService.CellText(cell)
    End Function

    Friend Shared Function Number(value As Integer) As String
        Return value.ToString(CultureInfo.InvariantCulture)
    End Function
End Class
