Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Multivariate

Public Enum PcoaInputMode
    Distance
    Raw
    Condensed
End Enum

Public Enum PcoaInputLayout
    None
    Columns
    Rows
    Both
End Enum

Public NotInheritable Class PcoaAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Property Mode As PcoaInputMode
    Public Property Layout As PcoaInputLayout
    Public Property Dimensions As Double?
    Public Property Correction As PcoaCorrection
    Public Property Metric As PcoaMetric
    Public Property Standardize As Boolean
    Public Property MinkowskiPower As Double = 2.0
    Public Property OmitMissing As Boolean
    Public Property NegativeWarningThreshold As Double? = 0.01
    Public Property FeatureColumns As Integer()
    Public Property LabelColumn As Integer = -1
    Public Property WeightColumn As Integer = -1
    Public Property GroupColumn As Integer = -1
    Public Property ShowMap As Boolean = True
    Public Property ShowLabels As Boolean
    Public Property ShowScree As Boolean
    Public Property ShowCumulative As Boolean
    Public Property ShowNegativeAxes As Boolean
    Public Property ShowPairs As Boolean
    Public Property ShowShepard As Boolean
    Public Property ShowVectors As Boolean
    Public Property DescriptorHeaders As Boolean = True
    Public Property ShowMatrix As PcoaMatrix?
    Public Property AxisX As Integer = 1
    Public Property AxisY As Integer = 2
End Class

Public NotInheritable Class PcoaRangeInputs
    Inherits SpreadsheetAnalysisInput

    Public Property Data As SpreadsheetRangeData
    Public Property Labels As SpreadsheetRangeData
    Public Property Weights As SpreadsheetRangeData
    Public Property Descriptors As SpreadsheetRangeData
End Class

Public NotInheritable Class PcoaAnalysisResult
    Friend Sub New(model As PcoaFitResult, inputCount As Integer, mode As PcoaInputMode, metric As PcoaMetric,
                   power As Double, standardize As Boolean, weighted As Boolean, threshold As Double?,
                   ids As Object(), groups As Object(), sourceRows As Integer(), cohort As Integer(), weights As Double(),
                   names As Object(), features As Double(,), notes As SpreadsheetValidationIssue())
        Me.Fit = model
        Me.InputCount = inputCount
        Me.Mode = mode
        Me.Metric = metric
        Me.MinkowskiPower = power
        Me.Standardized = standardize
        Me.Weighted = weighted
        Me.WarningThreshold = threshold
        Me.Ids = Array.AsReadOnly(ids)
        Me.Groups = Array.AsReadOnly(groups)
        Me.SourceRows = Array.AsReadOnly(sourceRows)
        Me.Cohort = Array.AsReadOnly(cohort)
        Me.Weights = Array.AsReadOnly(weights)
        Me.FeatureNames = Array.AsReadOnly(names)
        Me.RawFeatures = features
        Me.Validation = New SpreadsheetValidationReport(notes)
    End Sub

    Public ReadOnly Property Fit As PcoaFitResult
    Public ReadOnly Property InputCount As Integer
    Public ReadOnly Property Mode As PcoaInputMode
    Public ReadOnly Property Metric As PcoaMetric
    Public ReadOnly Property MinkowskiPower As Double
    Public ReadOnly Property Standardized As Boolean
    Public ReadOnly Property Weighted As Boolean
    Public ReadOnly Property WarningThreshold As Double?
    Public ReadOnly Property Ids As IReadOnlyList(Of Object)
    Public ReadOnly Property Groups As IReadOnlyList(Of Object)
    Public ReadOnly Property SourceRows As IReadOnlyList(Of Integer)
    Public ReadOnly Property Cohort As IReadOnlyList(Of Integer)
    Public ReadOnly Property Weights As IReadOnlyList(Of Double)
    Public ReadOnly Property FeatureNames As IReadOnlyList(Of Object)
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Friend ReadOnly Property RawFeatures As Double(,)
End Class

Public NotInheritable Class PcoaApplicationService
    Public Shared Function RunReport(data As SpreadsheetRangeData, options As PcoaAnalysisOptions,
                                     cancellation As CancellationToken) As OutputDocument
        Return RunRangeReport(New PcoaRangeInputs With {.Data = data}, options, cancellation)
    End Function

    Public Shared Function RunRangeReport(input As PcoaRangeInputs, options As PcoaAnalysisOptions,
                                          cancellation As CancellationToken) As OutputDocument
        Dim selected = If(options, New PcoaAnalysisOptions())
        Try
            Dim model = Fit(input.Data, selected, input.Labels, input.Weights, cancellation)
            Return PcoaReport.Create(model, selected, cancellation, input.Descriptors, selected.DescriptorHeaders)
        Catch ex As SpreadsheetInputValidationException
            Throw
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException
            Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
                New SpreadsheetValidationIssue("pcoa.fit", SpreadsheetValidationSeverity.[Error], ex.Message, "data")}))
        End Try
    End Function

    Public Shared Function ValidateShape(data As SpreadsheetRangeData, options As PcoaAnalysisOptions) As SpreadsheetValidationReport
        Try
            CheckSelection(data.RowCount, data.ColumnCount, options)
            CheckBlock(data)
            Return New SpreadsheetValidationReport(Array.Empty(Of SpreadsheetValidationIssue)())
        Catch ex As ArgumentException
            Return New SpreadsheetValidationReport({
                New SpreadsheetValidationIssue("pcoa.shape", SpreadsheetValidationSeverity.[Error], ex.Message, "data")})
        End Try
    End Function

    Private Structure Geometry
        Friend Objects As Integer
        Friend Header As Integer
        Friend IdOffset As Integer
        Friend FeatureWidth As Integer
    End Structure

    Public Shared Function CheckSelection(rows As Integer, columns As Integer, options As PcoaAnalysisOptions) As Integer
        Return Describe(rows, columns, options).Objects
    End Function

    Private Shared Function Describe(rows As Integer, columns As Integer, options As PcoaAnalysisOptions) As Geometry
        If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
        If Not [Enum].IsDefined(GetType(PcoaInputLayout), options.Layout) Then Throw New ArgumentException("Choose a PCoA input layout.")
        If rows < 1 OrElse columns < 1 Then Throw New ArgumentException("Select a nonempty PCoA input block.")
        Dim header = If(options.Layout = PcoaInputLayout.Columns OrElse options.Layout = PcoaInputLayout.Both, 1, 0)
        Dim idOffset = If(options.Layout = PcoaInputLayout.Rows OrElse options.Layout = PcoaInputLayout.Both, 1, 0)
        Dim width = columns - idOffset
        Dim objects = rows - header
        Select Case options.Mode
            Case PcoaInputMode.Distance
                If width <> objects Then Throw New ArgumentException("The distance block must be square after removing the selected headings.")
            Case PcoaInputMode.Raw
                If width < 1 OrElse width > PcoaDistances.MaximumFeatures + 3 Then
                    Throw New ArgumentException("The raw block exceeds the feature and role capacity.")
                End If
            Case PcoaInputMode.Condensed
                If options.Layout <> PcoaInputLayout.None OrElse (rows <> 1 AndAlso columns <> 1) Then
                    Throw New ArgumentException("Select a single horizontal or vertical condensed vector without headings.")
                End If
                objects = PcoaDistances.CondensedOrder(Math.Max(rows, columns), options.Correction)
            Case Else
                Throw New ArgumentException("Choose distance, raw or condensed input.")
        End Select
        PcoaDistances.CheckSize(objects, options.Correction)
        If options.Mode <> PcoaInputMode.Raw AndAlso
            (options.Standardize OrElse options.OmitMissing OrElse options.FeatureColumns IsNot Nothing OrElse
             options.LabelColumn <> -1 OrElse options.WeightColumn <> -1 OrElse options.GroupColumn <> -1 OrElse
             options.Metric <> PcoaMetric.Euclidean OrElse options.MinkowskiPower <> 2.0) Then
            Throw New ArgumentException("Feature settings and in-block role columns apply to raw observations.")
        End If
        If options.Metric <> PcoaMetric.Minkowski AndAlso options.MinkowskiPower <> 2.0 Then
            Throw New ArgumentException("The Minkowski power requires the Minkowski metric.")
        End If
        If options.NegativeWarningThreshold.HasValue AndAlso
            Not (options.NegativeWarningThreshold.Value >= 0.0 AndAlso options.NegativeWarningThreshold.Value <= 1.0) Then
            Throw New ArgumentException("Use a negative eigenvalue warning ratio between zero and one, or switch off the warning.")
        End If
        Return New Geometry With {.Objects = objects, .Header = header, .IdOffset = idOffset, .FeatureWidth = width}
    End Function

    Public Shared Function Fit(data As SpreadsheetRangeData, options As PcoaAnalysisOptions,
                        Optional labels As SpreadsheetRangeData = Nothing, Optional weights As SpreadsheetRangeData = Nothing,
                        Optional cancellation As CancellationToken = Nothing,
                        Optional formulaIds As Boolean = False) As PcoaAnalysisResult
        cancellation.ThrowIfCancellationRequested()
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        Dim shape = Describe(data.RowCount, data.ColumnCount, options)
        CheckBlock(data)
        CheckVector(labels, shape.Objects, "labels")
        CheckVector(weights, shape.Objects, "weights")
        Dim first = shape.Header
        Dim count = shape.Objects
        Dim ids(count - 1) As Object
        Dim groups(count - 1) As Object
        Dim weightsByRow(count - 1) As Double
        Dim labelColumn = If(shape.IdOffset = 1, 0, options.LabelColumn)
        Dim weightColumn = options.WeightColumn
        Dim groupColumn = options.GroupColumn
        If (shape.IdOffset = 1 AndAlso options.LabelColumn <> -1 AndAlso options.LabelColumn <> 0) OrElse
            (labels IsNot Nothing AndAlso labelColumn >= 0) OrElse (weights IsNot Nothing AndAlso weightColumn >= 0) Then
            Throw New ArgumentException("Use one source for each ID and weight role.")
        End If
        Dim roles = {labelColumn, weightColumn, groupColumn}
        Dim activeRoles = roles.Where(Function(role) role >= 0).ToArray()
        If roles.Any(Function(role) role < -1 OrElse role >= data.ColumnCount) OrElse
            activeRoles.Distinct().Count() <> activeRoles.Length Then
            Throw New ArgumentException("ID, weight and group roles must use distinct valid columns.")
        End If
        Dim scales As Double(,) = Nothing
        Dim names As Object() = Array.Empty(Of Object)()
        Dim sourceFeatures As Integer() = Array.Empty(Of Integer)()
        Dim kept As New List(Of Integer)
        Dim sourceRows As New List(Of Integer)
        Dim notes As New List(Of SpreadsheetValidationIssue)
        Dim seen As New HashSet(Of Object)

        If options.Mode = PcoaInputMode.Raw Then
            sourceFeatures = If(options.FeatureColumns Is Nothing,
                Enumerable.Range(0, data.ColumnCount).Where(Function(c) Not activeRoles.Contains(c)).ToArray(),
                DirectCast(options.FeatureColumns.Clone(), Integer()))
            If sourceFeatures.Length < 1 OrElse sourceFeatures.Length > PcoaDistances.MaximumFeatures OrElse
                sourceFeatures.Distinct().Count() <> sourceFeatures.Length OrElse
                sourceFeatures.Any(Function(c) c < 0 OrElse c >= data.ColumnCount OrElse activeRoles.Contains(c)) Then
                Throw New ArgumentException("Select distinct feature columns separately from ID, weight and group roles.")
            End If
            ReDim names(sourceFeatures.Length - 1)
            ReDim scales(count - 1, sourceFeatures.Length - 1)
            For j = 0 To sourceFeatures.Length - 1
                names(j) = If(first = 0, "Feature " & (j + 1).ToString(Globalization.CultureInfo.InvariantCulture),
                              ReadLabel(data, 0, sourceFeatures(j), "feature heading"))
            Next
        End If

        For i = 0 To count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim row = first + i
            Dim sourceRow = If(options.Mode = PcoaInputMode.Condensed, 0, WorksheetCoordinate(data.StartRow, row))
            ids(i) = If(labelColumn >= 0, ReadLabel(data, row, labelColumn, "object ID"),
                        If(labels IsNot Nothing, ReadVectorLabel(labels, i), CObj(If(formulaIds OrElse sourceRow = 0, i + 1, sourceRow))))
            If options.Mode = PcoaInputMode.Distance AndAlso first = 1 Then
                Dim headerId = ReadLabel(data, 0, shape.IdOffset + i, "column ID")
                If labelColumn < 0 AndAlso labels Is Nothing Then ids(i) = headerId
                If Not Object.Equals(ids(i), headerId) Then
                    Throw CellFailure(data, 0, shape.IdOffset + i, "column ID", "Column and row IDs must match in the same order and type.")
                End If
            End If
            If Not seen.Add(ids(i)) Then Throw New ArgumentException($"Duplicate object ID at object {i + 1}.")
            If groupColumn >= 0 AndAlso Not IsBlank(data.Rows(row)(groupColumn)) Then
                groups(i) = ReadLabel(data, row, groupColumn, "group")
            End If
            weightsByRow(i) = If(weightColumn >= 0, ReadNumber(data, row, weightColumn, "weight", requirePositive:=True),
                                 If(weights IsNot Nothing, ReadVectorWeight(weights, i), 1.0))
            Dim missingCount = 0
            Dim firstMissingColumn = -1
            For j = 0 To sourceFeatures.Length - 1
                Dim column = sourceFeatures(j)
                If IsBlank(data.Rows(row)(column)) AndAlso options.OmitMissing Then
                    If missingCount = 0 Then firstMissingColumn = column
                    missingCount += 1
                Else
                    scales(i, j) = ReadNumber(data, row, column, "feature")
                End If
            Next
            If missingCount > 0 Then
                notes.Add(Issue(data, row, firstMissingColumn, "pcoa.omitted", "feature",
                    $"Object {i + 1} excluded. Blank features: {missingCount}. First missing selection column: {firstMissingColumn + 1}.",
                    SpreadsheetValidationSeverity.Warning))
            Else
                kept.Add(i)
                sourceRows.Add(sourceRow)
            End If
        Next

        Dim retained = kept.Count
        PcoaDistances.CheckSize(retained, options.Correction)
        Dim distances As Double(,)
        Dim features As Double(,) = Nothing
        Select Case options.Mode
            Case PcoaInputMode.Raw
                ReDim features(retained - 1, sourceFeatures.Length - 1)
                For i = 0 To retained - 1
                    For j = 0 To sourceFeatures.Length - 1
                        features(i, j) = scales(kept(i), j)
                    Next
                Next
                If options.Standardize Then
                    For j = 0 To sourceFeatures.Length - 1
                        Dim feature = j
                        If Enumerable.Range(1, retained - 1).All(Function(i) features(i, feature) = features(0, feature)) Then
                            Throw New ArgumentException($"Feature {names(j)} (selection column {sourceFeatures(j) + 1}) is constant.")
                        End If
                    Next
                End If
                distances = PcoaDistances.FromObservations(features, options.Metric, options.Standardize,
                    options.MinkowskiPower, options.Correction, cancellation)
            Case PcoaInputMode.Distance
                ReDim distances(count - 1, count - 1)
                For i = 0 To count - 1
                    cancellation.ThrowIfCancellationRequested()
                    For j = 0 To count - 1
                        distances(i, j) = ReadNumber(data, first + i, shape.IdOffset + j, "distance")
                    Next
                Next
            Case Else
                Dim vector(Math.Max(data.RowCount, data.ColumnCount) - 1) As Double
                For i = 0 To vector.Length - 1
                    cancellation.ThrowIfCancellationRequested()
                    vector(i) = ReadNumber(data, If(data.RowCount = 1, 0, i), If(data.ColumnCount = 1, 0, i), "condensed distance")
                Next
                distances = PcoaDistances.ExpandCondensed(vector, options.Correction, cancellation)
        End Select
        Dim alignedWeights = kept.Select(Function(i) weightsByRow(i)).ToArray()
        Dim fitResult = PcoaFit.Fit(distances, options.Dimensions, options.Correction, alignedWeights, cancellation)
        Return New PcoaAnalysisResult(fitResult, count, options.Mode, options.Metric, options.MinkowskiPower,
                                      options.Standardize, weights IsNot Nothing OrElse weightColumn >= 0,
                                      options.NegativeWarningThreshold, kept.Select(Function(i) ids(i)).ToArray(),
                                      kept.Select(Function(i) groups(i)).ToArray(), sourceRows.ToArray(), kept.ToArray(),
                                      alignedWeights, names, features, notes.ToArray())
    End Function

    Friend Shared Sub CheckBlock(data As SpreadsheetRangeData)
        If data.Rows Is Nothing OrElse data.Rows.Count <> data.RowCount OrElse
            data.Rows.Any(Function(row) row Is Nothing OrElse row.Count <> data.ColumnCount) Then
            Throw New ArgumentException("The selection is incomplete or has inconsistent dimensions.")
        End If
        Dim characters As Long = 0
        For Each row In data.Rows
            For Each cell In row
                If cell Is Nothing OrElse cell.TextValue Is Nothing Then Continue For
                Dim length = cell.TextValue.Length
                characters += length
                If length > 32767 OrElse characters > 524288 Then
                    Throw New ArgumentException("PCoA input text exceeds its cell or total character allowance.")
                End If
            Next
        Next
        WorksheetCoordinate(data.StartRow, data.RowCount - 1)
        WorksheetCoordinate(data.StartColumn, data.ColumnCount - 1)
    End Sub

    Private Shared Sub CheckVector(vector As SpreadsheetRangeData, count As Integer, role As String)
        If vector Is Nothing Then Return
        If Not ((vector.RowCount = 1 AndAlso vector.ColumnCount = count) OrElse
                (vector.ColumnCount = 1 AndAlso vector.RowCount = count)) Then
            Throw New ArgumentException($"The {role} vector must contain one entry per input object.")
        End If
        CheckBlock(vector)
    End Sub

    Private Shared Function ReadVectorLabel(vector As SpreadsheetRangeData, objectIndex As Integer) As Object
        Return ReadLabel(vector, If(vector.RowCount = 1, 0, objectIndex), If(vector.ColumnCount = 1, 0, objectIndex), "object ID")
    End Function

    Private Shared Function ReadVectorWeight(vector As SpreadsheetRangeData, objectIndex As Integer) As Double
        Return ReadNumber(vector, If(vector.RowCount = 1, 0, objectIndex), If(vector.ColumnCount = 1, 0, objectIndex),
                          "weight", requirePositive:=True)
    End Function

    Friend Shared Function IsBlank(cell As SpreadsheetCellValue) As Boolean
        Return cell Is Nothing OrElse cell.Kind = SpreadsheetCellKind.Blank OrElse
            (cell.Kind = SpreadsheetCellKind.Text AndAlso String.IsNullOrEmpty(cell.TextValue))
    End Function

    Friend Shared Function ReadNumber(data As SpreadsheetRangeData, row As Integer, column As Integer,
                               role As String, Optional requirePositive As Boolean = False) As Double
        Dim cell = data.Rows(row)(column)
        Dim evaluation As SpreadsheetCellEvaluation
        Try
            evaluation = SpreadsheetCellValuePolicy.Evaluate(cell)
        Catch ex As ArgumentException
            Throw CellFailure(data, row, column, role, ex.Message)
        End Try
        If evaluation.IsError Then
            Throw CellFailure(data, row, column, role, $"Worksheet error {cell.TextValue} ({cell.NativeErrorCode}).")
        End If
        If Not evaluation.HasNumericValue OrElse evaluation.IsMissing OrElse cell.Kind <> SpreadsheetCellKind.Number Then
            Throw CellFailure(data, row, column, role, "A numeric worksheet value is required.")
        End If
        If requirePositive AndAlso evaluation.NumericValue <= 0.0 Then
            Throw CellFailure(data, row, column, role, "A weight must be strictly positive.")
        End If
        Return evaluation.NumericValue
    End Function

    Friend Shared Function ReadLabel(data As SpreadsheetRangeData, row As Integer, column As Integer, role As String) As Object
        Dim cell = data.Rows(row)(column)
        If Not IsBlank(cell) Then
            Select Case cell.Kind
                Case SpreadsheetCellKind.Text
                    Return cell.TextValue
                Case SpreadsheetCellKind.Number
                    Return ReadNumber(data, row, column, role)
                Case SpreadsheetCellKind.Bool
                    Return cell.BooleanValue
                Case SpreadsheetCellKind.CellError
                    Throw CellFailure(data, row, column, role, $"Worksheet error {cell.TextValue} ({cell.NativeErrorCode}).")
            End Select
        End If
        Throw CellFailure(data, row, column, role, "Enter a nonempty text, number or logical label.")
    End Function

    Private Shared Function WorksheetCoordinate(start As Integer, offset As Integer) As Integer
        If start < 0 OrElse offset < 0 OrElse CLng(start) + offset > Integer.MaxValue Then
            Throw New ArgumentException("The selection has invalid source coordinates.")
        End If
        Return If(start = 0, 0, start + offset)
    End Function

    Private Shared Function CellFailure(data As SpreadsheetRangeData, row As Integer, column As Integer, role As String,
                                 message As String) As SpreadsheetInputValidationException
        Return New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
            Issue(data, row, column, "pcoa.cell", role, message, SpreadsheetValidationSeverity.[Error])}))
    End Function

    Private Shared Function Issue(data As SpreadsheetRangeData, row As Integer, column As Integer, code As String, role As String,
                           message As String, severity As SpreadsheetValidationSeverity) As SpreadsheetValidationIssue
        Return New SpreadsheetValidationIssue(code, severity, $"{role}, selection row {row + 1}, column {column + 1}. {message}",
                                              role, row + 1, column + 1, WorksheetCoordinate(data.StartRow, row),
                                              WorksheetCoordinate(data.StartColumn, column))
    End Function
End Class
