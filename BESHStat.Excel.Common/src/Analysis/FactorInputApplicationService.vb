Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Multivariate

''' <summary>Worksheet role choices and the existing factor model contract.</summary>
Public NotInheritable Class FactorInputAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Property Header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Required
    Public Property Variables As Integer()
    Public Property Model As New MultivariateFactorOptions With {.RetentionValue = 2}
    Public Property RequestedRows As Integer
    Public Property RequestedColumns As Integer
End Class

''' <summary>A validated request with detached source identity and a complete numeric matrix in requested variable order.</summary>
Public NotInheritable Class FactorInputValidation
    Private ReadOnly _data(,) As Double

    Friend Sub New(issues As IEnumerable(Of SpreadsheetValidationIssue),
                   Optional frame As SpreadsheetRectangularDataFrameInput = Nothing,
                   Optional hasHeader As Boolean = False,
                   Optional columns As SpreadsheetFrameColumn() = Nothing,
                   Optional retained As IEnumerable(Of Integer) = Nothing,
                   Optional excluded As IEnumerable(Of Integer) = Nothing,
                   Optional request As MultivariateFactorRequest = Nothing,
                   Optional data(,) As Double = Nothing,
                   Optional keepFrame As Boolean = False)
        Validation = New SpreadsheetValidationReport(issues)
        Me.HasHeader = hasHeader
        SelectedColumns = Array.AsReadOnly(If(columns, Array.Empty(Of SpreadsheetFrameColumn)()))
        RetainedRows = Array.AsReadOnly(If(retained, Enumerable.Empty(Of Integer)()).ToArray())
        ExcludedRows = Array.AsReadOnly(If(excluded, Enumerable.Empty(Of Integer)()).ToArray())
        Me.Request = request
        _data = data
        If frame Is Nothing Then Return
        If keepFrame Then SourceFrame = frame
        SourceRows = frame.RowCount
        SourceColumns = frame.ColumnCount
        WorkbookId = frame.WorkbookId
        HasWorkbookDisplayName = Not String.IsNullOrWhiteSpace(frame.WorkbookName)
        WorkbookDisplayName = MultivariateSourcePresentation.WorkbookDisplayName(frame.WorkbookName)
        WorksheetId = frame.WorksheetId
        WorksheetName = frame.WorksheetName
        SourceAddress = frame.SourceAddress
        SelectionId = frame.SelectionId
        SelectionRevision = frame.SelectionRevision
    End Sub

    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property Request As MultivariateFactorRequest
    Public ReadOnly Property HasHeader As Boolean
    Public ReadOnly Property SelectedColumns As IReadOnlyList(Of SpreadsheetFrameColumn)
    Public ReadOnly Property SourceRows As Integer
    Public ReadOnly Property SourceColumns As Integer
    Public ReadOnly Property WorkbookId As String
    Public ReadOnly Property WorkbookDisplayName As String
    Public ReadOnly Property HasWorkbookDisplayName As Boolean
    Public ReadOnly Property WorksheetId As String
    Public ReadOnly Property WorksheetName As String
    Public ReadOnly Property SourceAddress As String
    Public ReadOnly Property SelectionId As String
    Public ReadOnly Property SelectionRevision As String
    Public ReadOnly Property RetainedRows As IReadOnlyList(Of Integer)
    Public ReadOnly Property ExcludedRows As IReadOnlyList(Of Integer)
    Friend ReadOnly Property SourceFrame As SpreadsheetRectangularDataFrameInput

    Public Function CopyRetainedData() As Double(,)
        Return If(_data Is Nothing, Nothing, DirectCast(_data.Clone(), Double(,)))
    End Function
End Class

Public NotInheritable Class FactorInputApplicationService
    Private Const MaxIssues As Integer = 32

    Private Sub New()
    End Sub

    Public Shared Function ValidateModelOptions(options As MultivariateFactorOptions) As SpreadsheetValidationReport
        If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))

        Dim issues As New List(Of SpreadsheetValidationIssue)
        CheckChoice(options.MatrixType, "Matrix", "matrix", issues)
        CheckChoice(options.Extraction, "Extraction", "extraction", issues)
        CheckChoice(options.Retention, "Retention", "retention", issues)
        CheckChoice(options.Rotation, "Rotation", "rotation", issues)
        CheckChoice(options.Scores, "Scores", "scores", issues)
        CheckChoice(options.Missing, "Missing", "missing", issues)
        If UsesCommunality(options.Extraction) Then CheckChoice(options.Communality, "Communality", "communality", issues)

        If options.MaximumIterations < 1 OrElse options.MaximumIterations > 100000 Then
            issues.Add(Issue("Iterations", "Enter a whole number from 1 to 100,000.", "iterations"))
        End If
        If Not Finite(options.Epsilon) OrElse options.Epsilon <= 0 Then
            issues.Add(Issue("Tolerance", "Enter a finite positive convergence tolerance.", "tolerance"))
        End If
        Dim value = options.RetentionValue
        Select Case options.Retention
            Case FactorAnalysisRetentionMethod.Fixed
                If Not Finite(value) OrElse value < 1 OrElse value > 1000 OrElse value <> Math.Truncate(value) Then
                    issues.Add(Issue("Fixed", "Enter a whole factor count from 1 to 1,000.", "retentionValue"))
                End If
            Case FactorAnalysisRetentionMethod.Eigenvalue
                If Not Finite(value) OrElse value < 0 OrElse value > 100 Then
                    issues.Add(Issue("Eigenvalue", "Enter an eigenvalue cutoff from 0 to 100.", "retentionValue"))
                End If
            Case FactorAnalysisRetentionMethod.Variance
                If Not Finite(value) OrElse value <= 0 OrElse value > 100 Then
                    issues.Add(Issue("Variance", "Enter a cumulative variance percentage greater than 0 and at most 100.", "retentionValue"))
                End If
        End Select
        If UsesPromax(options.Rotation) AndAlso
            (Not Finite(options.PromaxPower) OrElse options.PromaxPower <= 1 OrElse options.PromaxPower > 1000) Then
            issues.Add(Issue("Promax", "Enter a Promax power greater than 1 and at most 1,000.", "promaxPower"))
        End If
        Return New SpreadsheetValidationReport(issues)
    End Function

    Public Shared Function UsesCommunality(extraction As FactorAnalysisExtractionMethod) As Boolean
        Return extraction <> FactorAnalysisExtractionMethod.PrincipalComponents
    End Function

    Public Shared Function UsesKaiser(rotation As FactorAnalysisRotationMethod) As Boolean
        Return rotation <> FactorAnalysisRotationMethod.None
    End Function

    Public Shared Function UsesPromax(rotation As FactorAnalysisRotationMethod) As Boolean
        Return rotation = FactorAnalysisRotationMethod.Promax
    End Function

    Public Shared Function NormalizeOptions(options As MultivariateFactorOptions) As MultivariateFactorOptions
        Dim result = options.Copy()
        If Not UsesCommunality(result.Extraction) Then result.Communality = FactorAnalysisCommunalityInitialization.SquaredMultipleCorrelation
        If Not UsesKaiser(result.Rotation) Then result.KaiserNormalization = False
        If Not UsesPromax(result.Rotation) Then result.PromaxPower = 4
        Return result
    End Function

    Public Shared Function Validate(input As SpreadsheetRangeData, options As FactorInputAnalysisOptions,
                                    Optional cancellation As CancellationToken = Nothing) As FactorInputValidation
        Return ValidateCore(input, options, cancellation, False)
    End Function

    Friend Shared Function ValidateForFit(input As SpreadsheetRangeData, options As FactorInputAnalysisOptions,
                                          cancellation As CancellationToken) As FactorInputValidation
        Return ValidateCore(input, options, cancellation, True)
    End Function

    Private Shared Function ValidateCore(input As SpreadsheetRangeData, options As FactorInputAnalysisOptions,
                                         cancellation As CancellationToken, keepFrame As Boolean) As FactorInputValidation
        cancellation.ThrowIfCancellationRequested()
        If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
        Dim model = NormalizeOptions(options.Model)
        Dim modelValidation = ValidateModelOptions(model)
        If modelValidation.HasErrors Then Return New FactorInputValidation(modelValidation.Issues)
        If options.Header <> SpreadsheetHeaderMode.None AndAlso options.Header <> SpreadsheetHeaderMode.Required Then
            Return New FactorInputValidation({Issue("Header", "Choose whether the selection includes headers.", "header")})
        End If
        If input Is Nothing OrElse Not CorrespondenceApplicationService.TryCaptureCoordinates(input) Then
            Return New FactorInputValidation({Issue("Range", "Select a valid rectangular worksheet range.", "range")})
        End If
        Dim parsed = RectangularCategoricalParsers.ParseDataFrame(input, New SpreadsheetDataFrameParseOptions With {
            .Header = SpreadsheetHeaderMode.None, .RejectDuplicateNames = False}, cancellation)
        If Not parsed.Success Then Return New FactorInputValidation(parsed.Validation.Issues)

        Dim frame = parsed.Data
        Dim hasHeader = options.Header = SpreadsheetHeaderMode.Required
        Dim firstRow = If(hasHeader, 1, 0)
        Dim positions = If(options.Variables?.ToArray(), Enumerable.Range(0, frame.ColumnCount).ToArray())
        If positions.Length = 0 OrElse positions.Distinct().Count() <> positions.Length OrElse
            positions.Any(Function(index) index < 0 OrElse index >= frame.ColumnCount) Then
            Return New FactorInputValidation({Issue("Variables", "Enter distinct selected column numbers in the desired variable order.", "variables")}, frame, hasHeader)
        End If
        Dim p = positions.Length
        If p < 2 Then
            Return New FactorInputValidation({Issue("Dimensions", "Select at least two variables.", "variables")}, frame, hasHeader)
        End If
        If model.Extraction = FactorAnalysisExtractionMethod.GeneralizedLeastSquares AndAlso
            Not JointCovarianceGls.SupportsVariableCount(p) Then
            Return New FactorInputValidation({Issue("GlsDimensions", "GLS supports 2 to 64 variables.", "variables")}, frame, hasHeader)
        End If
        If model.Retention = FactorAnalysisRetentionMethod.Fixed AndAlso
            (model.RetentionValue > p OrElse
             (model.Extraction = FactorAnalysisExtractionMethod.GeneralizedLeastSquares AndAlso model.RetentionValue = p)) Then
            Return New FactorInputValidation({Issue(If(model.Extraction = FactorAnalysisExtractionMethod.GeneralizedLeastSquares, "GlsFactorCount", "FactorCount"),
                If(model.Extraction = FactorAnalysisExtractionMethod.GeneralizedLeastSquares,
                   "For GLS, enter a factor count below the number of selected variables.",
                   "Enter a factor count no greater than the number of selected variables."), "retentionValue")}, frame, hasHeader)
        End If

        If model.Extraction = FactorAnalysisExtractionMethod.GeneralizedLeastSquares Then
            Dim usesFixedCount = model.Retention = FactorAnalysisRetentionMethod.Fixed
            Dim minimumFactors = If(usesFixedCount, CInt(model.RetentionValue), 1)
            If JointCovarianceGls.NominalDegreesOfFreedom(p, minimumFactors) < 0 Then
                Return New FactorInputValidation({Issue("GlsIdentification",
                    "Select more variables or reduce the fixed factor count. The GLS model has more parameters than available covariance statistics.",
                    If(usesFixedCount, "retentionValue", "variables"))}, frame, hasHeader)
            End If
        End If

        Dim issues As New List(Of SpreadsheetValidationIssue)
        Dim columns(p - 1) As SpreadsheetFrameColumn
        For j = 0 To p - 1
            Dim sourceColumn = frame.Columns(positions(j))
            Dim name = sourceColumn.Name
            If hasHeader AndAlso frame.RowCount > 0 Then
                Dim cell = frame.Cell(0, positions(j))
                If cell.Kind = SpreadsheetCellKind.CellError Then
                    AddIssue(issues, Issue("HeaderError", "A variable header contains a worksheet error.", "header", cell))
                End If
                Dim caption = CorrespondenceApplicationService.CellText(cell)
                If Not String.IsNullOrWhiteSpace(caption) Then name = caption
            End If
            columns(j) = New SpreadsheetFrameColumn(name, sourceColumn.SelectedColumn, sourceColumn.WorksheetColumn)
        Next

        Dim retained As New List(Of Integer), excluded As New List(Of Integer), retainedPositions As New List(Of Integer)
        For row = firstRow To frame.RowCount - 1
            cancellation.ThrowIfCancellationRequested()
            Dim complete = True
            For Each position In positions
                Dim cell = frame.Cell(row, position)
                Select Case cell.Kind
                    Case SpreadsheetCellKind.Number
                        ' The typed frame already refused non-finite numeric cells.
                    Case SpreadsheetCellKind.Blank
                        complete = False
                        If model.Missing = FactorAnalysisMissingValuePolicy.ErrorOnMissing Then
                            AddIssue(issues, Issue("Blank", "Fill the blank cell or select listwise deletion.", "data", cell))
                        End If
                    Case SpreadsheetCellKind.CellError
                        complete = False
                        AddIssue(issues, Issue("CellError", "Resolve the worksheet cell error.", "data", cell))
                    Case Else
                        complete = False
                        AddIssue(issues, Issue("Numeric", "Enter a number in the selected variable column.", "data", cell))
                End Select
            Next
            Dim source = frame.Cell(row, positions(0))
            Dim rowId = If(source.WorksheetRow > 0, source.WorksheetRow, source.SelectedRow)
            If complete Then
                retained.Add(rowId)
                retainedPositions.Add(row)
            Else
                excluded.Add(rowId)
            End If
        Next
        If issues.Count = 0 AndAlso retained.Count < 3 Then
            issues.Add(Issue("Sample", "Factor analysis requires at least three complete observations.", "data"))
        End If
        If issues.Count > 0 Then Return New FactorInputValidation(issues, frame, hasHeader, columns, retained, excluded)

        Dim data(retained.Count - 1, p - 1) As Double
        Dim variable(retained.Count - 1) As Double
        For j = 0 To p - 1
            cancellation.ThrowIfCancellationRequested()
            For i = 0 To retained.Count - 1
                variable(i) = frame.Cell(retainedPositions(i), positions(j)).NumberValue
                data(i, j) = variable(i)
            Next
            Dim deviation = Global.BESHStatNG.Core.StatFunc.stDev(variable)
            If Not Finite(deviation) OrElse deviation <= 0 Then
                AddIssue(issues, Issue("Variation", "Each selected variable needs positive, finite sample variation across the retained rows.",
                                       "variables", frame.Cell(retainedPositions(0), positions(j))))
            End If
        Next
        If issues.Count > 0 Then Return New FactorInputValidation(issues, frame, hasHeader, columns, retained, excluded)

        Dim intent As New MultivariateInputIntent(MultivariateAnalysisKind.Factor, retained.Count, p,
            columns.Select(Function(column) column.Name).ToArray(), retained.ToArray(),
            sourceColumnKeys:=columns.Select(AddressOf CorrespondenceReport.ColumnKey).ToArray())
        Dim request As New MultivariateFactorRequest(intent, model)
        cancellation.ThrowIfCancellationRequested()
        Return New FactorInputValidation(issues, frame, hasHeader, columns, retained, excluded, request, data, keepFrame)
    End Function

    Private Shared Sub CheckChoice(Of T)(value As T, code As String, field As String, issues As List(Of SpreadsheetValidationIssue))
        If Not [Enum].IsDefined(GetType(T), value) Then
            issues.Add(Issue(code, "Choose a supported factor analysis option.", field))
        End If
    End Sub

    Private Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function

    Private Shared Sub AddIssue(issues As List(Of SpreadsheetValidationIssue), issue As SpreadsheetValidationIssue)
        If issues.Count < MaxIssues Then issues.Add(issue)
    End Sub

    Private Shared Function Issue(code As String, message As String, field As String,
                                  Optional cell As SpreadsheetFrameCell = Nothing) As SpreadsheetValidationIssue
        If cell Is Nothing Then Return New SpreadsheetValidationIssue("FactorIssue" & code, SpreadsheetValidationSeverity.[Error], message, field)
        If cell.NativeErrorCode.Length > 0 Then message &= " (" & cell.NativeErrorCode & ")"
        Return New SpreadsheetValidationIssue("FactorIssue" & code, SpreadsheetValidationSeverity.[Error], message, field,
            cell.SelectedRow, cell.SelectedColumn, cell.WorksheetRow, cell.WorksheetColumn)
    End Function
End Class
