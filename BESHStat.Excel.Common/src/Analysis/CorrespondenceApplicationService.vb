Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Multivariate

Public NotInheritable Class CorrespondenceAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Property Header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.None
    Public Property Multiple As Boolean
    Public Property RowLabels As Boolean
    Public Property IncludePlots As Boolean = True

    Friend Shared Function Defaults(multiple As Boolean) As CorrespondenceAnalysisOptions
        Return New CorrespondenceAnalysisOptions With {
            .Multiple = multiple, .Header = If(multiple, SpreadsheetHeaderMode.Required, SpreadsheetHeaderMode.None)}
    End Function
End Class

Public NotInheritable Class CorrespondenceAnalysisResult
    Friend Sub New(fit As CA, projection As MultivariateComponentProjection, input As PreparedCorrespondenceInput,
                   output As OutputDocument)
        Me.Fit = fit
        Me.Projection = projection
        Me.Source = input.Source
        Me.Validation = input.Validation
        Me.Output = output
    End Sub

    Public ReadOnly Property Fit As CA
    Public ReadOnly Property Projection As MultivariateComponentProjection
    Public ReadOnly Property Source As SpreadsheetRectangularDataFrameInput
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property Output As OutputDocument
End Class

Friend NotInheritable Class PreparedCorrespondenceInput
    Public Sub New(source As SpreadsheetRectangularDataFrameInput, hasHeader As Boolean,
                   columns As SpreadsheetFrameColumn(), rows As Integer(), validation As SpreadsheetValidationReport)
        Me.Source = source
        Me.HasHeader = hasHeader
        Me.Columns = columns
        Me.Rows = rows
        Me.Validation = validation
    End Sub

    Public ReadOnly Property Source As SpreadsheetRectangularDataFrameInput
    Public ReadOnly Property HasHeader As Boolean
    Public ReadOnly Property Columns As SpreadsheetFrameColumn()
    Public ReadOnly Property Rows As Integer()
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public Property Counts As Integer(,)
    Public Property Categories As String(,)
    Public Property RowLabels As String()
    Public Property GrandTotal As Long

    Public Function SourceRow(index As Integer) As SpreadsheetFrameCell
        Return Source.Cell(Rows(index), 0)
    End Function
End Class

Public NotInheritable Class CorrespondenceApplicationService
    Public Const MaximumInputPositions As Integer = 500000
    Public Const MaximumFitColumns As Integer = 256
    Public Const MaximumDensePositions As Integer = 500000
    Public Const MaximumBurtPositions As Integer = MaximumFitColumns * MaximumFitColumns

    Private Sub New()
    End Sub

    Public Shared Function Validate(input As SpreadsheetRangeData, options As CorrespondenceAnalysisOptions,
                                    Optional cancellation As CancellationToken = Nothing) As SpreadsheetValidationReport
        Return Prepare(input, Capture(options), cancellation, materialize:=False).Validation
    End Function

    Public Shared Function Run(input As SpreadsheetRangeData, options As CorrespondenceAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As CorrespondenceAnalysisResult
        Return RunCore(input, Capture(options), cancellation)
    End Function

    Friend Shared Function Run(input As SpreadsheetRangeData, options As CorrespondenceAnalysisOptions, multiple As Boolean,
                               cancellation As CancellationToken,
                               Optional progress As Action(Of Integer) = Nothing) As CorrespondenceAnalysisResult
        Dim selected = If(options Is Nothing, CorrespondenceAnalysisOptions.Defaults(multiple), Capture(options))
        selected.Multiple = multiple
        Return RunCore(input, selected, cancellation, progress)
    End Function

    Friend Shared Function RetainOfficeReport(input As SpreadsheetRangeData, options As CorrespondenceAnalysisOptions,
                                               cancellation As CancellationToken,
                                               progress As Action(Of Integer)) As OutputDocument
        Try
            Return RunCore(input, Capture(options), cancellation, progress, officeRetention:=True).Output
        Catch ex As SpreadsheetInputValidationException When ex.Report.HasErrors
            Dim issue = ex.Report.Issues.First(Function(item) item.Severity = SpreadsheetValidationSeverity.[Error])
            Dim message = issue.Message
            If issue.WorksheetRow > 0 Then
                message &= " Worksheet row " & Number(issue.WorksheetRow) & "."
            ElseIf issue.SelectedRow > 0 Then
                message &= " Selected row " & Number(issue.SelectedRow) & "."
            End If
            Return New OutputDocument({New OutputDiagnosticArtifact("analysis-fault", OutputDiagnosticSeverity.Fault,
                                                                      issue.Code, message, issue.FieldPath)})
        End Try
    End Function

    Private Shared Function Capture(options As CorrespondenceAnalysisOptions) As CorrespondenceAnalysisOptions
        Return If(options Is Nothing, CorrespondenceAnalysisOptions.Defaults(False),
                  DirectCast(options.CaptureSnapshot(), CorrespondenceAnalysisOptions))
    End Function

    Private Shared Function RunCore(input As SpreadsheetRangeData, selected As CorrespondenceAnalysisOptions,
                                    cancellation As CancellationToken,
                                    Optional progress As Action(Of Integer) = Nothing,
                                    Optional officeRetention As Boolean = False) As CorrespondenceAnalysisResult
        Dim prepared = Prepare(input, selected, cancellation, materialize:=True)
        If prepared.Validation.HasErrors Then Throw New SpreadsheetInputValidationException(prepared.Validation)

        Dim fit As New CA
        Dim completed As Integer = 0
        Dim onFitProgress As Action(Of Integer) = Nothing
        If progress IsNot Nothing Then
            onFitProgress = Sub(value)
                                If value > completed Then
                                    completed = value
                                    progress(value)
                                End If
                            End Sub
        End If
        Dim projection As MultivariateComponentProjection
        Dim names = prepared.Columns.Select(Function(column) column.Name).ToArray()
        Dim sourceRows = Enumerable.Range(0, prepared.Rows.Length).Select(
            Function(index) If(prepared.SourceRow(index).WorksheetRow > 0,
                               prepared.SourceRow(index).WorksheetRow, prepared.SourceRow(index).SelectedRow)).ToArray()
        If selected.Multiple Then
            fit.DataMultiple(prepared.Categories, names, cancellation, MaximumDensePositions, MaximumBurtPositions)
            fit.CalculatePortable(cancellation, onFitProgress)
            Dim intent As New MultivariateInputIntent(MultivariateAnalysisKind.MCA, prepared.Rows.Length, prepared.Columns.Length,
                names, sourceRows, sourceColumnKeys:=prepared.Columns.Select(AddressOf CorrespondenceReport.ColumnKey).ToArray())
            Dim transform As New MultivariateMcaTransformIntent(intent, prepared.HasHeader)
            Dim rawShape As New MultivariateArrayShape(prepared.Rows.Length, prepared.Columns.Length)
            projection = MultivariateComponentProjectionPolicy.Mca(transform, fit, rawShape, usePositionalCategoryOwnership:=True)
        Else
            fit.data(prepared.Counts, prepared.RowLabels, names)
            fit.CalculatePortable(cancellation, onFitProgress)
            Dim countInput As MultivariateContingencyInput
            If selected.RowLabels Then
                Dim sourceNames = {"Row label"}.Concat(names).ToArray()
                countInput = MultivariateCorrespondenceInputPolicy.Labelled(prepared.Rows.Length, sourceNames.Length,
                    sourceNames, sourceRows, prepared.RowLabels)
            Else
                countInput = MultivariateCorrespondenceInputPolicy.Unlabelled(prepared.Rows.Length, names.Length, names, sourceRows)
            End If
            projection = MultivariateComponentProjectionPolicy.SimpleCa(countInput, fit, prepared.Counts)
        End If
        cancellation.ThrowIfCancellationRequested()
        If fit.Eigenvalues.Any(Function(value) Double.IsNaN(value) OrElse Double.IsInfinity(value)) Then
            Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
                Issue("correspondence.fit", "The standardized residual matrix did not produce finite inertias.", "data")}))
        End If
        Dim output As OutputDocument
        Dim compact = officeRetention AndAlso (Not selected.Multiple OrElse prepared.Columns.Length = 1) AndAlso
            RetainedPositions(prepared, fit) > OfficeOutputPlanAdapter.MaximumPreparedCells
        If compact AndAlso RetainedPositions(prepared, fit) > CorrespondenceCellBuffer.MaximumCells Then
            output = RetainedCapacityDiagnostic()
        Else
            Dim onReportProgress As Action = Nothing
            If progress IsNot Nothing Then
                onReportProgress = Sub()
                                       completed += 1
                                       progress(completed)
                                   End Sub
            End If
            Try
                output = CorrespondenceReport.Create(prepared, projection, fit, selected.IncludePlots,
                                                     cancellation, compact, onReportProgress)
            Catch ex As CorrespondenceReportCapacityException When compact
                output = RetainedCapacityDiagnostic()
            End Try
        End If
        Return New CorrespondenceAnalysisResult(fit, projection, prepared, output)
    End Function

    Friend Shared Function RetainedCapacityDiagnostic() As OutputDocument
        Return New OutputDocument({New OutputDiagnosticArtifact("correspondence-retained-capacity",
            OutputDiagnosticSeverity.Fault, "correspondence.retained-capacity",
            "The correspondence fit completed, but its complete report exceeds the retained data budget. Select a smaller input range.", "output")})
    End Function

    Private Shared Function RetainedPositions(input As PreparedCorrespondenceInput, fit As CA) As Long
        Dim rows As Long = input.Rows.Length
        Dim columns As Long = fit.ColMass.Length
        Dim axes As Long = fit.FactorCount
        Dim spectrum As Long = 4L * (axes + 2)
        If fit.IsMultiple Then
            Return 22L + (columns + 3L) * (columns + 2L) + spectrum +
                (columns + 2L) * (11L + 7L * axes) + (rows + 3L) * (columns + input.Columns.Length + 2L) +
                If(input.Validation.HasWarnings, 6L * (input.Validation.Issues.Count + 2L), 0L)
        End If
        Return 24L + (rows + 2L) * (columns + 1L) + spectrum + (rows + columns + 4L) * (9L + 6L * axes)
    End Function

    Private Shared Function Prepare(input As SpreadsheetRangeData, options As CorrespondenceAnalysisOptions,
                                    cancellation As CancellationToken, materialize As Boolean) As PreparedCorrespondenceInput
        cancellation.ThrowIfCancellationRequested()
        If options.Header <> SpreadsheetHeaderMode.None AndAlso options.Header <> SpreadsheetHeaderMode.Required Then
            Return Reject(Issue("correspondence.header", "Choose whether the selection has column headings.", "header"))
        End If
        If input Is Nothing OrElse input.RowCount <= 0 OrElse input.ColumnCount <= 0 Then
            Return Reject(Issue("correspondence.source", "Select one rectangular worksheet range.", "range"))
        End If
        If Not FitsInputPositions(input.RowCount, input.ColumnCount) Then
            Return Reject(Issue("correspondence.capacity", "The captured source exceeds the 500,000 position correspondence input capacity.", "range"))
        End If
        If options.Multiple AndAlso options.RowLabels Then
            Return Reject(Issue("mca.shape", "Each selected MCA column must contain a categorical variable.", "columns"))
        End If
        Dim firstColumn = If(options.RowLabels, 1, 0)
        Dim columnCount = input.ColumnCount - firstColumn
        If columnCount > MaximumFitColumns Then
            Return Reject(Issue("correspondence.capacity", "The fitted correspondence matrix supports at most 256 columns.", "columns"))
        End If
        If Not TryCaptureCoordinates(input) Then
            Return Reject(Issue("correspondence.source", "The captured source does not match the worksheet range coordinates.", "range"))
        End If

        Dim parsed = RectangularCategoricalParsers.ParseDataFrame(input, New SpreadsheetDataFrameParseOptions With {
            .Header = SpreadsheetHeaderMode.None, .RejectDuplicateNames = False}, cancellation)
        If Not parsed.Success Then Return New PreparedCorrespondenceInput(Nothing, False, Nothing, Nothing, parsed.Validation)
        Dim frame = parsed.Data
        Dim hasHeader = options.Header = SpreadsheetHeaderMode.Required
        Dim firstRow = If(hasHeader, 1, 0)
        Dim rowCount = frame.RowCount - firstRow
        If options.Multiple Then
            If rowCount < 1 OrElse columnCount < 1 Then
                Return Reject(Issue("mca.shape", "MCA requires at least one observation and one selected variable.", "data"))
            End If
        ElseIf rowCount < 2 OrElse columnCount < 2 Then
            Return Reject(Issue("ca.shape", "Correspondence analysis requires at least two count rows and two count columns.", "counts"))
        End If

        Dim issues As New List(Of SpreadsheetValidationIssue)
        Dim columns(columnCount - 1) As SpreadsheetFrameColumn
        For index = 0 To columnCount - 1
            Dim source = frame.Columns(firstColumn + index)
            Dim name = If(options.Multiple, "Variable ", "Col ") & Number(index + 1)
            If hasHeader Then
                Dim header = frame.Cell(0, firstColumn + index)
                name = CellText(header)
                If String.IsNullOrWhiteSpace(name) Then
                    issues.Add(Issue("correspondence.header-value", "A column heading must have a value.", "header", header))
                    Continue For
                End If
            End If
            columns(index) = New SpreadsheetFrameColumn(name, source.SelectedColumn, source.WorksheetColumn)
        Next
        If issues.Count > 0 Then Return New PreparedCorrespondenceInput(frame, hasHeader, columns, Nothing, New SpreadsheetValidationReport(issues))
        Return If(options.Multiple, PrepareCategories(frame, firstRow, columns, issues, cancellation, materialize),
            PrepareCounts(frame, firstRow, firstColumn, columns, issues, cancellation, materialize))
    End Function

    Friend Shared Function FitsInputPositions(rows As Integer, columns As Integer) As Boolean
        Return CLng(rows) * columns <= MaximumInputPositions
    End Function

    Friend Shared Function FitsCategoryPositions(rows As Integer, levels As Integer) As Boolean
        Return CLng(levels) * levels <= MaximumBurtPositions AndAlso CLng(rows) * levels <= MaximumDensePositions
    End Function

    Private Shared Function PrepareCounts(frame As SpreadsheetRectangularDataFrameInput, firstRow As Integer, firstColumn As Integer,
                                          columns As SpreadsheetFrameColumn(), issues As List(Of SpreadsheetValidationIssue),
                                          cancellation As CancellationToken, materialize As Boolean) As PreparedCorrespondenceInput
        Dim rows = Enumerable.Range(firstRow, frame.RowCount - firstRow).ToArray()
        Dim counts As Integer(,) = Nothing
        If materialize Then ReDim counts(rows.Length - 1, columns.Length - 1)
        Dim rowTotals(rows.Length - 1) As Long
        Dim columnTotals(columns.Length - 1) As Long
        Dim labels As String() = If(materialize, New String(rows.Length - 1) {}, Nothing)
        Dim total As Long = 0
        For row = 0 To rows.Length - 1
            cancellation.ThrowIfCancellationRequested()
            If firstColumn = 0 Then
                If materialize Then labels(row) = "Row " & Number(row + 1)
            Else
                Dim labelCell = frame.Cell(rows(row), 0)
                Dim label = CellText(labelCell)
                If materialize Then labels(row) = label
                If String.IsNullOrWhiteSpace(label) Then
                    issues.Add(Issue("ca.row-label", "The selected row-label column must identify every count row.", "rows", labelCell))
                End If
            End If
            For column = 0 To columns.Length - 1
                Dim cell = frame.Cell(rows(row), firstColumn + column)
                Select Case cell.Kind
                    Case SpreadsheetCellKind.Blank
                        issues.Add(Issue("ca.count-missing", "A count is missing. Enter 0 explicitly for a zero count.", "counts", cell))
                    Case SpreadsheetCellKind.CellError
                        issues.Add(Issue("ca.count-error", "A count cell contains a worksheet error.", "counts", cell))
                    Case SpreadsheetCellKind.Number
                        Dim value = cell.NumberValue
                        If value < 0.0R OrElse value > Integer.MaxValue OrElse value <> Math.Truncate(value) Then
                            issues.Add(Issue("ca.count-range", "A count must be a whole number from 0 to 2,147,483,647.", "counts", cell))
                        Else
                            Dim count = CInt(value)
                            If materialize Then counts(row, column) = count
                            rowTotals(row) += count
                            columnTotals(column) += count
                            total += count
                        End If
                    Case Else
                        issues.Add(Issue("ca.count-type", "Counts must be numeric worksheet cells.", "counts", cell))
                End Select
            Next
        Next
        If issues.Count = 0 Then
            If total = 0 Then
                issues.Add(Issue("ca.zero-total", "The contingency table has no observations.", "counts"))
            Else
                For row = 0 To rows.Length - 1
                    If (row And 255) = 0 Then cancellation.ThrowIfCancellationRequested()
                    If rowTotals(row) = 0 Then issues.Add(Issue("ca.zero-row", "Every count row must have a positive total.", "rows",
                                                              frame.Cell(rows(row), firstColumn)))
                Next
                For column = 0 To columns.Length - 1
                    If columnTotals(column) = 0 Then issues.Add(Issue("ca.zero-column", "Every count column must have a positive total.", "columns",
                                                                     frame.Cell(firstRow, firstColumn + column)))
                Next
            End If
        End If
        ' At most 500,000 Int32 counts gives a total below 2^53, exactly representable in Double.
        Return New PreparedCorrespondenceInput(frame, firstRow > 0, columns, rows, New SpreadsheetValidationReport(issues)) With {
            .Counts = counts, .RowLabels = labels, .GrandTotal = total}
    End Function

    Private Shared Function PrepareCategories(frame As SpreadsheetRectangularDataFrameInput, firstRow As Integer,
                                              columns As SpreadsheetFrameColumn(), issues As List(Of SpreadsheetValidationIssue),
                                              cancellation As CancellationToken, materialize As Boolean) As PreparedCorrespondenceInput
        Dim rows As New List(Of Integer)
        Dim values(columns.Length - 1) As String
        Dim distinct = columns.Select(Function(column) New HashSet(Of String)(StringComparer.Ordinal)).ToArray()
        Dim countLevels = 0
        For row = firstRow To frame.RowCount - 1
            cancellation.ThrowIfCancellationRequested()
            Dim bad As SpreadsheetFrameCell = Nothing
            For column = 0 To columns.Length - 1
                Dim cell = frame.Cell(row, column)
                values(column) = CA.NormalizeCategory(CellText(cell))
                If values(column).Length = 0 AndAlso bad Is Nothing Then bad = cell
            Next
            If bad IsNot Nothing Then
                issues.Add(Issue("mca.row-excluded",
                    If(bad.Kind = SpreadsheetCellKind.CellError, "An observation contains a worksheet error and was excluded.",
                       "An observation has a missing category and was excluded."), "data", bad, SpreadsheetValidationSeverity.Warning))
                Continue For
            End If
            rows.Add(row)
            For column = 0 To columns.Length - 1
                If distinct(column).Add(values(column)) Then countLevels += 1
            Next
            If Not FitsCategoryPositions(rows.Count, countLevels) Then
                issues.Insert(0, Issue("mca.capacity", "The complete indicator or Burt table exceeds the dense correspondence capacity (500,000 indicator cells or 256 levels).", "data"))
                Return New PreparedCorrespondenceInput(frame, firstRow > 0, columns, rows.ToArray(), New SpreadsheetValidationReport(issues))
            End If
        Next
        If rows.Count = 0 Then
            issues.Insert(0, Issue("mca.shape", "MCA requires at least one complete categorical observation.", "data"))
            Return New PreparedCorrespondenceInput(frame, firstRow > 0, columns, rows.ToArray(), New SpreadsheetValidationReport(issues))
        End If
        Dim raw As String(,) = Nothing
        If materialize Then
            ReDim raw(rows.Count - 1, columns.Length - 1)
            For row = 0 To rows.Count - 1
                cancellation.ThrowIfCancellationRequested()
                For column = 0 To columns.Length - 1
                    raw(row, column) = CA.NormalizeCategory(CellText(frame.Cell(rows(row), column)))
                Next
            Next
        End If
        Return New PreparedCorrespondenceInput(frame, firstRow > 0, columns, rows.ToArray(), New SpreadsheetValidationReport(issues)) With {
            .Categories = raw, .GrandTotal = CLng(rows.Count) * columns.Length}
    End Function

    Friend Shared Function TryCaptureCoordinates(ByRef input As SpreadsheetRangeData) As Boolean
        If input.StartRow < 0 OrElse input.StartColumn < 0 OrElse
            CLng(input.StartRow) + input.RowCount - 1 > Integer.MaxValue OrElse
            CLng(input.StartColumn) + input.ColumnCount - 1 > Integer.MaxValue Then Return False
        If input.AddressDialect <> SpreadsheetAddressDialect.ExcelA1 OrElse String.IsNullOrWhiteSpace(input.Address) Then Return True
        Try
            Dim address = SpreadsheetRangeAddress.Parse(input.Address, input.WorksheetName)
            If address.RowCount <> input.RowCount OrElse address.ColumnCount <> input.ColumnCount OrElse
                (input.StartRow > 0 AndAlso address.StartRow <> input.StartRow) OrElse
                (input.StartColumn > 0 AndAlso address.StartColumn <> input.StartColumn) Then Return False
            Dim columnCount = input.ColumnCount
            If (input.StartRow = 0 OrElse input.StartColumn = 0 OrElse String.IsNullOrWhiteSpace(input.WorksheetName)) AndAlso
                input.Rows IsNot Nothing AndAlso input.Rows.Count = input.RowCount AndAlso
                input.Rows.All(Function(row) row IsNot Nothing AndAlso row.Count = columnCount) Then
                input = SpreadsheetSelectionTransport.Copy(input)
                input.StartRow = address.StartRow
                input.StartColumn = address.StartColumn
                input.WorksheetName = address.WorksheetName
            End If
            Return True
        Catch ex As ArgumentException
            Return False
        End Try
    End Function

    Friend Shared Function CellText(cell As SpreadsheetFrameCell) As String
        Select Case cell.Kind
            Case SpreadsheetCellKind.Text : Return cell.TextValue
            Case SpreadsheetCellKind.Number : Return cell.NumberValue.ToString("R", CultureInfo.InvariantCulture)
            Case SpreadsheetCellKind.Bool : Return cell.BooleanValue.ToString()
            Case Else : Return String.Empty
        End Select
    End Function

    Private Shared Function Reject(issue As SpreadsheetValidationIssue) As PreparedCorrespondenceInput
        Return New PreparedCorrespondenceInput(Nothing, False, Nothing, Nothing, New SpreadsheetValidationReport({issue}))
    End Function

    Private Shared Function Issue(code As String, message As String, field As String, Optional cell As SpreadsheetFrameCell = Nothing,
                                  Optional severity As SpreadsheetValidationSeverity = SpreadsheetValidationSeverity.Error) As SpreadsheetValidationIssue
        If cell Is Nothing Then Return New SpreadsheetValidationIssue(code, severity, message, field)
        Return New SpreadsheetValidationIssue(code, severity, message, field,
            cell.SelectedRow, cell.SelectedColumn, cell.WorksheetRow, cell.WorksheetColumn)
    End Function

    Friend Shared Function Number(value As Integer) As String
        Return value.ToString(CultureInfo.InvariantCulture)
    End Function
End Class


Friend NotInheritable Class CorrespondenceReportCapacityException
    Inherits Exception
End Class
