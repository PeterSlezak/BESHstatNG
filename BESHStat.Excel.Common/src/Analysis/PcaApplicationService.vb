Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Multivariate

Public NotInheritable Class PcaAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Private _numericColumns As IReadOnlyList(Of Integer)

    Public Property Header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Required
    Public Property Correlation As Boolean = True
    Public Property Retention As MultivariatePcaRetention = MultivariatePcaRetention.Eigenvalue
    Public Property Eigenvalue As Double = 1.0R
    Public Property FixedCount As Integer = 2
    Public Property VariancePercent As Double = 80.0R
    Public Property LabelColumnIndex As Integer = -1
    Public Property GroupColumnIndex As Integer = -1
    Public Property IncludePlots As Boolean = True

    '''''' <summary>Zero-based source positions in requested analysis order. By default use every non-role column.</summary>
    Public Property NumericColumnIndices As IReadOnlyList(Of Integer)
        Get
            Return _numericColumns
        End Get
        Set(value As IReadOnlyList(Of Integer))
            _numericColumns = If(value Is Nothing, Nothing, Array.AsReadOnly(value.ToArray()))
        End Set
    End Property
End Class

Public NotInheritable Class PcaAnalysisResult
    Friend Sub New(fit As PcaFitResult, matrix As SpreadsheetMatrixInput, validation As SpreadsheetValidationReport, output As OutputDocument)
        Me.Fit = fit
        Me.Matrix = matrix
        Me.Validation = validation
        Me.Output = output
    End Sub

    Public ReadOnly Property Fit As PcaFitResult
    Public ReadOnly Property Matrix As SpreadsheetMatrixInput
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property Output As OutputDocument
    Public ReadOnly Property Source As SpreadsheetRectangularDataFrameInput
        Get
            Return Matrix.Source
        End Get
    End Property
    Public ReadOnly Property Rows As IReadOnlyList(Of SpreadsheetAdvancedRow)
        Get
            Return Matrix.Rows
        End Get
    End Property
    Public ReadOnly Property Variables As IReadOnlyList(Of SpreadsheetFrameColumn)
        Get
            Return Matrix.Columns
        End Get
    End Property
End Class

Public NotInheritable Class PcaApplicationService
    ' The full spectrum, matrix and basis are retained, so the variable dimension has a
    ' separate limit. The row axis follows the host's ordinary input allowance.
    Public Const MaximumVariables As Integer = 256

    Private Sub New()
    End Sub

    Public Shared Function Validate(input As SpreadsheetRangeData, Optional options As PcaAnalysisOptions = Nothing,
                                    Optional cancellation As CancellationToken = Nothing) As SpreadsheetValidationReport
        Return Prepare(input, Capture(options), cancellation).Validation
    End Function

    Public Shared Function Run(input As SpreadsheetRangeData, Optional options As PcaAnalysisOptions = Nothing,
                               Optional cancellation As CancellationToken = Nothing) As PcaAnalysisResult
        Dim selected = Capture(options)
        Dim parsed = Prepare(input, selected, cancellation)
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Dim requested As Double = If(selected.Retention = MultivariatePcaRetention.Eigenvalue, selected.Eigenvalue,
            If(selected.Retention = MultivariatePcaRetention.Fixed, CDbl(selected.FixedCount), selected.VariancePercent))
        Dim fit As PcaFitResult
        Try
            fit = PCA.FitPortable(parsed.Data.ToArray(), selected.Correlation, selected.Retention.ToString(), requested, cancellation)
        Catch ex As ArgumentException
            Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
                New SpreadsheetValidationIssue("pca.fit", SpreadsheetValidationSeverity.Error, ex.Message, "data")}))
        End Try
        Dim output = PcaReport.Create(fit, parsed.Data, parsed.Validation, selected.IncludePlots, cancellation)
        Return New PcaAnalysisResult(fit, parsed.Data, parsed.Validation, output)
    End Function

    Private Shared Function Capture(options As PcaAnalysisOptions) As PcaAnalysisOptions
        Return If(options Is Nothing, New PcaAnalysisOptions(), DirectCast(options.CaptureSnapshot(), PcaAnalysisOptions))
    End Function

    Private Shared Function Prepare(input As SpreadsheetRangeData, options As PcaAnalysisOptions,
                                    cancellation As CancellationToken) As SpreadsheetTypedParseResult(Of SpreadsheetMatrixInput)
        cancellation.ThrowIfCancellationRequested()
        Dim issues As New List(Of SpreadsheetValidationIssue)
        If options.Header <> SpreadsheetHeaderMode.Required AndAlso options.Header <> SpreadsheetHeaderMode.None Then
            issues.Add(New SpreadsheetValidationIssue("pca.header", SpreadsheetValidationSeverity.Error, "Choose whether the selection has headings.", "header"))
        End If
        Select Case options.Retention
            Case MultivariatePcaRetention.Eigenvalue
                If Not (options.Eigenvalue >= 1.0R AndAlso options.Eigenvalue <= 100.0R) Then
                    issues.Add(New SpreadsheetValidationIssue("pca.eigenvalue", SpreadsheetValidationSeverity.Error,
                        "Enter an eigenvalue threshold from 1 to 100.", "options.eigenvalue"))
                End If
            Case MultivariatePcaRetention.Fixed
                If options.FixedCount < 1 OrElse options.FixedCount > 100 Then
                    issues.Add(New SpreadsheetValidationIssue("pca.fixed-count", SpreadsheetValidationSeverity.Error,
                        "Enter a whole component count from 1 to 100.", "options.fixedCount"))
                End If
            Case MultivariatePcaRetention.Variance
                If Not (options.VariancePercent >= 1.0R AndAlso options.VariancePercent <= 99.0R) Then
                    issues.Add(New SpreadsheetValidationIssue("pca.variance-percent", SpreadsheetValidationSeverity.Error,
                        "Enter an explained variance percentage from 1 to 99.", "options.variancePercent"))
                End If
            Case Else
                issues.Add(New SpreadsheetValidationIssue("pca.retention", SpreadsheetValidationSeverity.Error, "Choose a component selection rule.", "options.retention"))
        End Select
        If issues.Count > 0 Then Return Finish(Nothing, issues)

        Dim address As SpreadsheetRangeAddress = Nothing
        If input IsNot Nothing Then
            Try
                address = VerifySourceAddress(input)
            Catch ex As ArgumentException
                issues.Add(New SpreadsheetValidationIssue("pca.source", SpreadsheetValidationSeverity.Error, ex.Message, "range"))
                Return Finish(Nothing, issues)
            End Try
        End If
        Dim frameOptions As New SpreadsheetDataFrameParseOptions With {.Header = options.Header, .RejectDuplicateNames = False}
        Dim frame = RectangularCategoricalParsers.ParseDataFrame(input, frameOptions, cancellation)
        issues.AddRange(frame.Validation.Issues)
        If Not frame.Success Then Return Finish(Nothing, issues)
        Dim source = frame.Data
        If address IsNot Nothing AndAlso (input.StartRow = 0 OrElse input.StartColumn = 0 OrElse
           String.IsNullOrEmpty(input.WorksheetName) AndAlso address.WorksheetName.Length > 0) Then
            Dim captured = SpreadsheetSelectionTransport.Copy(input)
            captured.StartRow = address.StartRow
            captured.StartColumn = address.StartColumn
            captured.WorksheetName = address.WorksheetName
            If String.IsNullOrEmpty(captured.WorkbookName) Then captured.WorkbookName = address.WorkbookName
            source = RectangularCategoricalParsers.ParseDataFrame(captured, frameOptions, cancellation).Data
        End If
        Dim label = options.LabelColumnIndex
        Dim group = options.GroupColumnIndex
        If label < -1 OrElse label >= source.ColumnCount OrElse group < -1 OrElse group >= source.ColumnCount OrElse (label >= 0 AndAlso label = group) Then
            issues.Add(New SpreadsheetValidationIssue("pca.roles", SpreadsheetValidationSeverity.Error,
                "Choose distinct source columns for the observation label and group.", "options.roles"))
            Return Finish(Nothing, issues)
        End If
        Dim indices = If(options.NumericColumnIndices, Enumerable.Range(0, source.ColumnCount).
            Where(Function(index) index <> label AndAlso index <> group).ToArray())
        If indices.Count = 0 OrElse indices.Count > MaximumVariables OrElse indices.Distinct().Count() <> indices.Count OrElse
           indices.Any(Function(index) index < 0 OrElse index >= source.ColumnCount OrElse index = label OrElse index = group) Then
            issues.Add(New SpreadsheetValidationIssue("pca.variables", SpreadsheetValidationSeverity.Error,
                "Select from 1 to 256 distinct numeric variables, excluding label and group columns.", "columns"))
            Return Finish(Nothing, issues)
        End If

        Dim columns As New List(Of SpreadsheetFrameColumn)
        For Each index In indices
            Dim column = source.Columns(index)
            Dim name = If(options.Header = SpreadsheetHeaderMode.Required, input.Rows(0)(index).TextValue, column.Name)
            columns.Add(New SpreadsheetFrameColumn(name, column.SelectedColumn, column.WorksheetColumn))
        Next

        Dim rows As New List(Of SpreadsheetAdvancedRow)
        Dim variableCount = indices.Count
        Dim varied(variableCount - 1) As Boolean
        For Each sourceRow In source.Rows
            cancellation.ThrowIfCancellationRequested()
            Dim invalid As SpreadsheetFrameCell = Nothing
            For Each index In indices
                Dim cell = sourceRow(index)
                If cell.Kind = SpreadsheetCellKind.Number Then Continue For
                invalid = cell
                Exit For
            Next
            If invalid IsNot Nothing Then
                Dim reason = If(invalid.Kind = SpreadsheetCellKind.Blank, "A measurement is blank.",
                    If(invalid.Kind = SpreadsheetCellKind.CellError, "A measurement contains a worksheet error.", "A measurement is not a numeric cell."))
                issues.Add(CellIssue("pca.row-excluded", reason, invalid))
                Continue For
            End If
            Dim labelCell = If(label < 0, Nothing, sourceRow(label))
            Dim groupCell = If(group < 0, Nothing, sourceRow(group))
            Dim groupLevel As SpreadsheetCategoryValue = Nothing
            If groupCell IsNot Nothing AndAlso groupCell.Kind <> SpreadsheetCellKind.Blank Then
                If groupCell.Kind = SpreadsheetCellKind.CellError Then
                    issues.Add(CellIssue("pca.group-unavailable", "A group cell has a worksheet error. Its observation remains ungrouped.", groupCell))
                Else
                    groupLevel = New SpreadsheetCategoryValue(groupCell.ToCellValue())
                End If
            End If
            If labelCell?.Kind = SpreadsheetCellKind.CellError Then
                issues.Add(CellIssue("pca.label-unavailable", "A label cell has a worksheet error. The source row identifies its observation.", labelCell))
            End If
            Dim values(variableCount - 1) As SpreadsheetNumericObservation
            For variable = 0 To variableCount - 1
                Dim cell = sourceRow(indices(variable))
                values(variable) = New SpreadsheetNumericObservation(cell.NumberValue, cell.SelectedRow, cell.SelectedColumn,
                                                                    cell.WorksheetRow, cell.WorksheetColumn)
                If rows.Count > 0 AndAlso Not varied(variable) Then
                    varied(variable) = cell.NumberValue <> rows(0).Values(variable).Value
                End If
            Next
            rows.Add(New SpreadsheetAdvancedRow(values, labelCell, groupCell, Nothing, Nothing, Nothing, Nothing, groupLevel))
        Next
        If rows.Count < 2 Then
            issues.Insert(0, New SpreadsheetValidationIssue("pca.rows", SpreadsheetValidationSeverity.Error,
                "PCA requires at least two complete numeric observations.", "rows"))
            Return Finish(Nothing, issues)
        End If
        Dim firstConstant = Array.IndexOf(varied, False)
        If options.Correlation AndAlso firstConstant >= 0 Then
            Dim column = columns(firstConstant)
            issues.Insert(0, New SpreadsheetValidationIssue("pca.constant-variable", SpreadsheetValidationSeverity.Error,
                "Correlation PCA requires nonconstant variables.", "columns", selectedColumn:=column.SelectedColumn,
                worksheetColumn:=column.WorksheetColumn))
            Return Finish(Nothing, issues)
        End If
        If Array.IndexOf(varied, True) < 0 Then
            issues.Insert(0, New SpreadsheetValidationIssue("pca.zero-variance", SpreadsheetValidationSeverity.Error,
                "Covariance PCA requires positive total variance.", "data"))
            Return Finish(Nothing, issues)
        End If
        Return Finish(New SpreadsheetMatrixInput(source, columns, rows, input.DateSerialOrigin), issues)
    End Function

    Private Shared Function VerifySourceAddress(input As SpreadsheetRangeData) As SpreadsheetRangeAddress
        If CLng(input.StartRow) + input.RowCount - 1 > Integer.MaxValue OrElse
           CLng(input.StartColumn) + input.ColumnCount - 1 > Integer.MaxValue Then
            Throw New ArgumentException("The selected matrix exceeds the source coordinate limits.")
        End If
        If input.AddressDialect <> SpreadsheetAddressDialect.ExcelA1 OrElse String.IsNullOrWhiteSpace(input.Address) Then Return Nothing
        Dim address = SpreadsheetRangeAddress.Parse(input.Address, input.WorksheetName)
        If address.RowCount <> input.RowCount OrElse address.ColumnCount <> input.ColumnCount OrElse
           (input.StartRow > 0 AndAlso address.StartRow <> input.StartRow) OrElse
           (input.StartColumn > 0 AndAlso address.StartColumn <> input.StartColumn) OrElse
           (address.WorkbookName.Length > 0 AndAlso Not String.IsNullOrEmpty(input.WorkbookName) AndAlso
            Not String.Equals(input.WorkbookName, address.WorkbookName, StringComparison.OrdinalIgnoreCase)) Then
            Throw New ArgumentException("The selected matrix dimensions or coordinates do not match its A1 range.")
        End If
        Return address
    End Function

    Private Shared Function CellIssue(code As String, message As String, cell As SpreadsheetFrameCell) As SpreadsheetValidationIssue
        Return New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Warning, message, "data", cell.SelectedRow,
                                             cell.SelectedColumn, cell.WorksheetRow, cell.WorksheetColumn)
    End Function

    Private Shared Function Finish(data As SpreadsheetMatrixInput, issues As List(Of SpreadsheetValidationIssue)) As SpreadsheetTypedParseResult(Of SpreadsheetMatrixInput)
        Return New SpreadsheetTypedParseResult(Of SpreadsheetMatrixInput)(data, New SpreadsheetValidationReport(issues))
    End Function
End Class
