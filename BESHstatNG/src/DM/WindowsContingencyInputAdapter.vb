Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Excel.Common

''' <summary>Host-free conversion after Windows acquisition; no active Excel state, controls or writes.</summary>
Public NotInheritable Class WindowsContingencyInputAdapter
    Private Sub New()
    End Sub
    ''' <summary>Capture raw producer values, retaining the original raw row IDs.
    ''' Retained physical transport is used where present; older normalized imports cannot recover native error payloads or unknown columns.</summary>
    Public Shared Function ParseWorksheet(imported As DataObj, options As SpreadsheetContingencyCountParseOptions,
                                          Optional twoByTwo As Boolean = False) As SpreadsheetTypedParseResult(Of ContingencyCountSelection)
        Dim prepared = PrepareWorksheet(imported, options, twoByTwo)
        Return New SpreadsheetTypedParseResult(Of ContingencyCountSelection)(If(prepared.Success, prepared.Data.Selection, Nothing), prepared.Validation)
    End Function

    Private Shared Function NativePolicy() As SpreadsheetCellPolicyOptions
        Return New SpreadsheetCellPolicyOptions With {.Errors = SpreadsheetErrorPolicy.TreatAsMissing,
            .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText,
            .NumericText = If(CultureInfo.CurrentCulture.Equals(CultureInfo.InvariantCulture), SpreadsheetNumericTextPolicy.Invariant, SpreadsheetNumericTextPolicy.ExplicitCulture),
            .NumericCultureName = CultureInfo.CurrentCulture.Name}
    End Function
    Private Shared Function EqualNumber(a As Double, b As Double) As Boolean
        Return (Double.IsNaN(a) AndAlso Double.IsNaN(b)) OrElse BitConverter.DoubleToInt64Bits(a) = BitConverter.DoubleToInt64Bits(b)
    End Function
    Private Shared Function SameRaw(a As Object, b As Object) As Boolean
        If a Is Nothing OrElse b Is Nothing Then Return a Is Nothing AndAlso b Is Nothing
        If a.GetType() IsNot b.GetType() Then Return False
        If TypeOf a Is Double Then Return BitConverter.DoubleToInt64Bits(CDbl(a)) = BitConverter.DoubleToInt64Bits(CDbl(b))
        If TypeOf a Is Single Then Return BitConverter.ToInt32(BitConverter.GetBytes(CSng(a)), 0) = BitConverter.ToInt32(BitConverter.GetBytes(CSng(b)), 0)
        Return a.Equals(b)
    End Function
    Private Shared Function RefuseSource(code As String, message As String) As SpreadsheetTypedParseResult(Of PreparedContingencyInput)
        Return New SpreadsheetTypedParseResult(Of PreparedContingencyInput)(Nothing, New SpreadsheetValidationReport({New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, "source")}))
    End Function
    ''' <summary>Freeze mutable native arrays and consume retained physical transport when available.
    ''' Earlier import paths without that sidecar retain only their captured row IDs and unknown columns.</summary>
    Public Shared Function PrepareWorksheet(imported As DataObj, options As SpreadsheetContingencyCountParseOptions,
                                            Optional twoByTwo As Boolean = False) As SpreadsheetTypedParseResult(Of PreparedContingencyInput)
        Return PrepareWorksheet(imported, options, twoByTwo, stackedStrata:=False)
    End Function

    Public Shared Function PrepareMantelHaenszel(imported As DataObj) As SpreadsheetTypedParseResult(Of MantelHaenszelInput)
        Return MantelHaenszelInput.FromPreparedCounts(PrepareWorksheet(imported, MantelHaenszelInput.StackedCountOptions(),
            twoByTwo:=False, stackedStrata:=True))
    End Function

    Private Shared Function PrepareWorksheet(imported As DataObj, options As SpreadsheetContingencyCountParseOptions,
                                            twoByTwo As Boolean, stackedStrata As Boolean) As SpreadsheetTypedParseResult(Of PreparedContingencyInput)
        If imported Is Nothing OrElse imported.CoreTable Is Nothing Then Return CategoricalInputPreparation.PrepareCounts(Nothing, options)
        Dim physical = ExcelDnaDataImporter.GetPhysicalImportEvidence(imported.CoreTable)
        Dim table = imported.CoreTable.Clone()
        If table.NumericMatrix Is Nothing OrElse table.NumericMatrix.GetLength(0) <> table.RowCount OrElse table.NumericMatrix.GetLength(1) <> table.ColumnCount Then
            Return RefuseSource("contingency.source-state", "The captured raw and numeric matrix shapes disagree.")
        End If
        Dim policy = NativePolicy()
        If physical IsNot Nothing Then
            If Not physical.Success Then Return New SpreadsheetTypedParseResult(Of PreparedContingencyInput)(Nothing, physical.Validation)
            Dim expected As CoreDataTable
            Try
                expected = physical.Data.ToCoreDataTable(table.ColumnNames, policy)
            Catch ex As SpreadsheetInputValidationException
                Return New SpreadsheetTypedParseResult(Of PreparedContingencyInput)(Nothing, ex.Report)
            Catch ex As ArgumentException
                Return RefuseSource("contingency.source-state", ex.Message)
            End Try
            If expected.RowCount <> table.RowCount OrElse expected.ColumnCount <> table.ColumnCount OrElse table.RowIds Is Nothing OrElse
                Not expected.RowIds.SequenceEqual(table.RowIds) OrElse expected.FirstSourceRow <> table.FirstSourceRow OrElse expected.FirstSourceColumn <> table.FirstSourceColumn OrElse
                table.SourceInfo Is Nothing OrElse table.SourceInfo.SheetName <> expected.SourceInfo.SheetName OrElse table.SourceInfo.FirstSourceRow <> expected.SourceInfo.FirstSourceRow OrElse
                table.SourceInfo.FirstSourceColumn <> expected.SourceInfo.FirstSourceColumn OrElse table.SourceInfo.SourceKind <> expected.SourceInfo.SourceKind Then
                Return RefuseSource("contingency.source-state", "The current native table does not identify the retained physical capture.")
            End If
            For r = 0 To table.RowCount - 1
                For c = 0 To table.ColumnCount - 1
                    If Not SameRaw(expected.ObjectMatrix(r, c), table.ObjectMatrix(r, c)) OrElse Not EqualNumber(expected.NumericMatrix(r, c), table.NumericMatrix(r, c)) Then
                        Return RefuseSource("contingency.source-state", "The current native values no longer match their immutable physical capture.")
                    End If
                Next
            Next
            Dim config = If(options, New SpreadsheetContingencyCountParseOptions())
            If config.CellPolicy Is Nothing Then Return RefuseSource("options.invalid", "Invalid count-table options.")
            ' Match the established native import conversion before strict exact-integer count admission.
            policy.AllowBooleanNumbers = config.CellPolicy.AllowBooleanNumbers
            policy.Errors = config.CellPolicy.Errors
            Dim actual = If(stackedStrata, MantelHaenszelInput.StackedCountOptions(config.HasColumnHeaders),
                New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders = config.HasColumnHeaders, .HasRowLabels = config.HasRowLabels})
            actual.MinimumRows = config.MinimumRows
            actual.MinimumColumns = config.MinimumColumns
            actual.IgnoreTextCase = config.IgnoreTextCase
            actual.TreatMissingAsZero = config.TreatMissingAsZero
            actual.CellPolicy = policy
            Dim prepared = CategoricalInputPreparation.PrepareTransportCounts(physical.Data, actual,
                String.Join(",", physical.Data.Areas.Select(Function(a) a.QualifiedAddress)), physical.Validation.Issues)
            If prepared.Success AndAlso twoByTwo AndAlso (prepared.Data.Table.RowCount <> 2 OrElse prepared.Data.Table.ColumnCount <> 2) Then
                Return RefuseSource("contingency.two-by-two", "Wrong dimensions of input table, 2x2 is expected.")
            End If
            Return prepared
        End If
        Dim configFallback = If(options, New SpreadsheetContingencyCountParseOptions())
        Dim expectedNumeric = CoreDataTable.BuildNumericMatrix(table.ObjectMatrix, CoreDataTable.BuildMissingMask(table.ObjectMatrix))
        Dim snapshot As New SpreadsheetRangeData With {.RowCount = table.RowCount, .ColumnCount = table.ColumnCount,
            .WorksheetName = If(table.SourceInfo Is Nothing, "", table.SourceInfo.SheetName),
            .Address = If(table.SourceInfo Is Nothing, "", table.SourceInfo.Address), .StartRow = 0, .StartColumn = 0}
        For r = 0 To table.RowCount - 1
            Dim row As New List(Of SpreadsheetCellValue)
            For c = 0 To table.ColumnCount - 1
                Dim raw = table.ObjectMatrix(r, c)
                Dim label = options IsNot Nothing AndAlso ((configFallback.HasColumnHeaders AndAlso r = 0) OrElse (configFallback.HasRowLabels AndAlso c = 0))
                If CoreDataTable.IsMissingValue(raw) Then
                    row.Add(SpreadsheetCellValue.BlankCell())
                ElseIf TypeOf raw Is String AndAlso label Then
                    row.Add(SpreadsheetCellValue.TextCell(CStr(raw)))
                ElseIf TypeOf raw Is Boolean Then
                    row.Add(SpreadsheetCellValue.BooleanCell(CBool(raw)))
                ElseIf TypeOf raw Is DateTime Then
                    row.Add(SpreadsheetCellValue.TextCell(DirectCast(raw, DateTime).ToString("O", CultureInfo.InvariantCulture)))
                Else
                    Dim value = table.NumericMatrix(r, c), fallback As Double
                    Dim textFallback = TypeOf raw Is String AndAlso Double.IsNaN(value) AndAlso Double.TryParse(CStr(raw), fallback)
                    If Not EqualNumber(expectedNumeric(r, c), value) AndAlso Not textFallback Then
                        Return RefuseSource("contingency.source-state", "The native raw values and numeric matrix disagree.")
                    End If
                    If Double.IsNaN(value) AndAlso TypeOf raw Is String AndAlso Not Double.TryParse(CStr(raw), value) Then
                        row.Add(SpreadsheetCellValue.TextCell(CStr(raw)))
                    Else
                        row.Add(SpreadsheetCellValue.NumberCell(value))
                    End If
                End If
            Next
            snapshot.Rows.Add(row)
        Next
        Dim validRows = table.RowIds Is Nothing OrElse (table.RowIds.Length = table.RowCount AndAlso table.RowIds.All(Function(r) r > 0) AndAlso
            table.RowIds.Distinct().Count() = table.RowIds.Length AndAlso (table.RowIds.Length = 0 OrElse table.RowIds(0) = table.FirstSourceRow))
        Dim parsed = ContingencyInputPolicy.Parse(snapshot, options, twoByTwo, If(validRows, table.RowIds, Nothing))
        Dim issues As New List(Of SpreadsheetValidationIssue)(parsed.Validation.Issues)
        If Not validRows Then issues.Add(New SpreadsheetValidationIssue("contingency.source-rows", SpreadsheetValidationSeverity.Error,
            "Source rows must match the capture, be positive and unique, and agree with its known first row.", "source.rows"))
        Dim validation As New SpreadsheetValidationReport(issues)
        Return New SpreadsheetTypedParseResult(Of PreparedContingencyInput)(If(validation.HasErrors, Nothing, CategoricalInputPreparation.FromCountSelection(parsed.Data, validation, configFallback)), validation)
    End Function

    Public Shared Function AnalyzePrepared(input As PreparedContingencyInput, options As TwoByTwoReportOptions) As ContingencyReportResult
        Return CategoricalReportPreparation.TwoByTwo(input, options).Report
    End Function

    Public Shared Function AnalyzeRxC(imported As DataObj, options As RxCReportOptions) As ContingencyReportResult
        Dim input = PrepareWorksheet(imported, New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders = False, .HasRowLabels = False})
        If Not input.Success Then Return New ContingencyReportResult(Array.Empty(Of ContingencySemanticTable)(), input.Validation.Issues)
        Return CategoricalReportPreparation.RxC(input.Data, options).Report
    End Function

    Public Shared Function AnalyzeDialog(a As Double, b As Double, c As Double, d As Double, options As TwoByTwoReportOptions) As ContingencyReportResult
        Dim input = ContingencyInputPolicy.FromDialog(a, b, c, d)
        If Not input.Success Then Return New ContingencyReportResult(Array.Empty(Of ContingencySemanticTable)(), input.Validation.Issues)
        Return CategoricalReportPreparation.TwoByTwo(CategoricalInputPreparation.FromCountSelection(input.Data, input.Validation, New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders = False, .HasRowLabels = False}), options).Report
    End Function

    Public Shared Function AnalyzeSelection(input As ContingencyCountSelection, options As TwoByTwoReportOptions) As ContingencyReportResult
        If input Is Nothing Then Return ContingencyReportPolicy.TwoByTwo(Nothing, options)
        Return CategoricalReportPreparation.TwoByTwo(CategoricalInputPreparation.FromCountSelection(input), options).Report
    End Function

    Public Shared Function AnalyzeProportions(mode As ProportionsMode, hypothesis As IndependentProportionsHypothesis,
                                             n1 As Double, r1 As Double, n2 As Double, r2 As Double, both As Double,
                                             alpha As Double, margin As Double) As ContingencyReportResult
        Dim input = CategoricalReportPreparation.PrepareProportions(mode, hypothesis, n1, r1, n2, r2, both, alpha, margin)
        If Not input.Success Then Return New ContingencyReportResult(Array.Empty(Of ContingencySemanticTable)(), input.Validation.Issues)
        Return CategoricalReportPreparation.Proportions(input.Data).Report
    End Function

End Class
