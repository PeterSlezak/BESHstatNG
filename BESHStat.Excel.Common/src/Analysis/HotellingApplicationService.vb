Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric

Public NotInheritable Class HotellingAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional mode As HotellingMeanTestMode = HotellingMeanTestMode.Independent, Optional alpha As Double = 0.05R,
                   Optional header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Required)
        Me.Mode = mode
        Me.Alpha = alpha
        Me.Header = header
    End Sub

    Public ReadOnly Property Mode As HotellingMeanTestMode
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property Header As SpreadsheetHeaderMode
End Class

Public NotInheritable Class HotellingAnalysisResult
    Friend Sub New(fit As HotellingMeanTestResult, first As SpreadsheetMatrixInput, second As SpreadsheetMatrixInput,
                   firstRows As IReadOnlyList(Of SpreadsheetAdvancedRow), secondRows As IReadOnlyList(Of SpreadsheetAdvancedRow),
                   validation As SpreadsheetValidationReport, tables As IEnumerable(Of OutputTableArtifact))
        Me.Fit = fit
        Me.FirstSource = first.Source
        Me.SecondSource = second.Source
        Me.FirstRows = firstRows
        Me.SecondRows = secondRows
        Me.Validation = validation
        Dim tableArray = tables.ToArray()
        Me.Tables = Array.AsReadOnly(tableArray.Select(Function(table, index) New AnalysisTableArtifact(index, table.Model)).ToArray())
        Dim warnings As New List(Of AnalysisWarning)
        For Each issueGroup In validation.Issues.Where(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Warning).
            GroupBy(Function(issue) issue.Code)
            Dim notice = issueGroup.First()
            Dim message = If(issueGroup.Count() = 1, notice.Message,
                String.Format(CultureInfo.InvariantCulture, "{0} occurrences: {1}", issueGroup.Count(), notice.Message))
            warnings.Add(New AnalysisWarning(notice.Code, message, notice.FieldPath))
        Next
        If fit.Mode = HotellingMeanTestMode.Independent Then
            If fit.Unequal Is Nothing Then
                warnings.Add(New AnalysisWarning("hotelling.unequal-unavailable",
                    "The optional unequal-covariance T² approximation is unavailable for these samples.", "inference.unequal"))
            End If
            If Not fit.BoxMProbability.HasValue Then
                warnings.Add(New AnalysisWarning("hotelling.box-m-unavailable",
                    "Box's M requires a usable covariance matrix in each group. The pooled Hotelling test is reported separately.", "inference.boxM"))
            End If
        End If
        Me.Warnings = warnings.AsReadOnly()
        Dim artifacts As New List(Of OutputArtifact)(tableArray)
        For index = 0 To warnings.Count - 1
            Dim warning = warnings(index)
            artifacts.Add(New OutputDiagnosticArtifact("hotelling-warning-" & index.ToString(CultureInfo.InvariantCulture),
                OutputDiagnosticSeverity.Warning, warning.Code, warning.Message, warning.FieldPath))
        Next
        Me.Output = New OutputDocument(artifacts)
    End Sub

    Public ReadOnly Property Fit As HotellingMeanTestResult
    Public ReadOnly Property FirstSource As SpreadsheetRectangularDataFrameInput
    Public ReadOnly Property SecondSource As SpreadsheetRectangularDataFrameInput
    Public ReadOnly Property FirstRows As IReadOnlyList(Of SpreadsheetAdvancedRow)
    Public ReadOnly Property SecondRows As IReadOnlyList(Of SpreadsheetAdvancedRow)
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property Output As OutputDocument
End Class

''' <summary>Admission, provenance, execution and report for the three mean-vector workflows.</summary>
Public NotInheritable Class HotellingApplicationService
    Private Sub New()
    End Sub

    Public Shared Function Validate(input As SpreadsheetRangeSetData, options As HotellingAnalysisOptions,
                                    Optional cancellation As CancellationToken = Nothing) As SpreadsheetValidationReport
        Dim admission = Prepare(input, If(options, New HotellingAnalysisOptions()), cancellation)
        Return admission.Validation
    End Function

    Public Shared Function Run(input As SpreadsheetRangeSetData, options As HotellingAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As HotellingAnalysisResult
        options = If(options, New HotellingAnalysisOptions())
        Dim admission = Prepare(input, options, cancellation)
        If admission.Validation.HasErrors Then Throw New SpreadsheetInputValidationException(admission.Validation)
        Dim first = ToMatrix(admission.FirstRows, admission.First.ColumnCount, cancellation)
        Dim second As Double(,) = Nothing
        Dim hypothesis As Double() = Nothing
        If options.Mode = HotellingMeanTestMode.OneSample Then
            hypothesis = admission.SecondRows(0).Values.Select(Function(cell) cell.Value).ToArray()
        Else
            second = ToMatrix(admission.SecondRows, admission.Second.ColumnCount, cancellation)
        End If
        Dim fit As HotellingMeanTestResult
        Try
            fit = HotellingMeanTest.Fit(first, options.Mode, second, hypothesis, options.Alpha, cancellation)
        Catch ex As ArgumentException
            Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport(
                {New SpreadsheetValidationIssue("hotelling.inference", SpreadsheetValidationSeverity.Error, ex.Message, "inference")}))
        End Try
        Dim tables = BuildTables(fit, admission, cancellation)
        Return New HotellingAnalysisResult(fit, admission.First, admission.Second, admission.FirstRows,
            admission.SecondRows, admission.Validation, tables)
    End Function

    Private NotInheritable Class Admission
        Public Property First As SpreadsheetMatrixInput
        Public Property Second As SpreadsheetMatrixInput
        Public Property FirstRows As IReadOnlyList(Of SpreadsheetAdvancedRow)
        Public Property SecondRows As IReadOnlyList(Of SpreadsheetAdvancedRow)
        Public Property Names As String()
        Public Property SecondNames As String()
        Public Property Validation As SpreadsheetValidationReport
    End Class

    Private Shared Function Prepare(input As SpreadsheetRangeSetData, options As HotellingAnalysisOptions, cancellation As CancellationToken) As Admission
        cancellation.ThrowIfCancellationRequested()
        Dim issues As New List(Of SpreadsheetValidationIssue)
        Dim result As New Admission
        If Not [Enum].IsDefined(GetType(HotellingMeanTestMode), options.Mode) Then
            AddIssue(issues, "hotelling.mode", "Select a supported Hotelling test.", "options.mode")
        End If
        If Not (options.Alpha > 0.0R AndAlso options.Alpha < 1.0R) Then
            AddIssue(issues, "hotelling.alpha", "Alpha must be strictly between zero and one.", "options.alpha")
        End If
        If options.Header <> SpreadsheetHeaderMode.Required AndAlso options.Header <> SpreadsheetHeaderMode.None Then
            AddIssue(issues, "hotelling.header", "Explicitly choose whether the samples have a heading row.", "options.header")
        End If
        If input Is Nothing OrElse input.Ranges Is Nothing OrElse input.Ranges.Count <> 2 OrElse input.Ranges.Any(Function(area) area Is Nothing) Then
            AddIssue(issues, "hotelling.ranges", "Select exactly two rectangular ranges.", "ranges")
            result.Validation = New SpreadsheetValidationReport(issues)
            Return result
        End If

        Dim first = input.Ranges(0), second = input.Ranges(1)
        Dim oneSample = options.Mode = HotellingMeanTestMode.OneSample
        Dim paired = options.Mode = HotellingMeanTestMode.Paired
        Dim firstValid = ValidateShape(first, "ranges[0]", issues, cancellation)
        Dim secondValid = ValidateShape(second, "ranges[1]", issues, cancellation)
        If Not firstValid OrElse Not secondValid Then
            result.Validation = New SpreadsheetValidationReport(issues)
            Return result
        End If

        If first.ColumnCount <> second.ColumnCount Then
            AddIssue(issues, "hotelling.columns", "Both inputs must have the same number of variables in the same order.", "ranges")
        End If
        If oneSample AndAlso second.RowCount <> 1 Then
            AddIssue(issues, "hotelling.null-shape", "Select exactly one numeric row for the hypothesized mean vector, without headings.", "ranges[1]")
        End If

        Dim headers = If(options.Header = SpreadsheetHeaderMode.Required, 1, 0)
        Dim commonStart As Integer, commonEnd As Integer
        Dim sameSource = SameWorksheet(first, second)
        ' Resolve raw data-row coverage before either complete-case mask is applied.
        If paired Then
            If Not sameSource OrElse first.StartRow = 0 OrElse second.StartRow = 0 OrElse first.StartColumn = 0 OrElse second.StartColumn = 0 Then
                AddIssue(issues, "hotelling.alignment", "Paired samples must have verified row and column coordinates on the same worksheet.", "ranges")
            Else
                commonStart = Math.Max(first.StartRow, second.StartRow) + headers
                commonEnd = Math.Min(LastRow(first), LastRow(second))
                If commonEnd < commonStart Then
                    AddIssue(issues, "hotelling.no-common-rows", "The paired selections do not share physical data rows.", "ranges")
                End If
            End If
        End If
        If Not oneSample AndAlso sameSource AndAlso PhysicalOverlap(first, second, headers) Then
            AddIssue(issues, "hotelling.overlap", "The two samples select the same measurement cell. Select distinct sample cells.", "ranges")
        End If
        If issues.Count > 0 Then
            result.Validation = New SpreadsheetValidationReport(issues)
            Return result
        End If

        result.First = Parse(first, options.Header, False, "ranges[0]", issues, cancellation)
        cancellation.ThrowIfCancellationRequested()
        result.Second = Parse(second, If(oneSample, SpreadsheetHeaderMode.None, options.Header), oneSample, "ranges[1]", issues, cancellation)
        cancellation.ThrowIfCancellationRequested()
        If result.First IsNot Nothing AndAlso result.Second IsNot Nothing Then
            result.Names = result.First.Columns.Select(Function(column) column.Name).ToArray()
            result.SecondNames = result.Second.Columns.Select(Function(column) column.Name).ToArray()
            If paired Then
                AlignCompletePairs(result, commonStart, commonEnd, issues, cancellation)
            Else
                result.FirstRows = result.First.Rows
                result.SecondRows = result.Second.Rows
            End If
            Dim n1 = result.FirstRows.Count, n2 = result.SecondRows.Count
            Dim residual = If(paired OrElse oneSample, n1 - 1, n1 + n2 - 2)
            If n1 < 2 OrElse (Not oneSample AndAlso n2 < 2) OrElse residual < first.ColumnCount Then
                AddIssue(issues, "hotelling.residual-df", "Too few complete observations for the number of variables.", "ranges")
            End If
        End If
        result.Validation = New SpreadsheetValidationReport(issues)
        Return result
    End Function

    Private Shared Function ValidateShape(source As SpreadsheetRangeData, path As String, issues As List(Of SpreadsheetValidationIssue),
                                          cancellation As CancellationToken) As Boolean
        If source.RowCount < 1 OrElse source.ColumnCount < 1 OrElse source.StartRow < 0 OrElse source.StartColumn < 0 OrElse
            CLng(source.StartRow) + source.RowCount - 1 > Integer.MaxValue OrElse CLng(source.StartColumn) + source.ColumnCount - 1 > Integer.MaxValue OrElse
            source.Rows Is Nothing OrElse source.Rows.Count <> source.RowCount Then
            AddIssue(issues, "hotelling.shape", "A complete rectangular range with valid coordinates is required.", path)
            Return False
        End If
        For index = 0 To source.Rows.Count - 1
            If (index And 1023) = 0 Then cancellation.ThrowIfCancellationRequested()
            If source.Rows(index) Is Nothing OrElse source.Rows(index).Count <> source.ColumnCount Then
                AddIssue(issues, "hotelling.shape", "Every selected row must contain the selected variables.", path)
                Return False
            End If
        Next
        Return True
    End Function

    Private Shared Function Parse(source As SpreadsheetRangeData, header As SpreadsheetHeaderMode, hypothesis As Boolean,
                                  path As String, issues As List(Of SpreadsheetValidationIssue),
                                  cancellation As CancellationToken) As SpreadsheetMatrixInput
        Dim frameResult = RectangularCategoricalParsers.ParseDataFrame(source,
            New SpreadsheetDataFrameParseOptions With {.Header = header, .RejectDuplicateNames = False})
        AddInputIssues(issues, frameResult.Validation.Issues, path)
        If Not frameResult.Success Then Return Nothing
        Dim frame = frameResult.Data
        Dim options As New SpreadsheetBlockParseOptions With {
            .Header = header, .MinimumTreatments = 1,
            .Missing = If(hypothesis, SpreadsheetIncompleteObservationPolicy.Reject, SpreadsheetIncompleteObservationPolicy.Skip)}
        Dim unexpected = If(hypothesis, Nothing, New UnexpectedNumericObservationAdmission(UnexpectedNumericCellPolicy.Warn))
        Dim names = frame.Columns.Select(Function(column) column.Name).ToArray()
        Dim parsed = PairedBlockInputPolicy.ParseBlocks(source, options, Nothing, names, unexpected, cancellation)
        AddInputIssues(issues, parsed.Validation.Issues, path)
        If unexpected IsNot Nothing Then AddInputIssues(issues, unexpected.SkippedObservations, path)
        If Not parsed.Success Then Return Nothing
        Dim columns = frame.Columns
        If header = SpreadsheetHeaderMode.Required Then
            ' Block headings preserve literal text. Keep that text in the source column catalog as well.
            columns = Array.AsReadOnly(frame.Columns.Select(Function(column, index) New SpreadsheetFrameColumn(
                parsed.Data.Names(index), column.SelectedColumn, column.WorksheetColumn)).ToArray())
            frame = New SpreadsheetRectangularDataFrameInput(columns, frame.Rows, frame.WorkbookName, frame.WorksheetName,
                frame.WorksheetId, frame.WorkbookId, frame.SourceAddress, frame.SelectionId, frame.SelectionRevision, frame.DateSystem)
        End If
        Dim rows = parsed.Data.Blocks.Select(Function(block) New SpreadsheetAdvancedRow(block, Nothing, Nothing, Nothing, Nothing,
                                                                                         Nothing, Nothing, Nothing))
        Return New SpreadsheetMatrixInput(frame, columns, rows, source.DateSerialOrigin)
    End Function

    Private Shared Sub AddInputIssues(issues As List(Of SpreadsheetValidationIssue), parsed As IEnumerable(Of SpreadsheetValidationIssue),
                                      path As String)
        For Each issue In parsed
            Dim code = If(issue.Code = "blocks.incomplete-skipped", "hotelling.incomplete-sample-row", issue.Code)
            Dim message = If(code = "hotelling.incomplete-sample-row", "Incomplete observation excluded.", issue.Message)
            issues.Add(New SpreadsheetValidationIssue(code, issue.Severity, message, path, issue.SelectedRow,
                issue.SelectedColumn, issue.WorksheetRow, issue.WorksheetColumn))
        Next
    End Sub

    Private Shared Function SameWorksheet(first As SpreadsheetRangeData, second As SpreadsheetRangeData) As Boolean
        Return Not String.IsNullOrEmpty(first.WorkbookId) AndAlso Not String.IsNullOrEmpty(first.WorksheetId) AndAlso
            String.Equals(first.WorkbookId, second.WorkbookId, StringComparison.Ordinal) AndAlso
            String.Equals(first.WorksheetId, second.WorksheetId, StringComparison.Ordinal)
    End Function

    Private Shared Function LastRow(source As SpreadsheetRangeData) As Integer
        Return source.StartRow + (source.RowCount - 1)
    End Function

    Private Shared Function PhysicalOverlap(first As SpreadsheetRangeData, second As SpreadsheetRangeData, headers As Integer) As Boolean
        Return first.StartRow > 0 AndAlso second.StartRow > 0 AndAlso first.StartColumn > 0 AndAlso second.StartColumn > 0 AndAlso
            CLng(Math.Max(first.StartRow, second.StartRow)) + headers <= Math.Min(LastRow(first), LastRow(second)) AndAlso
            Math.Max(first.StartColumn, second.StartColumn) <= Math.Min(first.StartColumn + (first.ColumnCount - 1), second.StartColumn + (second.ColumnCount - 1))
    End Function

    Private Shared Sub AlignCompletePairs(admission As Admission, commonStart As Integer, commonEnd As Integer,
                                          issues As List(Of SpreadsheetValidationIssue), cancellation As CancellationToken)
        Dim first As New List(Of SpreadsheetAdvancedRow), second As New List(Of SpreadsheetAdvancedRow)
        Dim secondLookup = admission.Second.Rows.ToDictionary(Function(row) row.WorksheetRow)
        For Each row In admission.First.Rows
            cancellation.ThrowIfCancellationRequested()
            Dim partner As SpreadsheetAdvancedRow = Nothing
            If row.WorksheetRow >= commonStart AndAlso row.WorksheetRow <= commonEnd AndAlso secondLookup.TryGetValue(row.WorksheetRow, partner) Then
                first.Add(row)
                second.Add(partner)
                secondLookup.Remove(row.WorksheetRow)
            Else
                AddUnpaired(issues, row, "ranges[0]", commonStart, commonEnd)
            End If
        Next
        For Each row In admission.Second.Rows
            cancellation.ThrowIfCancellationRequested()
            If secondLookup.ContainsKey(row.WorksheetRow) Then AddUnpaired(issues, row, "ranges[1]", commonStart, commonEnd)
        Next
        admission.FirstRows = first.AsReadOnly()
        admission.SecondRows = second.AsReadOnly()
    End Sub

    Private Shared Sub AddUnpaired(issues As List(Of SpreadsheetValidationIssue), row As SpreadsheetAdvancedRow, path As String,
                                    commonStart As Integer, commonEnd As Integer)
        Dim outside = row.WorksheetRow < commonStart OrElse row.WorksheetRow > commonEnd
        issues.Add(New SpreadsheetValidationIssue(If(outside, "hotelling.unmatched-row", "hotelling.incomplete-pair"),
            SpreadsheetValidationSeverity.Warning,
            If(outside, "Observation outside the shared physical row coverage excluded.", "Observation excluded because its paired row is incomplete."),
            path, selectedRow:=row.SelectedRow, worksheetRow:=row.WorksheetRow))
    End Sub

    Private Shared Sub AddIssue(issues As List(Of SpreadsheetValidationIssue), code As String, message As String, path As String)
        issues.Add(New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, path))
    End Sub

    Private Shared Function ToMatrix(rows As IReadOnlyList(Of SpreadsheetAdvancedRow), width As Integer,
                                     cancellation As CancellationToken) As Double(,)
        Dim values(rows.Count - 1, width - 1) As Double
        For i = 0 To rows.Count - 1
            If (i And 1023) = 0 Then cancellation.ThrowIfCancellationRequested()
            For j = 0 To width - 1
                values(i, j) = rows(i).Values(j).Value
            Next
        Next
        Return values
    End Function

    Private Shared Function BuildTables(fit As HotellingMeanTestResult, source As Admission,
                                       cancellation As CancellationToken) As IEnumerable(Of OutputTableArtifact)
        Dim name = TestName(fit.Mode)
        Dim primary = fit.Primary
        Dim independent = fit.Mode = HotellingMeanTestMode.Independent
        Dim oneSample = fit.Mode = HotellingMeanTestMode.OneSample
        Dim summary As New ResultTable
        summary.AddTitle(name)
        summary.SetBody(New Object(,) {{fit.FirstCount}, {If(oneSample, Nothing, CObj(fit.SecondCount))},
            {source.First.Source.RowCount - fit.FirstCount}, {source.Second.Source.RowCount - source.SecondRows.Count},
            {fit.Coordinates.Count}, {primary.TSquared}, {primary.FStatistic}, {primary.NumeratorDf}, {primary.DenominatorDf},
            {primary.UpperTailProbability}, {fit.Alpha}})
        summary.AddHeaderLeftRow({"Complete observations, first sample", "Complete observations, second sample",
            "Excluded observations, first sample", "Excluded observations, second sample", "Variables",
            "T²", "F", "Numerator df", "Denominator df", "Upper-tail p-value", "Alpha"})
        summary.AddPvalueCellToFormat(10, 1)
        Dim tables As New List(Of OutputTableArtifact) From {OutputTableArtifact.FromTable("table-hotelling-summary", summary, name)}

        Dim coordinateCaption = If(oneSample, "Sample means and simultaneous intervals", "Mean differences (first − second) and simultaneous intervals")
        Dim coordinates As New ResultTable
        coordinates.AddTitle(coordinateCaption)
        Dim columns = If(independent, 10, 12)
        Dim entries(fit.Coordinates.Count - 1, columns - 1) As Object
        For i = 0 To fit.Coordinates.Count - 1
            Dim coordinate = fit.Coordinates(i)
            entries(i, 0) = source.Names(i)
            entries(i, 1) = source.First.Columns(i).WorksheetColumn
            entries(i, 2) = If(oneSample, Nothing, source.SecondNames(i))
            entries(i, 3) = source.Second.Columns(i).WorksheetColumn
            entries(i, 4) = coordinate.Hypothesis
            entries(i, 5) = coordinate.Estimate
            entries(i, 6) = coordinate.Contrast
            entries(i, 7) = coordinate.StandardError
            entries(i, 8) = coordinate.Lower
            entries(i, 9) = coordinate.Upper
            If Not independent Then
                entries(i, 10) = coordinate.MarginalT
                entries(i, 11) = coordinate.MarginalProbability
            End If
        Next
        coordinates.SetBody(entries)
        Dim labels As New List(Of String) From {"Variable", "First worksheet column", "Second variable", "Second worksheet column",
            "Null value", "Estimate", "Estimate minus null", "Standard error", "Simultaneous lower", "Simultaneous upper"}
        If Not independent Then
            labels.AddRange({"Individual t", "Two-sided individual p-value"})
            For i = 1 To fit.Coordinates.Count
                coordinates.AddPvalueCellToFormat(i, 12)
            Next
        End If
        coordinates.AddHeaderTopRow(labels.ToArray())
        tables.Add(OutputTableArtifact.FromTable("table-hotelling-coordinates", coordinates, coordinateCaption))

        Dim covarianceCaption = If(independent, "Pooled within-group covariance",
            If(oneSample, "Sample covariance", "Covariance of paired differences"))
        tables.Add(CovarianceTable("table-hotelling-covariance", covarianceCaption, source.Names, fit.SampleCovariance))
        tables.Add(CovarianceTable("table-hotelling-estimate-covariance", "Covariance of the estimate", source.Names, fit.EstimateCovariance))
        If independent AndAlso (fit.Unequal IsNot Nothing OrElse fit.BoxMStatistic.HasValue) Then
            Dim diagnostic As New ResultTable
            diagnostic.AddTitle("Independent-sample diagnostics")
            Dim rows As New List(Of String), values As New List(Of Double)
            If fit.Unequal IsNot Nothing Then
                rows.AddRange({"Unequal covariance T² (approximate)", "Unequal covariance F", "Unequal covariance denominator df",
                    "Unequal covariance upper-tail p-value"})
                values.AddRange({fit.Unequal.TSquared, fit.Unequal.FStatistic, fit.Unequal.DenominatorDf, fit.Unequal.UpperTailProbability})
                diagnostic.AddPvalueCellToFormat(4, 1)
            End If
            If fit.BoxMStatistic.HasValue Then
                rows.AddRange({"Box's M", "Box's M upper-tail p-value"})
                values.AddRange({fit.BoxMStatistic.Value, fit.BoxMProbability.Value})
                diagnostic.AddPvalueCellToFormat(rows.Count, 1)
            End If
            Dim diagnosticValues(values.Count - 1, 0) As Object
            For i = 0 To values.Count - 1
                diagnosticValues(i, 0) = values(i)
            Next
            diagnostic.SetBody(diagnosticValues)
            diagnostic.AddHeaderLeftRow(rows.ToArray())
            tables.Add(OutputTableArtifact.FromTable("table-hotelling-diagnostics", diagnostic, "Independent-sample diagnostics"))
        End If
        tables.Add(SourceAudit("table-hotelling-first-source", "First sample source rows", source.First.Source, source.FirstRows, cancellation))
        tables.Add(SourceAudit("table-hotelling-second-source",
            If(oneSample, "Hypothesized mean vector source row", "Second sample source rows"), source.Second.Source, source.SecondRows, cancellation))
        Return tables
    End Function

    Private Shared Function SourceAudit(id As String, caption As String, source As SpreadsheetRectangularDataFrameInput,
                                        rows As IReadOnlyList(Of SpreadsheetAdvancedRow), cancellation As CancellationToken) As OutputTableArtifact
        ' Lossless runs keep the worksheet row map bounded even for a long sample.
        ' Each run increases both known coordinates by exactly one in source order.
        Dim runs As New List(Of String)
        Dim start = rows(0), last = start
        For i = 1 To rows.Count - 1
            If (i And 1023) = 0 Then cancellation.ThrowIfCancellationRequested()
            Dim current = rows(i)
            If current.SelectedRow <> last.SelectedRow + 1 OrElse
                (current.WorksheetRow > 0 AndAlso CLng(current.WorksheetRow) <> CLng(last.WorksheetRow) + 1L) Then
                runs.Add(FormatRowRun(start, last))
                start = current
            End If
            last = current
        Next
        runs.Add(FormatRowRun(start, last))
        Dim cells(runs.Count - 1, 0) As Object
        For i = 0 To runs.Count - 1
            cells(i, 0) = runs(i)
        Next
        Dim table As New ResultTable
        table.AddTitle(caption)
        If source.WorkbookName.Length > 0 Then table.AddHeaderTopRow({source.WorkbookName})
        If source.WorksheetName.Length > 0 Then table.AddHeaderTopRow({source.WorksheetName})
        If source.SourceAddress.Length > 0 Then table.AddHeaderTopRow({source.SourceAddress})
        table.AddHeaderTopRow({"Worksheet rows | Selection rows"})
        table.SetBody(cells)
        Return OutputTableArtifact.FromTable(id, table, caption)
    End Function

    Private Shared Function FormatRowRun(first As SpreadsheetAdvancedRow, last As SpreadsheetAdvancedRow) As String
        Dim selected = FormatSpan(first.SelectedRow, last.SelectedRow)
        Dim worksheet = If(first.WorksheetRow = 0, "Unknown", FormatSpan(first.WorksheetRow, last.WorksheetRow))
        Return worksheet & " | " & selected
    End Function

    Private Shared Function FormatSpan(first As Integer, last As Integer) As String
        Dim start = first.ToString(CultureInfo.InvariantCulture)
        Return If(first = last, start, start & "–" & last.ToString(CultureInfo.InvariantCulture))
    End Function

    Private Shared Function CovarianceTable(id As String, title As String, names As String(), matrix As Double(,)) As OutputTableArtifact
        Dim table As New ResultTable
        Dim values(names.Length - 1, names.Length - 1) As Object
        For i = 0 To names.Length - 1
            For j = 0 To names.Length - 1
                values(i, j) = matrix(i, j)
            Next
        Next
        table.AddTitle(title)
        table.SetBody(values)
        table.AddHeaderTopRow(names)
        table.AddHeaderLeftRow(names)
        Return OutputTableArtifact.FromTable(id, table, title)
    End Function

    Private Shared Function TestName(mode As HotellingMeanTestMode) As String
        Select Case mode
            Case HotellingMeanTestMode.OneSample : Return "One-sample Hotelling T²"
            Case HotellingMeanTestMode.Paired : Return "Paired Hotelling T²"
            Case Else : Return "Independent Hotelling T² (pooled covariance)"
        End Select
    End Function
End Class
