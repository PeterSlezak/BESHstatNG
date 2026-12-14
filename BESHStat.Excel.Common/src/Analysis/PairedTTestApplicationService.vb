Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.parametric

Public NotInheritable Class PairedTTestAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional includeDescriptive As Boolean = True, Optional includeDifferenceBoxPlot As Boolean = False,
                   Optional header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Required,
                   Optional unexpectedCells As UnexpectedNumericCellPolicy = UnexpectedNumericCellPolicy.Error)
        If Not [Enum].IsDefined(GetType(SpreadsheetHeaderMode), header) Then Throw New ArgumentOutOfRangeException(NameOf(header))
        If Not [Enum].IsDefined(GetType(UnexpectedNumericCellPolicy), unexpectedCells) Then Throw New ArgumentOutOfRangeException(NameOf(unexpectedCells))
        Me.IncludeDescriptive = includeDescriptive
        Me.IncludeDifferenceBoxPlot = includeDifferenceBoxPlot
        Me.Header = header
        Me.UnexpectedCells = unexpectedCells
    End Sub

    Public ReadOnly Property IncludeDescriptive As Boolean
    Public ReadOnly Property IncludeDifferenceBoxPlot As Boolean
    Public ReadOnly Property Header As SpreadsheetHeaderMode
    Public ReadOnly Property UnexpectedCells As UnexpectedNumericCellPolicy
End Class

''' <summary>Detached native preparation keeps the original worksheet table shapes.</summary>
Public NotInheritable Class PairedTTestPrepared
    Private ReadOnly testedDifferences As Double()

    Friend Sub New(tables As List(Of ResultTable), differences As Double(), plot As PairedDifferencePlotData)
        Me.Tables = tables
        testedDifferences = DirectCast(differences.Clone(), Double())
        Me.Plot = plot
    End Sub

    Public ReadOnly Property Tables As List(Of ResultTable)
    Public ReadOnly Property Plot As PairedDifferencePlotData
    Public ReadOnly Property Differences As Double()
        Get
            Return DirectCast(testedDifferences.Clone(), Double())
        End Get
    End Property
End Class

Public NotInheritable Class PairedTTestAnalysisResult
    Private ReadOnly testedDifferences As Double()

    Friend Sub New(input As SpreadsheetPairedNumericInput, options As PairedTTestAnalysisOptions, differences As Double(),
                   plot As PairedDifferencePlotData, tables As List(Of AnalysisTableArtifact),
                   artifacts As List(Of OutputPlotArtifact), warnings As List(Of AnalysisWarning))
        Me.Input = input
        Me.Options = options
        testedDifferences = DirectCast(differences.Clone(), Double())
        Me.Plot = plot
        Me.Tables = tables.AsReadOnly()
        Me.PlotArtifacts = artifacts.AsReadOnly()
        Me.Warnings = warnings.AsReadOnly()
    End Sub

    Public ReadOnly Property Input As SpreadsheetPairedNumericInput
    Public ReadOnly Property Options As PairedTTestAnalysisOptions
    Public ReadOnly Property Plot As PairedDifferencePlotData
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property PlotArtifacts As IReadOnlyList(Of OutputPlotArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property Differences As Double()
        Get
            Return DirectCast(testedDifferences.Clone(), Double())
        End Get
    End Property
End Class

''' <summary>Ordered, two-sided paired t inference and its independent optional outputs.</summary>
Public NotInheritable Class PairedTTestApplicationService
    Private Sub New()
    End Sub

    Public Shared Function AdmitWithDiagnostics(input As SpreadsheetPairedRangeInput, header As SpreadsheetHeaderMode,
                                                unexpectedCells As UnexpectedNumericCellPolicy,
                                                ByRef skipped As IReadOnlyList(Of SpreadsheetValidationIssue),
                                                Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of SpreadsheetPairedNumericInput)
        Dim admittedOptions As New PairedTTestAnalysisOptions(header:=header, unexpectedCells:=unexpectedCells)
        Return PairedRangeAdmission.Admit(input, admittedOptions.Header, admittedOptions.UnexpectedCells, skipped, cancellation)
    End Function

    Public Shared Function Run(input As SpreadsheetPairedRangeInput, options As PairedTTestAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As PairedTTestAnalysisResult
        options = If(options, New PairedTTestAnalysisOptions())
        Dim skipped As IReadOnlyList(Of SpreadsheetValidationIssue) = Nothing
        Dim admitted = PairedRangeAdmission.Admit(input, options.Header, options.UnexpectedCells, skipped, cancellation)
        If Not admitted.Success Then Throw New SpreadsheetInputValidationException(admitted.Validation)
        Return Run(admitted.Data, options, cancellation)
    End Function

    Public Shared Function Run(input As SpreadsheetPairedNumericInput, options As PairedTTestAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As PairedTTestAnalysisResult
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        options = If(options, New PairedTTestAnalysisOptions())
        cancellation.ThrowIfCancellationRequested()
        Dim budget As New InputAcquisitionBudget(cancellation:=cancellation)
        If input.Count = 0 Then Throw New ArgumentException("At least one complete numeric pair is required.", NameOf(input))
        budget.AddRange(input.Count, 2)
        Dim data(input.Count - 1, 1) As Double
        Dim firstCells As New HashSet(Of (Integer, Integer))(), secondCells As New HashSet(Of (Integer, Integer))()
        For index = 0 To input.Count - 1
            Dim pair = input.Pairs(index)
            If Not firstCells.Add((pair.First.SelectedRow, pair.First.SelectedColumn)) OrElse
                Not secondCells.Add((pair.Second.SelectedRow, pair.Second.SelectedColumn)) Then
                Throw New ArgumentException("Paired measurements cannot originate from the same selected cell twice.", NameOf(input))
            End If
            VerifyCoordinate(pair.First)
            VerifyCoordinate(pair.Second)
            If pair.First.WorksheetRow > 0 AndAlso pair.Second.WorksheetRow > 0 AndAlso
                pair.First.WorksheetColumn > 0 AndAlso pair.Second.WorksheetColumn > 0 AndAlso
                Not ((pair.First.WorksheetRow = pair.Second.WorksheetRow) Xor (pair.First.WorksheetColumn = pair.Second.WorksheetColumn)) Then
                Throw New ArgumentException("Known cells must form a distinct physical row or column pair.", NameOf(input))
            End If
            data(index, 0) = pair.First.Value
            data(index, 1) = pair.Second.Value
        Next
        Dim rows As Integer() = Nothing
        If input.Pairs.All(Function(pair) pair.First.WorksheetRow > 0 AndAlso pair.First.WorksheetRow = pair.Second.WorksheetRow) Then
            rows = input.Pairs.Select(Function(pair) pair.First.WorksheetRow).ToArray()
            If rows.Distinct().Count() <> rows.Length Then Throw New ArgumentException("A physical worksheet row cannot be used twice.", NameOf(input))
        End If
        Dim prepared = PrepareLegacy(data, input.FirstName, input.SecondName, options.IncludeDifferenceBoxPlot, rows)
        cancellation.ThrowIfCancellationRequested()
        Dim warnings As New List(Of AnalysisWarning)()
        If input.Provenance IsNot Nothing Then
            Dim admissionWarnings = input.Provenance.Diagnostics.Where(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Warning).ToArray()
            If admissionWarnings.Length > PortableOutputCodec.MaximumArtifacts \ 2 Then
                'Availability and per-cell provenance are still retained by admission. Bound the number
                'of output artifacts when a mostly empty bounded range reports thousands of exclusions.
                For Each issueGroup In admissionWarnings.GroupBy(Function(issue) issue.Code)
                    Dim message = String.Format(CultureInfo.InvariantCulture,
                        "{0} paired input notices: {1} See the validation details for the original cells.",
                        issueGroup.Count(), issueGroup.First().Message)
                    warnings.Add(New AnalysisWarning(issueGroup.Key, message, "paired.input"))
                Next
            Else
                warnings.AddRange(admissionWarnings.Select(Function(issue) New AnalysisWarning(issue.Code, issue.Message, issue.FieldPath)))
            End If
        End If
        Dim primary = prepared.Tables(0).ToOutputModel()
        Dim inferenceAvailable = FiniteValue(primary.Values(4, 1)) AndAlso CDbl(primary.Values(4, 1)) > 0.0R AndAlso
            FiniteValue(primary.Values(6, 1)) AndAlso FiniteValue(primary.Values(7, 1))
        If Not inferenceAvailable Then
            'The native result remains unchanged. Office must not write a numeric p-value for an undefined test.
            primary.Values(6, 1) = Nothing
            primary.Values(7, 1) = Nothing
            warnings.Add(New AnalysisWarning("PAIRED_INFERENCE_UNAVAILABLE", "The paired t statistic and two-sided p-value are unavailable for these differences.", "paired.inference"))
        End If
        BlankNonfinite(primary)
        Dim tables As New List(Of AnalysisTableArtifact) From {New AnalysisTableArtifact(0, primary)}
        If options.IncludeDescriptive Then
            Try
                Dim entries = PrepareDescriptive(data, input.FirstName, input.SecondName, prepared.Differences).ToOutputModel()
                If BlankNonfinite(entries) Then
                    warnings.Add(New AnalysisWarning("PAIRED_DESCRIPTIVE_VALUES_UNAVAILABLE", "Unavailable descriptive or Shapiro–Wilk values are blank.", "paired.descriptive"))
                End If
                tables.Add(New AnalysisTableArtifact(1, entries))
            Catch ex As Exception When TypeOf ex Is ArithmeticException OrElse TypeOf ex Is ArgumentException OrElse TypeOf ex Is InvalidOperationException
                warnings.Add(New AnalysisWarning("PAIRED_DESCRIPTIVE_UNAVAILABLE", "The optional paired descriptive table could not be calculated.", "paired.descriptive"))
            End Try
        End If

        Dim artifacts As New List(Of OutputPlotArtifact)()
        Dim plot = prepared.Plot
        If plot IsNot Nothing Then
            Dim artifact = OutputPlotData.FromPairedDifferences(plot)
            artifacts.Add(New OutputPlotArtifact("plot-paired-differences", "paired-differences", "Paired differences (0 = no difference)",
                                                 artifact, plot.Label, plot.Diagnostic))
            If Not plot.Available OrElse Not artifact.TransportAvailable Then
                Dim reason = If(plot.Available, artifact.TransportDiagnostic, plot.Diagnostic)
                warnings.Add(New AnalysisWarning("PAIRED_PLOT_UNAVAILABLE", reason, "paired.plot"))
            End If
        End If
        cancellation.ThrowIfCancellationRequested()
        Return New PairedTTestAnalysisResult(input, options, prepared.Differences, plot, tables, artifacts, warnings)
    End Function

    Public Shared Function PrepareLegacy(data As Double(,), firstName As String, secondName As String, createPlot As Boolean,
                                         Optional sourceRows As Integer() = Nothing,
                                         Optional descriptive As Func(Of Double(), ResultTable) = Nothing) As PairedTTestPrepared
        Dim test = ComputePaired(data, {firstName, secondName})
        Dim differences = DirectCast(test.Differences.Clone(), Double())
        Dim tables = test.wrapResults()
        Dim plot As PairedDifferencePlotData = Nothing
        If createPlot Then plot = PairedDifferencePlotData.Prepare(differences, firstName, secondName, sourceRows)
        If descriptive IsNot Nothing Then tables.Add(descriptive(DirectCast(differences.Clone(), Double())))
        Return New PairedTTestPrepared(tables, differences, plot)
    End Function

    Friend Shared Function ComputePaired(data As Double(,), names As String()) As PairedTtest
        Dim test As New PairedTtest(data, names)
        test.compute()
        Return test
    End Function

    Public Shared Function PrepareDescriptive(data As Double(,), firstName As String, secondName As String,
                                              differences As Double()) As ResultTable
        Dim first As New DescriptiveStat(ArrayUtilities.GetColumn(data, 0))
        Dim second As New DescriptiveStat(ArrayUtilities.GetColumn(data, 1))
        Dim difference As New DescriptiveStat(DirectCast(differences.Clone(), Double()))
        first.compute()
        second.compute()
        difference.compute()
        Dim body = ArrayUtilities.VerticalStackArrays(ArrayUtilities.VerticalStackArrays(first.wrapSelf(True), second.wrapSelf(False)), difference.wrapSelf(False))
        Dim table As New ResultTable()
        table.SetBody(body)
        table.AddHeaderTopRow({"", firstName, secondName, "Difference: " & firstName & " - " & secondName})
        For row = 0 To body.GetLength(0) - 1
            If String.Equals(CStr(body(row, 0)), "Two-sided p-value", StringComparison.OrdinalIgnoreCase) Then
                For column = 1 To body.GetLength(1) - 1
                    table.AddPvalueCellToFormat(row + 1, column + 1)
                Next
            End If
        Next
        table.AddTitle("Descriptive Statistics")
        Return table
    End Function

    Private Shared Sub VerifyCoordinate(observation As SpreadsheetNumericObservation)
        If observation.SelectedRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse observation.WorksheetRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse
            observation.SelectedColumn > SpreadsheetRangeAddress.ExcelMaxColumns OrElse observation.WorksheetColumn > SpreadsheetRangeAddress.ExcelMaxColumns Then
            Throw New ArgumentException("Paired measurement coordinates exceed worksheet boundaries.")
        End If
    End Sub

    Private Shared Function FiniteValue(value As Object) As Boolean
        Return TypeOf value Is Double AndAlso Not Double.IsNaN(CDbl(value)) AndAlso Not Double.IsInfinity(CDbl(value))
    End Function

    Private Shared Function BlankNonfinite(table As ResultTableOutputModel) As Boolean
        Dim found As Boolean
        For row = 0 To table.RowCount - 1
            For column = 0 To table.ColumnCount - 1
                If TypeOf table.Values(row, column) Is Double AndAlso Not FiniteValue(table.Values(row, column)) Then
                    table.Values(row, column) = Nothing
                    found = True
                End If
            Next
        Next
        Return found
    End Function
End Class
