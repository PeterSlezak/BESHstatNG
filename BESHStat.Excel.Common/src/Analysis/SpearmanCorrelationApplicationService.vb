Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.nonparametric

Public NotInheritable Class SpearmanCorrelationAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional alpha As Double = 0.05R, Optional includeDescriptive As Boolean = True,
                   Optional header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Required,
                   Optional unexpectedCells As UnexpectedNumericCellPolicy = UnexpectedNumericCellPolicy.Error)
        If Double.IsNaN(alpha) OrElse alpha < 0.001R OrElse alpha > 0.999R Then
            Throw New ArgumentOutOfRangeException(NameOf(alpha), "Spearman alpha must be between 0.001 and 0.999.")
        End If
        If Not [Enum].IsDefined(GetType(SpreadsheetHeaderMode), header) Then Throw New ArgumentOutOfRangeException(NameOf(header))
        If Not [Enum].IsDefined(GetType(UnexpectedNumericCellPolicy), unexpectedCells) Then Throw New ArgumentOutOfRangeException(NameOf(unexpectedCells))
        Me.Alpha = alpha
        Me.IncludeDescriptive = includeDescriptive
        Me.Header = header
        Me.UnexpectedCells = unexpectedCells
    End Sub

    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property IncludeDescriptive As Boolean
    Public ReadOnly Property Header As SpreadsheetHeaderMode
    Public ReadOnly Property UnexpectedCells As UnexpectedNumericCellPolicy
End Class

''' <summary>Immutable copy of the exact result used to construct the report.</summary>
Public NotInheritable Class SpearmanCorrelationInference
    Friend Sub New(test As SpearmanRho, result As TestResult)
        SampleSize = test.SampleSize
        Alpha = test.Alpha
        UnavailableReason = test.UnavailableReason
        RhoAvailable = test.RhoAvailable
        TAvailable = test.TAvailable
        ExactAvailable = test.ExactAvailable
        HasConfidenceInterval = test.HasConfidenceInterval
        ConfidenceLower = test.ConfidenceLower
        ConfidenceUpper = test.ConfidenceUpper
        Rho = result.TestStatistics1
        P = result.Pvalue
        TLower = result.PvalueLowerSide
        TUpper = result.PvalueUpperSide
        ExactP = result.PvalueExact
        ExactLower = result.pValueExactLowerSide
        ExactUpper = result.pValueExactUpperSide
    End Sub

    Public ReadOnly Property SampleSize As Integer
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property UnavailableReason As SpearmanUnavailableReason
    Public ReadOnly Property RhoAvailable As Boolean
    Public ReadOnly Property TAvailable As Boolean
    Public ReadOnly Property ExactAvailable As Boolean
    Public ReadOnly Property HasConfidenceInterval As Boolean
    Public ReadOnly Property Rho As Double
    Public ReadOnly Property P As Double
    Public ReadOnly Property TLower As Double
    Public ReadOnly Property TUpper As Double
    Public ReadOnly Property ExactP As Double
    Public ReadOnly Property ExactLower As Double
    Public ReadOnly Property ExactUpper As Double
    Public ReadOnly Property ConfidenceLower As Double
    Public ReadOnly Property ConfidenceUpper As Double
End Class

Public NotInheritable Class SpearmanCorrelationAnalysisResult
    Friend Sub New(input As SpreadsheetPairedNumericInput, options As SpearmanCorrelationAnalysisOptions,
                   inference As SpearmanCorrelationInference, tables As List(Of AnalysisTableArtifact), warnings As List(Of AnalysisWarning))
        Me.Input = input
        Me.Options = options
        Me.Inference = inference
        Me.Tables = tables.AsReadOnly()
        Me.Warnings = warnings.AsReadOnly()
    End Sub

    Public ReadOnly Property Input As SpreadsheetPairedNumericInput
    Public ReadOnly Property Options As SpearmanCorrelationAnalysisOptions
    Public ReadOnly Property Inference As SpearmanCorrelationInference
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
End Class

Public NotInheritable Class SpearmanCorrelationApplicationService
    Private Sub New()
    End Sub

    Public Shared Function AdmitWithDiagnostics(input As SpreadsheetPairedRangeInput, header As SpreadsheetHeaderMode,
                                                unexpectedCells As UnexpectedNumericCellPolicy,
                                                ByRef skipped As IReadOnlyList(Of SpreadsheetValidationIssue),
                                                Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of SpreadsheetPairedNumericInput)
        Dim options As New SpearmanCorrelationAnalysisOptions(header:=header, unexpectedCells:=unexpectedCells)
        Return PairedRangeAdmission.Admit(input, options.Header, options.UnexpectedCells, skipped, cancellation)
    End Function

    Public Shared Function Run(input As SpreadsheetPairedRangeInput, options As SpearmanCorrelationAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As SpearmanCorrelationAnalysisResult
        options = If(options, New SpearmanCorrelationAnalysisOptions())
        Dim skipped As IReadOnlyList(Of SpreadsheetValidationIssue) = Nothing
        Dim admitted = PairedRangeAdmission.Admit(input, options.Header, options.UnexpectedCells, skipped, cancellation)
        If Not admitted.Success Then Throw New SpreadsheetInputValidationException(admitted.Validation)
        Return Run(admitted.Data, options, cancellation)
    End Function

    Public Shared Function Run(input As SpreadsheetPairedNumericInput, options As SpearmanCorrelationAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As SpearmanCorrelationAnalysisResult
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        options = If(options, New SpearmanCorrelationAnalysisOptions())
        cancellation.ThrowIfCancellationRequested()
        VerifyPairs(input, cancellation)
        Dim first = input.FirstValues, second = input.SecondValues
        Dim calculated As New SpearmanRho(first, second, input.FirstName, input.SecondName)
        Dim test = calculated.Compute(Nothing, options.Alpha, cancellation)
        Dim inference As New SpearmanCorrelationInference(calculated, test)
        Dim warnings = AdmissionWarnings(input.Provenance)
        AddInferenceWarnings(inference, warnings)
        Dim tables As New List(Of AnalysisTableArtifact) From {
            New AnalysisTableArtifact(0, calculated.wrapResults(useBlankUnavailable:=True)(0).ToOutputModel())
        }
        If options.IncludeDescriptive Then
            Try
                Dim description = PrepareDescriptive(first, second, input.FirstName, input.SecondName).ToOutputModel()
                If BlankNonfinite(description) Then
                    warnings.Add(New AnalysisWarning("SPEARMAN_DESCRIPTIVE_VALUES_UNAVAILABLE",
                        "Unavailable descriptive or Shapiro–Wilk values are blank.", "spearman.descriptive"))
                End If
                tables.Add(New AnalysisTableArtifact(1, description))
            Catch ex As Exception When TypeOf ex Is ArithmeticException OrElse TypeOf ex Is ArgumentException OrElse TypeOf ex Is InvalidOperationException
                warnings.Add(New AnalysisWarning("SPEARMAN_DESCRIPTIVE_UNAVAILABLE",
                    "The optional Spearman descriptive table could not be calculated.", "spearman.descriptive"))
            End Try
        End If
        cancellation.ThrowIfCancellationRequested()
        Return New SpearmanCorrelationAnalysisResult(input, options, inference, tables, warnings)
    End Function

    Public Shared Function PrepareLegacy(data As Double(,), firstName As String, secondName As String,
                                         alpha As Double, includeDescriptive As Boolean,
                                         Optional progress As IProgressReporter = Nothing) As List(Of ResultTable)
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        If data.GetLength(1) <> 2 Then Throw New ArgumentException("Two measurement columns are required.", NameOf(data))
        Dim first = ArrayUtilities.GetColumn(data, 0), second = ArrayUtilities.GetColumn(data, 1)
        Dim calculated As New SpearmanRho(first, second, firstName, secondName)
        calculated.Compute(progress, alpha)
        Dim tables = calculated.wrapResults()
        If includeDescriptive Then tables.Add(PrepareDescriptive(first, second, firstName, secondName))
        Return tables
    End Function

    Private Shared Function PrepareDescriptive(first As Double(), second As Double(), firstName As String, secondName As String) As ResultTable
        If first.Length = 0 Then Throw New ArgumentException("No admitted measurements are available for descriptives.")
        Dim dsFirst As New DescriptiveStat(DirectCast(first.Clone(), Double()))
        Dim dsSecond As New DescriptiveStat(DirectCast(second.Clone(), Double()))
        dsFirst.compute()
        dsSecond.compute()
        Dim body = ArrayUtilities.VerticalStackArrays(dsFirst.wrapSelf(True), dsSecond.wrapSelf(False))
        Dim table As New ResultTable()
        table.SetBody(body)
        table.AddHeaderTopRow({"", firstName, secondName})
        For row = 0 To body.GetLength(0) - 1
            If String.Equals(CStr(body(row, 0)), "Two-sided p-value", StringComparison.OrdinalIgnoreCase) Then
                table.AddPvalueCellToFormat(row + 1, 2)
                table.AddPvalueCellToFormat(row + 1, 3)
            End If
        Next
        table.AddTitle("Descriptive Statistics")
        Return table
    End Function

    Private Shared Sub VerifyPairs(input As SpreadsheetPairedNumericInput, cancellation As CancellationToken)
        If input.Count = 0 Then Return
        Dim budget As New InputAcquisitionBudget(cancellation:=cancellation)
        budget.AddRange(input.Count, 2)
        Dim firstPositions As New HashSet(Of (Integer, Integer))()
        Dim secondPositions As New HashSet(Of (Integer, Integer))()
        Dim physicalCells As New HashSet(Of (Integer, Integer))()
        For Each pair In input.Pairs
            cancellation.ThrowIfCancellationRequested()
            If input.Provenance Is Nothing AndAlso
                (pair.First.WorksheetRow <> 0 OrElse pair.First.WorksheetColumn <> 0 OrElse
                 pair.Second.WorksheetRow <> 0 OrElse pair.Second.WorksheetColumn <> 0) Then
                Throw New ArgumentException("Detached measurement pairs cannot claim a physical worksheet identity.", NameOf(input))
            End If
            VerifyObservation(pair.First, firstPositions, physicalCells)
            VerifyObservation(pair.Second, secondPositions, physicalCells)
            If pair.First.WorksheetRow > 0 AndAlso pair.Second.WorksheetRow > 0 AndAlso
                pair.First.WorksheetColumn > 0 AndAlso pair.Second.WorksheetColumn > 0 AndAlso
                Not ((pair.First.WorksheetRow = pair.Second.WorksheetRow) Xor (pair.First.WorksheetColumn = pair.Second.WorksheetColumn)) Then
                Throw New ArgumentException("Known cells must form a distinct physical row or column pair.", NameOf(input))
            End If
        Next
    End Sub

    Private Shared Sub VerifyObservation(observation As SpreadsheetNumericObservation,
                                         selectedCells As HashSet(Of (Integer, Integer)), physicalCells As HashSet(Of (Integer, Integer)))
        If observation.SelectedRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse observation.WorksheetRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse
           observation.SelectedColumn > SpreadsheetRangeAddress.ExcelMaxColumns OrElse observation.WorksheetColumn > SpreadsheetRangeAddress.ExcelMaxColumns OrElse
           Not selectedCells.Add((observation.SelectedRow, observation.SelectedColumn)) OrElse
           (observation.WorksheetRow > 0 AndAlso observation.WorksheetColumn > 0 AndAlso
            Not physicalCells.Add((observation.WorksheetRow, observation.WorksheetColumn))) Then
            Throw New ArgumentException("Paired measurement coordinates exceed worksheet boundaries or identify the same cell twice.")
        End If
    End Sub

    Private Shared Function AdmissionWarnings(provenance As SpreadsheetPairedProvenance) As List(Of AnalysisWarning)
        If provenance Is Nothing Then Return New List(Of AnalysisWarning)()
        Dim notices = provenance.Diagnostics.Where(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Warning).ToArray()
        If notices.Length <= PortableOutputCodec.MaximumArtifacts \ 2 Then
            Return notices.Select(Function(issue) New AnalysisWarning(issue.Code, issue.Message, issue.FieldPath)).ToList()
        End If
        Return notices.GroupBy(Function(issue) issue.Code).
            Select(Function(group) New AnalysisWarning(group.Key, String.Format(CultureInfo.InvariantCulture,
                "{0} paired input notices: {1} See the validation details for the original cells.",
                group.Count(), group.First().Message), "spearman.input")).ToList()
    End Function

    Private Shared Sub AddInferenceWarnings(inference As SpearmanCorrelationInference, warnings As List(Of AnalysisWarning))
        If Not inference.RhoAvailable Then
            Dim reason = If(inference.UnavailableReason = SpearmanUnavailableReason.ConstantRanks,
                "At least one measurement has constant ranks.", "At least two complete measurement pairs are required.")
            warnings.Add(New AnalysisWarning("SPEARMAN_RHO_UNAVAILABLE", reason & " Correlation and inference are unavailable.", "spearman.rho"))
            Return
        End If
        If Not inference.TAvailable Then
            warnings.Add(New AnalysisWarning("SPEARMAN_T_UNAVAILABLE", "The t approximation requires at least three admitted pairs.", "spearman.t"))
        End If
        If Not inference.ExactAvailable Then
            warnings.Add(New AnalysisWarning("SPEARMAN_EXACT_UNAVAILABLE", "Exact conditional inference is available for two to ten admitted pairs.", "spearman.exact"))
        End If
        If Not inference.HasConfidenceInterval Then
            warnings.Add(New AnalysisWarning("SPEARMAN_FISHER_UNAVAILABLE",
                "The Fisher interval requires at least four admitted pairs and an absolute correlation below one.", "spearman.ci"))
        End If
    End Sub

    Private Shared Function BlankNonfinite(table As ResultTableOutputModel) As Boolean
        Dim found As Boolean
        For row = 0 To table.RowCount - 1
            For column = 0 To table.ColumnCount - 1
                If TypeOf table.Values(row, column) Is Double Then
                    Dim value = CDbl(table.Values(row, column))
                    If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then
                        table.Values(row, column) = Nothing
                        found = True
                    End If
                End If
            Next
        Next
        Return found
    End Function
End Class
