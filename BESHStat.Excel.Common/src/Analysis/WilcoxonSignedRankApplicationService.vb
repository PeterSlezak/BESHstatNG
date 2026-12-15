Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.nonparametric

Public NotInheritable Class WilcoxonSignedRankAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional alpha As Double = 0.05R, Optional includeSignTest As Boolean = True,
                   Optional includeDescriptive As Boolean = True, Optional header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Auto,
                   Optional unexpectedCells As UnexpectedNumericCellPolicy = UnexpectedNumericCellPolicy.Error)
        If Not (alpha >= 0.001R AndAlso alpha <= 0.999R) Then
            Throw New ArgumentOutOfRangeException(NameOf(alpha), "Wilcoxon alpha must be between 0.001 and 0.999.")
        End If
        If Not [Enum].IsDefined(GetType(SpreadsheetHeaderMode), header) Then Throw New ArgumentOutOfRangeException(NameOf(header))
        If Not [Enum].IsDefined(GetType(UnexpectedNumericCellPolicy), unexpectedCells) Then Throw New ArgumentOutOfRangeException(NameOf(unexpectedCells))
        Me.Alpha = alpha
        Me.IncludeSignTest = includeSignTest
        Me.IncludeDescriptive = includeDescriptive
        Me.Header = header
        Me.UnexpectedCells = unexpectedCells
    End Sub

    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property IncludeSignTest As Boolean
    Public ReadOnly Property IncludeDescriptive As Boolean
    Public ReadOnly Property Header As SpreadsheetHeaderMode
    Public ReadOnly Property UnexpectedCells As UnexpectedNumericCellPolicy
End Class

''' <summary>Immutable statistics from the same complete pairs used in the report.</summary>
Public NotInheritable Class WilcoxonSignedRankInference
    Friend Sub New(model As WilcoxonTest, test As TestResult, shift As ConfidenceIntervalResult, signs As TestResult)
        Status = model.InferenceStatus
        SampleSize = model.SampleSize
        NonzeroDifferenceCount = model.NonzeroDifferenceCount
        PositiveDifferenceCount = model.PositiveDifferenceCount
        NegativeDifferenceCount = model.NegativeDifferenceCount
        PositiveRankSum = model.PositiveRankSum
        Differences = Array.AsReadOnly(model.Differences)
        SignedRanks = Array.AsReadOnly(model.SignedRanks)
        If Status = WilcoxonInferenceStatus.Available Then Z = test.TestStatistics1
        If Status = WilcoxonInferenceStatus.Available OrElse Status = WilcoxonInferenceStatus.NoNonzeroDifferences Then ApproximateP = test.Pvalue
        If test.bExactAvailable Then
            ExactCounts = model.ExactCounts
            ExactP = test.PvalueExact
            ExactLower = test.pValueExactLowerSide
            ExactUpper = test.pValueExactUpperSide
        End If
        If model.HasShiftEstimate Then ShiftEstimate = shift.Estimate
        ShiftIntervalMethod = model.ShiftIntervalMethod
        ShiftUnavailableReason = model.ShiftUnavailableReason
        If ShiftIntervalMethod <> WilcoxonIntervalMethod.None Then
            ShiftLower = shift.LowerLimit
            ShiftUpper = shift.UpperLimit
            AttainedConfidenceLevel = model.AttainedConfidenceLevel
        End If
        If signs IsNot Nothing Then SignP = signs.Pvalue
    End Sub

    Public ReadOnly Property Status As WilcoxonInferenceStatus
    Public ReadOnly Property SampleSize As Integer
    Public ReadOnly Property NonzeroDifferenceCount As Integer
    Public ReadOnly Property PositiveDifferenceCount As Integer
    Public ReadOnly Property NegativeDifferenceCount As Integer
    Public ReadOnly Property PositiveRankSum As Double
    Public ReadOnly Property Differences As IReadOnlyList(Of Double)
    Public ReadOnly Property SignedRanks As IReadOnlyList(Of Double)
    Public ReadOnly Property Z As Double?
    Public ReadOnly Property ApproximateP As Double?
    Public ReadOnly Property ExactCounts As WilcoxonExactCounts
    Public ReadOnly Property ExactP As Double?
    Public ReadOnly Property ExactLower As Double?
    Public ReadOnly Property ExactUpper As Double?
    Public ReadOnly Property ShiftEstimate As Double?
    Public ReadOnly Property ShiftLower As Double?
    Public ReadOnly Property ShiftUpper As Double?
    Public ReadOnly Property ShiftIntervalMethod As WilcoxonIntervalMethod
    Public ReadOnly Property ShiftUnavailableReason As WilcoxonShiftUnavailableReason
    Public ReadOnly Property AttainedConfidenceLevel As Double?
    Public ReadOnly Property SignP As Double?
End Class

Public NotInheritable Class WilcoxonSignedRankAnalysisResult
    Friend Sub New(input As SpreadsheetPairedNumericInput, options As WilcoxonSignedRankAnalysisOptions,
                   inference As WilcoxonSignedRankInference, tables As List(Of AnalysisTableArtifact), warnings As List(Of AnalysisWarning))
        Me.Input = input
        Me.Options = options
        Me.Inference = inference
        Me.Tables = tables.AsReadOnly()
        Me.Warnings = warnings.AsReadOnly()
    End Sub

    Public ReadOnly Property Input As SpreadsheetPairedNumericInput
    Public ReadOnly Property Options As WilcoxonSignedRankAnalysisOptions
    Public ReadOnly Property Inference As WilcoxonSignedRankInference
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
End Class

Public NotInheritable Class WilcoxonSignedRankApplicationService
    Private Sub New()
    End Sub

    Public Shared Function AdmitWithDiagnostics(input As SpreadsheetPairedRangeInput, header As SpreadsheetHeaderMode,
                                                unexpectedCells As UnexpectedNumericCellPolicy,
                                                ByRef skipped As IReadOnlyList(Of SpreadsheetValidationIssue),
                                                Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of SpreadsheetPairedNumericInput)
        Dim options As New WilcoxonSignedRankAnalysisOptions(header:=header, unexpectedCells:=unexpectedCells)
        Dim admitted = PairedRangeAdmission.Admit(input, options.Header, options.UnexpectedCells, skipped, cancellation)
        If Not admitted.Success Then Return admitted
        Dim invalid = DifferenceIssue(admitted.Data, cancellation)
        If invalid Is Nothing Then Return admitted
        Return New SpreadsheetTypedParseResult(Of SpreadsheetPairedNumericInput)(Nothing,
            New SpreadsheetValidationReport(admitted.Validation.Issues.Concat({invalid})))
    End Function

    Public Shared Function Run(input As SpreadsheetPairedRangeInput, options As WilcoxonSignedRankAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As WilcoxonSignedRankAnalysisResult
        options = If(options, New WilcoxonSignedRankAnalysisOptions())
        Dim skipped As IReadOnlyList(Of SpreadsheetValidationIssue) = Nothing
        Dim parsed = AdmitWithDiagnostics(input, options.Header, options.UnexpectedCells, skipped, cancellation)
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Run(parsed.Data, options, cancellation)
    End Function

    Public Shared Function Run(input As SpreadsheetPairedNumericInput, options As WilcoxonSignedRankAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As WilcoxonSignedRankAnalysisResult
        options = If(options, New WilcoxonSignedRankAnalysisOptions())
        Dim data = Measurements(input, True, cancellation)
        Dim prepared = Calculate(input, data, options, Nothing, cancellation)
        Dim warnings = ReportWarnings(input, prepared.Inference)
        Dim summaries = prepared.Model.wrapResults(usePortableValues:=True).Select(Function(table) table.ToOutputModel()).ToList()
        If options.IncludeDescriptive Then
            cancellation.ThrowIfCancellationRequested()
            Dim description = Describe(data, input, prepared.Model.Differences).ToOutputModel()
            If BlankUnavailableDescriptives(description) Then
                warnings.Add(New AnalysisWarning("WILCOXON_DESCRIPTIVE_VALUES_UNAVAILABLE", "Unavailable descriptive or Shapiro–Wilk values are blank.", "wilcoxon.descriptive"))
            End If
            summaries.Add(description)
        End If
        cancellation.ThrowIfCancellationRequested()
        Dim tables = summaries.Select(Function(model, index) New AnalysisTableArtifact(index, model)).ToList()
        Return New WilcoxonSignedRankAnalysisResult(input, options, prepared.Inference, tables, warnings)
    End Function

    ''' <summary>Windows passes its own pinned, admitted physical pairs and progress reporter.</summary>
    Public Shared Function PrepareLegacy(input As SpreadsheetPairedNumericInput, options As WilcoxonSignedRankAnalysisOptions,
                                         Optional progress As IProgressReporter = Nothing,
                                         Optional cancellation As CancellationToken = Nothing) As List(Of ResultTable)
        options = If(options, New WilcoxonSignedRankAnalysisOptions())
        Dim data = Measurements(input, False, cancellation)
        Dim prepared = Calculate(input, data, options, progress, cancellation)
        Dim tables = prepared.Model.wrapResults()
        If options.IncludeDescriptive Then
            Dim description = Describe(data, input, prepared.Model.Differences)
            Dim model = description.ToOutputModel()
            If BlankUnavailableDescriptives(model) Then
                Dim firstBodyRow = model.TitleRows + model.HeaderTopRows
                Dim body(model.RowCount - firstBodyRow - 1, model.ColumnCount - 1) As Object
                Array.Copy(model.Values, firstBodyRow * model.ColumnCount, body, 0, body.Length)
                description.SetBody(body)
                description.PvalCells.Clear()
                description.PvalCells.AddRange(model.PvalueCells)
                description.AddFootnote("Unavailable descriptive or Shapiro–Wilk values are blank.")
            End If
            tables.Add(description)
        End If
        cancellation.ThrowIfCancellationRequested()
        Return tables
    End Function

    Private Shared Function Calculate(input As SpreadsheetPairedNumericInput, data As Double(,), options As WilcoxonSignedRankAnalysisOptions,
                                      progress As IProgressReporter, cancellation As CancellationToken) As (Model As WilcoxonTest, Inference As WilcoxonSignedRankInference)
        Dim model As New WilcoxonTest(data, input.FirstName, input.SecondName)
        Dim test = model.Compute(progress, cancellation)
        Dim shift = model.ComputeShift(options.Alpha, progress, cancellation)
        Dim signs = If(options.IncludeSignTest, model.signTest(cancellation), Nothing)
        Return (model, New WilcoxonSignedRankInference(model, test, shift, signs))
    End Function

    Private Shared Function Measurements(input As SpreadsheetPairedNumericInput, portable As Boolean,
                                         cancellation As CancellationToken) As Double(,)
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        cancellation.ThrowIfCancellationRequested()
        If input.Count = 0 Then Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
            New SpreadsheetValidationIssue("paired.too-few", SpreadsheetValidationSeverity.[Error], "At least one complete numeric pair is required.", "pairs")}))
        Dim budget As New InputAcquisitionBudget(cancellation:=cancellation)
        budget.AddRange(input.Count, 2)
        Dim invalid = DifferenceIssue(input, cancellation)
        If invalid IsNot Nothing Then Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({invalid}))
        Dim data(input.Count - 1, 1) As Double
        Dim firstCells As New HashSet(Of (Integer, Integer))(), secondCells As New HashSet(Of (Integer, Integer))()
        For index = 0 To input.Count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim pair = input.Pairs(index)
            VerifyObservation(pair.First, firstCells, portable AndAlso input.Provenance Is Nothing)
            VerifyObservation(pair.Second, secondCells, portable AndAlso input.Provenance Is Nothing)
            If input.Provenance IsNot Nothing AndAlso (pair.First.WorksheetRow <> pair.Second.WorksheetRow OrElse
                pair.First.WorksheetColumn = pair.Second.WorksheetColumn) Then
                Throw New ArgumentException("Captured measurements must identify distinct cells in the same worksheet row.", NameOf(input))
            End If
            data(index, 0) = pair.First.Value
            data(index, 1) = pair.Second.Value
        Next
        Return data
    End Function

    Private Shared Sub VerifyObservation(observation As SpreadsheetNumericObservation, selected As HashSet(Of (Integer, Integer)), detached As Boolean)
        If observation.SelectedRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse observation.WorksheetRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse
           observation.SelectedColumn > SpreadsheetRangeAddress.ExcelMaxColumns OrElse observation.WorksheetColumn > SpreadsheetRangeAddress.ExcelMaxColumns OrElse
           Not selected.Add((observation.SelectedRow, observation.SelectedColumn)) OrElse
           (detached AndAlso (observation.WorksheetRow <> 0 OrElse observation.WorksheetColumn <> 0)) Then
            Throw New ArgumentException("The paired measurement coordinates are invalid for this source.")
        End If
    End Sub

    Private Shared Function DifferenceIssue(input As SpreadsheetPairedNumericInput, cancellation As CancellationToken) As SpreadsheetValidationIssue
        For Each pair In input.Pairs
            cancellation.ThrowIfCancellationRequested()
            If Double.IsInfinity(pair.First.Value - pair.Second.Value) Then
                Return New SpreadsheetValidationIssue("wilcoxon.difference-nonfinite", SpreadsheetValidationSeverity.[Error],
                    "Subtracting the second measurement from the first produces a nonfinite difference in this pair.",
                    "pairs.difference", pair.First.SelectedRow, pair.First.SelectedColumn, pair.First.WorksheetRow, pair.First.WorksheetColumn)
            End If
        Next
        Return Nothing
    End Function

    Private Shared Function Describe(data As Double(,), input As SpreadsheetPairedNumericInput, differences As Double()) As ResultTable
        Return PairedTTestApplicationService.PrepareDescriptive(data, input.FirstName, input.SecondName, differences)
    End Function

    Private Shared Function BlankUnavailableDescriptives(table As ResultTableOutputModel) As Boolean
        Dim found = table.PvalueCells.RemoveAll(Function(address)
                                                    Dim row = table.TitleRows + table.HeaderTopRows + address.BodyRow - 1
                                                    Dim column = table.HeaderLeftColumns + address.BodyColumn - 1
                                                    Dim value = table.Values(row, column)
                                                    If TypeOf value Is Double AndAlso CDbl(value) >= 0.0R AndAlso CDbl(value) <= 1.0R Then Return False
                                                    table.Values(row, column) = Nothing
                                                    Return True
                                                End Function) > 0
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

    Private Shared Function ReportWarnings(input As SpreadsheetPairedNumericInput, inference As WilcoxonSignedRankInference) As List(Of AnalysisWarning)
        Dim warnings As New List(Of AnalysisWarning)()
        If input.Provenance IsNot Nothing Then
            Dim issues = input.Provenance.Diagnostics.Where(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Warning).ToArray()
            If issues.Length <= PortableOutputCodec.MaximumArtifacts \ 2 Then
                warnings.AddRange(issues.Select(Function(issue) New AnalysisWarning(issue.Code, issue.Message, issue.FieldPath)))
            Else
                warnings.AddRange(issues.GroupBy(Function(issue) issue.Code).Select(Function(group) New AnalysisWarning(group.Key,
                    String.Format(CultureInfo.InvariantCulture, "{0} paired input notices: {1}", group.Count(), group.First().Message), "wilcoxon.input")))
            End If
        End If
        If inference.Status = WilcoxonInferenceStatus.NoNonzeroDifferences Then
            warnings.Add(New AnalysisWarning("WILCOXON_NO_NONZERO_DIFFERENCES", "All complete differences are zero. Each displayed p-value of 1 is a no-information convention. The normal statistic and exact tails are unavailable.", "wilcoxon.inference"))
        ElseIf inference.ExactCounts Is Nothing Then
            warnings.Add(New AnalysisWarning("WILCOXON_EXACT_UNAVAILABLE", "Exact signed-rank tails are available for one to sixty nonzero differences.", "wilcoxon.exact"))
        End If
        If inference.ShiftIntervalMethod = WilcoxonIntervalMethod.None Then
            warnings.Add(New AnalysisWarning("WILCOXON_SHIFT_INTERVAL_UNAVAILABLE",
                "The Hodges–Lehmann shift interval is unavailable. " & ShiftExplanation(inference.ShiftUnavailableReason), "wilcoxon.shift"))
        End If
        Return warnings
    End Function

    Private Shared Function ShiftExplanation(reason As WilcoxonShiftUnavailableReason) As String
        Select Case reason
            Case WilcoxonShiftUnavailableReason.InsufficientPairs : Return "At least four complete pairs are required."
            Case WilcoxonShiftUnavailableReason.TiesOrZeros : Return "The interval requires nonzero differences with distinct absolute ranks."
            Case WilcoxonShiftUnavailableReason.UnattainableLevel : Return "The requested confidence level does not support finite endpoints for these data."
            Case WilcoxonShiftUnavailableReason.WalshResourceLimit : Return "The Walsh averages could not be allocated within the calculation budget."
            Case Else : Return String.Empty
        End Select
    End Function
End Class
