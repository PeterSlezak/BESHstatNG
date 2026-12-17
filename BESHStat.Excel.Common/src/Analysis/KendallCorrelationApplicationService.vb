Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.nonparametric

Public NotInheritable Class KendallCorrelationAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional alpha As Double = 0.05R, Optional includeDescriptive As Boolean = True,
                   Optional header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Required,
                   Optional unexpectedCells As UnexpectedNumericCellPolicy = UnexpectedNumericCellPolicy.Error)
        If Not KendallCorrelationApplicationService.IsAlpha(alpha) Then
            Throw New ArgumentOutOfRangeException(NameOf(alpha), "Kendall alpha must be between 0.001 and 0.999.")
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

Public Enum KendallUnavailableReason
    None
    InsufficientPairs
    ConstantMeasurement
    NumericScale
    PairRange
End Enum

''' <summary>Completed Kendall values, with unavailable fields represented by Nothing.</summary>
Public NotInheritable Class KendallCorrelationInference
    Friend Sub New(sampleSize As Integer, alpha As Double, reason As KendallUnavailableReason,
                   Optional tau As Double? = Nothing, Optional normalP As Double? = Nothing,
                   Optional normalLower As Double? = Nothing, Optional normalUpper As Double? = Nothing,
                   Optional exactP As Double? = Nothing, Optional exactLower As Double? = Nothing, Optional exactUpper As Double? = Nothing,
                   Optional confidenceLower As Double? = Nothing, Optional confidenceUpper As Double? = Nothing)
        Me.SampleSize = sampleSize
        Me.Alpha = alpha
        Me.UnavailableReason = reason
        Me.Tau = tau
        Me.NormalP = normalP
        Me.NormalLower = normalLower
        Me.NormalUpper = normalUpper
        Me.ExactP = exactP
        Me.ExactLower = exactLower
        Me.ExactUpper = exactUpper
        Me.ConfidenceLower = confidenceLower
        Me.ConfidenceUpper = confidenceUpper
    End Sub

    Public ReadOnly Property SampleSize As Integer
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property UnavailableReason As KendallUnavailableReason
    Public ReadOnly Property Tau As Double?
    Public ReadOnly Property NormalP As Double?
    Public ReadOnly Property NormalLower As Double?
    Public ReadOnly Property NormalUpper As Double?
    Public ReadOnly Property ExactP As Double?
    Public ReadOnly Property ExactLower As Double?
    Public ReadOnly Property ExactUpper As Double?
    Public ReadOnly Property ConfidenceLower As Double?
    Public ReadOnly Property ConfidenceUpper As Double?
End Class

Public NotInheritable Class KendallCorrelationAnalysisResult
    Friend Sub New(input As SpreadsheetPairedNumericInput, options As KendallCorrelationAnalysisOptions,
                   inference As KendallCorrelationInference, tables As List(Of AnalysisTableArtifact), warnings As List(Of AnalysisWarning))
        Me.Input = input
        Me.Options = options
        Me.Inference = inference
        Me.Tables = tables.AsReadOnly()
        Me.Warnings = warnings.AsReadOnly()
    End Sub

    Public ReadOnly Property Input As SpreadsheetPairedNumericInput
    Public ReadOnly Property Options As KendallCorrelationAnalysisOptions
    Public ReadOnly Property Inference As KendallCorrelationInference
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
End Class

Public NotInheritable Class KendallCorrelationApplicationService
    ' At tail probability 1e-4, subtraction loses at most about 6e-13 relative to the probability.
    ' The independent comparisons reserve the remaining error budget for the normal CDF.
    Private Const SubtractiveTailZ As Double = 3.7190164854556804R
    ' The inherited quadratic coefficient has no cancellation callbacks between its pair comparisons.
    Private Const MaximumPairComparisons As Long = 2000000L
    Friend Const TableHeading As String = "Kendall's tau-b correlation coefficient"
    Friend Shared ReadOnly TableLabels As String() = {
        "Number of valid data pairs", "Tau-b", Nothing, "Two-sided p-value (approx.)",
        "Low-side p-value (approx.)", "Upper-side p-value (approx.)", "Exact Two sided p-value",
        "Exact Low-side p-value", "Exact Upper-side p-value"
    }

    Private Sub New()
    End Sub

    Friend Shared Function IsAlpha(alpha As Double) As Boolean
        Return alpha >= 0.001R AndAlso alpha <= 0.999R
    End Function

    Public Shared Function AdmitWithDiagnostics(input As SpreadsheetPairedRangeInput, header As SpreadsheetHeaderMode,
                                                unexpectedCells As UnexpectedNumericCellPolicy,
                                                ByRef skipped As IReadOnlyList(Of SpreadsheetValidationIssue),
                                                Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of SpreadsheetPairedNumericInput)
        Return PairedRankWorkflowSupport.AdmitWithDiagnostics(input, header, unexpectedCells, skipped, cancellation)
    End Function

    Public Shared Function Run(input As SpreadsheetPairedRangeInput, options As KendallCorrelationAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As KendallCorrelationAnalysisResult
        options = If(options, New KendallCorrelationAnalysisOptions())
        Dim skipped As IReadOnlyList(Of SpreadsheetValidationIssue) = Nothing
        Dim admitted = AdmitWithDiagnostics(input, options.Header, options.UnexpectedCells, skipped, cancellation)
        If Not admitted.Success Then Throw New SpreadsheetInputValidationException(admitted.Validation)
        Return Run(admitted.Data, options, cancellation)
    End Function

    Public Shared Function Run(input As SpreadsheetPairedNumericInput, options As KendallCorrelationAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As KendallCorrelationAnalysisResult
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        options = If(options, New KendallCorrelationAnalysisOptions())
        cancellation.ThrowIfCancellationRequested()
        PairedRankWorkflowSupport.VerifyPairs(input, cancellation)
        Dim first = input.FirstValues, second = input.SecondValues
        Dim warnings = PairedRankWorkflowSupport.AdmissionWarnings(input.Provenance, "kendall.input")
        Dim domain = InspectCorrectedDomain(first, second)
        Dim native As ResultTableOutputModel = Nothing
        Dim inference As KendallCorrelationInference
        If domain.Reason = KendallUnavailableReason.None Then
            Dim kendall As New KendallsTau(first, second, input.FirstName, input.SecondName)
            Dim result = kendall.ComputeWithCancellation(Nothing, options.Alpha, cancellation)
            cancellation.ThrowIfCancellationRequested()
            native = kendall.wrapResults().Single().ToOutputModel()
            inference = CaptureInference(kendall, result, input.Count, warnings)
        Else
            inference = New KendallCorrelationInference(input.Count, options.Alpha, domain.Reason)
            AddUnavailableWarning(domain.Reason, warnings)
        End If

        Dim tables As New List(Of AnalysisTableArtifact) From {New AnalysisTableArtifact(0, MakeTable(native, inference))}
        If options.IncludeDescriptive Then
            Try
                Dim description = PairedRankWorkflowSupport.PrepareDescriptive(first, second, input.FirstName, input.SecondName).ToOutputModel()
                If PairedRankWorkflowSupport.BlankNonfinite(description) Then
                    warnings.Add(New AnalysisWarning("KENDALL_DESCRIPTIVE_VALUES_UNAVAILABLE", "Unavailable descriptive statistics are blank.", "kendall.descriptive"))
                End If
                tables.Add(New AnalysisTableArtifact(1, description))
            Catch ex As Exception When TypeOf ex Is ArithmeticException OrElse TypeOf ex Is ArgumentException OrElse TypeOf ex Is InvalidOperationException
                warnings.Add(New AnalysisWarning("KENDALL_DESCRIPTIVE_UNAVAILABLE", "The optional Kendall descriptive table could not be calculated.", "kendall.descriptive"))
            End Try
        End If
        cancellation.ThrowIfCancellationRequested()
        Return New KendallCorrelationAnalysisResult(input, options, inference, tables, warnings)
    End Function

    Friend Shared Function InspectCorrectedDomain(first As Double(), second As Double()) As (Reason As KendallUnavailableReason, HasTies As Boolean)
        Dim n = first.Length
        If n < 2 Then Return (KendallUnavailableReason.InsufficientPairs, False)
        Dim xCount = first.Distinct().Count(), yCount = second.Distinct().Count()
        Dim ties = xCount <> n OrElse yCount <> n
        If xCount < 2 OrElse yCount < 2 Then Return (KendallUnavailableReason.ConstantMeasurement, ties)
        If n > KendallsTau.MaximumObservations Then Return (KendallUnavailableReason.PairRange, ties)
        Return (KendallUnavailableReason.None, ties)
    End Function

    ' Domain and tail availability for held version 1 portable documents.
    Friend Shared Function InspectDomain(first As Double(), second As Double()) As (Reason As KendallUnavailableReason, HasTies As Boolean)
        Dim n = first.Length
        If n < 2 Then Return (KendallUnavailableReason.InsufficientPairs, False)
        Dim x = first.GroupBy(Function(value) value).OrderBy(Function(group) group.Key).ToArray()
        Dim y = second.GroupBy(Function(value) value).OrderBy(Function(group) group.Key).ToArray()
        Dim hasTies = x.Length <> n OrElse y.Length <> n
        If x.Length < 2 OrElse y.Length < 2 Then Return (KendallUnavailableReason.ConstantMeasurement, hasTies)
        Dim candidates = Choose2(n)
        If candidates > MaximumPairComparisons Then Return (KendallUnavailableReason.PairRange, hasTies)
        Dim firstNonTies = candidates - x.Sum(Function(group) Choose2(group.Count()))
        Dim secondNonTies = candidates - y.Sum(Function(group) Choose2(group.Count()))
        If firstNonTies * secondNonTies > Integer.MaxValue Then Return (KendallUnavailableReason.PairRange, hasTies)

        ' Both ranges must have finite differences, including when a difference in the other axis is zero.
        ' A nonzero minimum cross-product protects all paired permutations, as well as the observed order.
        Dim xValues = x.Select(Function(group) group.Key).ToArray(), yValues = y.Select(Function(group) group.Key).ToArray()
        If Double.IsInfinity(xValues.Last() - xValues(0)) OrElse Double.IsInfinity(yValues.Last() - yValues(0)) OrElse
            MinimumGap(xValues) * MinimumGap(yValues) = 0.0R Then Return (KendallUnavailableReason.NumericScale, hasTies)
        Return (KendallUnavailableReason.None, hasTies)
    End Function

    Private Shared Function Choose2(n As Integer) As Long
        Return CLng(n) * (n - 1) \ 2L
    End Function

    Private Shared Function MinimumGap(sortedDistinct As Double()) As Double
        Dim result = Double.PositiveInfinity
        For i = 1 To sortedDistinct.Length - 1
            result = Math.Min(result, sortedDistinct(i) - sortedDistinct(i - 1))
        Next
        Return result
    End Function

    Friend Shared Function NormalAvailability(n As Integer, tau As Double, hasTies As Boolean) As (TwoSided As Boolean, Lower As Boolean, Upper As Boolean)
        If hasTies Then Return (False, False, False)
        Dim z = tau / Math.Sqrt((4.0R * n + 10.0R) / (9.0R * n * (n - 1.0R)))
        Dim reliable = Math.Abs(z) <= SubtractiveTailZ
        Return (reliable, True, reliable OrElse z < 0.0R)
    End Function

    Private Shared Function CaptureInference(kendall As KendallsTau, result As TestResult, n As Integer,
                                             warnings As List(Of AnalysisWarning)) As KendallCorrelationInference
        Dim tau = result.TestStatistics1
        If Double.IsNaN(tau) OrElse Math.Abs(tau) > 1.0R Then Throw New InvalidOperationException("The Kendall coefficient is outside its supported numeric range.")
        Dim exact = result.bExactAvailable
        If Not exact Then
            warnings.Add(New AnalysisWarning("KENDALL_EXACT_UNAVAILABLE",
                "Exact p-values are available through ten complete pairs, or through 29 when neither axis has ties.", "kendall.exact"))
        End If
        Dim limits = kendall.HasConfidenceInterval AndAlso kendall.ConfidenceLower >= -1.0R AndAlso kendall.ConfidenceUpper <= 1.0R AndAlso
            kendall.ConfidenceLower <= tau AndAlso kendall.ConfidenceUpper >= tau
        If Not limits Then
            warnings.Add(New AnalysisWarning("KENDALL_CI_UNAVAILABLE", "The native approximate Kendall confidence interval is unavailable for these measurements.", "kendall.ci"))
        End If
        Return New KendallCorrelationInference(n, kendall.Alpha, KendallUnavailableReason.None, tau,
            Probability(result.Pvalue, True), Probability(result.PvalueLowerSide, True),
            Probability(result.PvalueUpperSide, True), Probability(result.PvalueExact, exact),
            Probability(result.pValueExactLowerSide, exact), Probability(result.pValueExactUpperSide, exact),
            If(limits, CType(kendall.ConfidenceLower, Double?), Nothing), If(limits, CType(kendall.ConfidenceUpper, Double?), Nothing))
    End Function

    Private Shared Function Probability(value As Double, available As Boolean) As Double?
        If Not available Then Return Nothing
        If Double.IsNaN(value) OrElse value < 0.0R OrElse value > 1.0R Then
            Throw New InvalidOperationException("The Kendall calculation produced an invalid p-value.")
        End If
        Return value
    End Function

    Private Shared Sub AddUnavailableWarning(reason As KendallUnavailableReason, warnings As List(Of AnalysisWarning))
        Select Case reason
            Case KendallUnavailableReason.InsufficientPairs
                warnings.Add(New AnalysisWarning("KENDALL_TOO_FEW_PAIRS", "Select at least two complete measurement pairs.", "kendall.tau"))
            Case KendallUnavailableReason.ConstantMeasurement
                warnings.Add(New AnalysisWarning("KENDALL_CONSTANT_MEASUREMENT", "Select measurements that vary on both axes to estimate Kendall's tau-b.", "kendall.tau"))
            Case KendallUnavailableReason.NumericScale
                warnings.Add(New AnalysisWarning("KD-COEFFICIENT-SCALE", "The input differences are outside the safe scale of the native Kendall calculation. Rescale the measurements and run again.", "kendall.tau"))
            Case KendallUnavailableReason.PairRange
                warnings.Add(New AnalysisWarning("KD-COEFFICIENT-RANGE", "Select at most 5,000 complete pairs for Kendall correlation.", "kendall.tau"))
        End Select
    End Sub

    Private Shared Function MakeTable(native As ResultTableOutputModel, detail As KendallCorrelationInference) As ResultTableOutputModel
        Dim exact = detail.ExactP.HasValue
        Dim body(If(exact, 8, 6), 2) As Object
        For row = 0 To body.GetLength(0) - 1
            body(row, 0) = If(native IsNot Nothing AndAlso row + 1 < native.RowCount AndAlso row <> 5,
                              native.Values(row + 1, 0), TableLabels(row))
        Next
        body(0, 1) = detail.SampleSize
        body(1, 1) = detail.Tau
        If body(2, 0) Is Nothing Then
            body(2, 0) = "Approximate " & (100.0R * (1.0R - detail.Alpha)).ToString(CultureInfo.CurrentCulture) & "% Confidence Interval"
        End If
        body(2, 1) = detail.ConfidenceLower
        body(2, 2) = detail.ConfidenceUpper
        body(3, 1) = detail.NormalP
        body(4, 1) = detail.NormalLower
        body(5, 1) = detail.NormalUpper
        If exact Then
            body(6, 1) = detail.ExactP
            body(7, 1) = detail.ExactLower
            body(8, 1) = detail.ExactUpper
        End If

        Dim table As New ResultTable()
        table.SetBody(body)
        table.AddHeaderTopRow({If(native Is Nothing, TableHeading, DirectCast(native.Values(0, 0), String)), "", ""})
        For row = 3 To body.GetLength(0) - 1
            If body(row, 1) IsNot Nothing Then table.AddPvalueCellToFormat(row + 1, 2)
        Next
        Return table.ToOutputModel()
    End Function

End Class
