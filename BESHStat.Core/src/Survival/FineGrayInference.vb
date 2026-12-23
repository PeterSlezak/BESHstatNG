Option Strict On
Option Explicit On

Imports System
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Matrix

Namespace survival
    Partial Public NotInheritable Class FineGrayModel
        Public Const CoefficientCovarianceMethod As String = "Estimated-censoring sandwich (cmprsk 2.2-12 convention)"

        Private Shared Function CoefficientCovariance(data As Cohort, design As Double(,), beta As Double(),
                                                     information As Double(,), scale As Double(), cancellation As CancellationToken,
                                                     ByRef reason As String) As Double(,)
            Dim n = data.Observations.Length, p = beta.Length
            Dim sorted = Enumerable.Range(0, n).GroupBy(Function(i) data.Observations(i).Time).
                OrderBy(Function(block) block.Key).Select(Function(block) block.ToArray()).ToArray()
            Dim lastTarget = data.Blocks(data.Blocks.Length - 1).Time
            Dim censoring = data.Censoring.Distinct().ToArray()
            Dim competitorTimes = Enumerable.Range(0, n).
                Where(Function(i) data.Observations(i).CauseIndex >= 0 AndAlso data.Observations(i).CauseIndex <> data.Target).
                GroupBy(Function(i) data.Censoring(i)).
                ToDictionary(Function(group) group.Key, Function(group) group.Min(Function(i) data.Observations(i).Time))
            Dim adjustsCensoring = False
            For Each pair In competitorTimes
                If censoring.Length > 1 AndAlso pair.Key.Times.Any(Function(t) pair.Value <= t AndAlso t <= lastTarget) Then
                    reason = "Grouped censoring can affect the risk weights. The package's grouped censoring adjustment is outside the qualified covariance scope."
                    Return Nothing
                End If
                adjustsCensoring = adjustsCensoring OrElse pair.Key.Times.Any(Function(t) pair.Value < t AndAlso t <= lastTarget)
            Next

            Dim influence(n - 1, p - 1), kernel(sorted.Length - 1, p - 1), eta(n - 1), riskWeight(n - 1) As Double
            Dim censors(sorted.Length - 1) As Integer
            If adjustsCensoring Then
                For b = 0 To sorted.Length - 1
                    censors(b) = sorted(b).Count(Function(i) data.Observations(i).CauseIndex = -1)
                Next
            End If
            For i = 0 To n - 1
                For j = 0 To p - 1
                    eta(i) += design(i, j) * beta(j)
                Next
            Next

            Dim mean(p - 1), prefix(p - 1) As Double
            For Each block In data.Blocks
                cancellation.ThrowIfCancellationRequested()
                Dim peak = Double.NegativeInfinity
                For i = 0 To n - 1
                    Dim weight = data.Weight(i, block.Time)
                    riskWeight(i) = If(weight > 0, eta(i) + Math.Log(weight), Double.NegativeInfinity)
                    peak = Math.Max(peak, riskWeight(i))
                Next
                Dim denominator = 0.0, massCorrection = 0.0
                Array.Clear(mean, 0, p)
                For i = 0 To n - 1
                    riskWeight(i) = Math.Exp(riskWeight(i) - peak)
                    AddWithCorrection(denominator, massCorrection, riskWeight(i))
                    For j = 0 To p - 1
                        mean(j) += riskWeight(i) * design(i, j)
                    Next
                Next
                denominator += massCorrection
                For j = 0 To p - 1
                    mean(j) /= denominator
                Next
                For Each i In block.Events
                    For j = 0 To p - 1
                        influence(i, j) += design(i, j) - mean(j)
                    Next
                Next

                Array.Clear(prefix, 0, p)
                For b = 0 To sorted.Length - 1
                    Dim time = data.Observations(sorted(b)(0)).Time
                    ' Evaluate the kernel before adding competing failures tied at this censor time.
                    If censors(b) > 0 AndAlso time <= block.Time Then
                        For j = 0 To p - 1
                            kernel(b, j) += prefix(j)
                        Next
                    End If
                    For Each i In sorted(b)
                        If riskWeight(i) = 0 Then Continue For
                        Dim multiplier = block.Events.Length * riskWeight(i) / denominator
                        For j = 0 To p - 1
                            Dim contrast = multiplier * (design(i, j) - mean(j))
                            influence(i, j) -= contrast
                            If adjustsCensoring AndAlso time < block.Time Then prefix(j) += contrast
                        Next
                    Next
                Next
            Next

            If adjustsCensoring Then
                Array.Clear(prefix, 0, p)
                Dim atRisk = n
                For b = 0 To sorted.Length - 1
                    cancellation.ThrowIfCancellationRequested()
                    Dim fraction = CDbl(censors(b)) / atRisk
                    For j = 0 To p - 1
                        prefix(j) -= fraction * kernel(b, j) / atRisk
                    Next
                    For Each i In sorted(b)
                        For j = 0 To p - 1
                            influence(i, j) += prefix(j)
                            If data.Observations(i).CauseIndex = -1 Then influence(i, j) += kernel(b, j) / atRisk
                        Next
                    Next
                    atRisk -= sorted(b).Length
                Next
            End If

            Dim fault = 0
            Dim bread = Cholesky(information, fault, errorRaise:=False)
            reason = "Coefficient covariance is singular, ill-conditioned or outside numeric range."
            If fault <> 0 Then Return Nothing
            Dim covariance(p - 1, p - 1), correction(p - 1, p - 1), subject(p - 1) As Double
            For i = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                For j = 0 To p - 1
                    subject(j) = influence(i, j)
                Next
                Dim solved = CholeskySolve(bread, subject)
                For j = 0 To p - 1
                    For k = 0 To j
                        AddWithCorrection(covariance(j, k), correction(j, k), solved(j) * solved(k))
                    Next
                Next
            Next
            Dim standardized(p - 1, p - 1), deviations(p - 1) As Double
            For j = 0 To p - 1
                For k = 0 To j
                    covariance(j, k) += correction(j, k)
                Next
                If Not Finite(covariance(j, j)) OrElse covariance(j, j) <= 0 Then Return Nothing
                deviations(j) = Math.Sqrt(covariance(j, j))
            Next
            For j = 0 To p - 1
                For k = 0 To j
                    Dim correlation = covariance(j, k) / deviations(j) / deviations(k)
                    If Not Finite(correlation) Then Return Nothing
                    standardized(j, k) = correlation
                    standardized(k, j) = correlation
                    ' Divide by the larger scale first unless that would underflow.
                    Dim entry = covariance(j, k) / Math.Max(scale(j), scale(k))
                    Dim restored = If(entry = 0, covariance(j, k) / Math.Min(scale(j), scale(k)) / Math.Max(scale(j), scale(k)),
                                      entry / Math.Min(scale(j), scale(k)))
                    If Not Finite(restored) OrElse (restored = 0 AndAlso covariance(j, k) <> 0) Then Return Nothing
                    covariance(j, k) = restored
                    covariance(k, j) = restored
                Next
            Next
            If Not AdmissibleStandardizedCovariance(standardized) Then Return Nothing
            reason = CoefficientCovarianceMethod
            Return covariance
        End Function
        ''' <summary>Validate a reported original-unit coefficient covariance without refitting.</summary>
        Public Shared Function IsAdmissibleCoefficientCovariance(covariance As Double(,)) As Boolean
            If covariance Is Nothing Then Return False
            Dim count = covariance.GetLength(0)
            If count < 1 OrElse count > MaximumColumns OrElse covariance.GetLength(1) <> count Then Return False
            Dim deviations(count - 1) As Double
            For i = 0 To count - 1
                Dim variance = covariance(i, i)
                If Not Finite(variance) OrElse variance <= 0 Then Return False
                deviations(i) = Math.Sqrt(variance)
            Next
            Dim standardized(count - 1, count - 1) As Double
            For i = 0 To count - 1
                For j = 0 To i
                    Dim value = covariance(i, j)
                    If Not Finite(value) OrElse value <> covariance(j, i) Then Return False
                    Dim correlation = value / Math.Max(deviations(i), deviations(j)) /
                        Math.Min(deviations(i), deviations(j))
                    If Not Finite(correlation) Then Return False
                    standardized(i, j) = correlation
                    standardized(j, i) = correlation
                Next
            Next
            Return AdmissibleStandardizedCovariance(standardized)
        End Function

        Private Shared Function AdmissibleStandardizedCovariance(standardized As Double(,)) As Boolean
            Dim fault As Integer
            Dim factor = Cholesky(standardized, fault, errorRaise:=False)
            If fault <> 0 Then Return False
            Dim reciprocalCondition = 1 / (Norm(standardized) * Norm(CholeskyInverse(factor)))
            Return Finite(reciprocalCondition) AndAlso reciprocalCondition >= ConditionFloor
        End Function
    End Class
End Namespace
