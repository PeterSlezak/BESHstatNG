Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.survival

Friend NotInheritable Class CoxFitAvailability
    Private Sub New()
    End Sub

    Friend Shared Function AssessDesign(records As List(Of SurvivalRecord), ordinaryRank As Integer, ties As TieMethod,
                                        cancellation As CancellationToken) As CoxFitStatus
        If Not records.Any(Function(record) record.Censorship = 1) Then Return CoxFitStatus.NoEvents
        Dim p = records(0).Covariates.Length

        ' The native moment calculation forms raw Xj*Xk products. Any value
        ' above the square-root limit can overflow at the null model.
        Dim maxCovariate = Math.Sqrt(Double.MaxValue)
        If records.Any(Function(record) record.Covariates.Any(Function(value) Math.Abs(value) > maxCovariate)) Then
            Return CoxFitStatus.Overflow
        End If

        Dim differences As New List(Of Double())
        Dim upperPossible = Enumerable.Repeat(True, p).ToArray()
        Dim lowerPossible = Enumerable.Repeat(True, p).ToArray()
        Dim upperStrict(p - 1), lowerStrict(p - 1) As Boolean
        For Each stratum In records.GroupBy(Function(record) record.Stratum, StringComparer.Ordinal)
            cancellation.ThrowIfCancellationRequested()
            Dim risk As New List(Of SurvivalRecord)
            Dim largestInformativeRisk = 0
            Dim riskMin = Enumerable.Repeat(Double.PositiveInfinity, p).ToArray()
            Dim riskMax = Enumerable.Repeat(Double.NegativeInfinity, p).ToArray()
            For Each instant In stratum.GroupBy(Function(record) record.Time).OrderByDescending(Function(group) group.Key)
                cancellation.ThrowIfCancellationRequested()
                Dim failures = instant.Where(Function(record) record.Censorship = 1).ToArray()
                Dim alternatives = If(ties = TieMethod.Exact, instant.Where(Function(record) record.Censorship = 0), instant.AsEnumerable())
                For Each record In alternatives
                    For j = 0 To p - 1
                        riskMin(j) = Math.Min(riskMin(j), record.Covariates(j))
                        riskMax(j) = Math.Max(riskMax(j), record.Covariates(j))
                    Next
                Next
                risk.AddRange(instant)
                If failures.Length > 0 AndAlso (ties <> TieMethod.Exact OrElse failures.Length < risk.Count) Then
                    largestInformativeRisk = risk.Count
                    For Each failure In failures
                        For j = 0 To p - 1
                            Dim observed = failure.Covariates(j)
                            upperPossible(j) = upperPossible(j) AndAlso observed >= riskMax(j)
                            lowerPossible(j) = lowerPossible(j) AndAlso observed <= riskMin(j)
                            upperStrict(j) = upperStrict(j) OrElse observed > riskMin(j)
                            lowerStrict(j) = lowerStrict(j) OrElse observed < riskMax(j)
                        Next
                    Next
                End If
                ' Today's failures are eligible alternatives for every earlier event.
                If ties = TieMethod.Exact Then
                    For Each failure In failures
                        For j = 0 To p - 1
                            riskMin(j) = Math.Min(riskMin(j), failure.Covariates(j))
                            riskMax(j) = Math.Max(riskMax(j), failure.Covariates(j))
                        Next
                    Next
                End If
            Next
            ' Risk sets are nested within each stratum. The earliest informative
            ' risk set spans all the within-risk-set differences for this stratum.
            For i = 1 To largestInformativeRisk - 1
                Dim row = risk(i)
                Dim baseline = risk(0)
                differences.Add(Enumerable.Range(0, p).Select(Function(j) row.Covariates(j) - baseline.Covariates(j)).ToArray())
            Next
        Next

        Dim design(differences.Count - 1, p - 1) As Double
        For i = 0 To differences.Count - 1
            For j = 0 To p - 1
                design(i, j) = differences(i)(j)
            Next
        Next
        Dim rank = SpreadsheetModelInputCompiler.EstimateRank(design, True)
        If rank = 0 Then Return CoxFitStatus.NoInformation
        If rank < p OrElse ordinaryRank < p Then Return CoxFitStatus.NonEstimable

        ' Sufficient proof of monotonicity on a selected coefficient axis:
        ' each event maximizes (or minimizes) its coordinate among alternatives,
        ' and at least one valid replacement is strict.
        For j = 0 To p - 1
            If (upperPossible(j) AndAlso upperStrict(j)) OrElse (lowerPossible(j) AndAlso lowerStrict(j)) Then
                Return CoxFitStatus.MonotoneLikelihood
            End If
        Next
        Return CoxFitStatus.Converged
    End Function

    Friend Shared Function AssessFit(fit As CoxResult, options As CoxOptions) As CoxFitStatus
        If fit.Coefficients Is Nothing OrElse fit.Coefficients.Any(Function(value) Not Finite(value)) OrElse
            Not Finite(fit.LogLikelihood) OrElse Not Finite(fit.LogLikelihoodNull) Then Return CoxFitStatus.Overflow
        If Not fit.Converged OrElse fit.Iterations <= 0 Then Return CoxFitStatus.IterationLimit
        If fit.LogLikelihood < fit.LogLikelihoodNull AndAlso fit.LogLikelihoodNull - fit.LogLikelihood >
            64 * 1.1102230246251565E-16R * Math.Max(1, Math.Abs(fit.LogLikelihoodNull)) Then Return CoxFitStatus.NonEstimable
        Dim p = fit.Coefficients.Length
        Dim selectedCovariance = If(options.RobustVariance, fit.VarCovRobust, fit.VarCov)
        If Not ValidCovariance(fit.VarCov, p) OrElse Not ValidCovariance(selectedCovariance, p) Then Return CoxFitStatus.SingularInformation
        Return CoxFitStatus.Converged
    End Function

    Friend Shared Function ProvesMonotoneAlongFit(records As List(Of SurvivalRecord), coefficients As Double(), ties As TieMethod,
                                                  cancellation As CancellationToken) As Boolean
        If coefficients.Length < 2 Then Return False
        Dim scale = coefficients.Max(Function(value) Math.Abs(value))
        If scale = 0 Then Return False
        Dim direction = coefficients.Select(Function(value) value / scale).ToArray()
        Dim anyStrict As Boolean = False
        For Each stratum In records.GroupBy(Function(record) record.Stratum, StringComparer.Ordinal)
            Dim upperRisk = Double.NegativeInfinity
            For Each instant In stratum.GroupBy(Function(record) record.Time).OrderByDescending(Function(group) group.Key)
                cancellation.ThrowIfCancellationRequested()
                Dim failures As New List(Of SurvivalRecord)
                For Each record In instant
                    If record.Censorship = 1 Then
                        failures.Add(record)
                    Else
                        upperRisk = Math.Max(upperRisk, Project(record.Covariates, direction, 1))
                    End If
                Next

                ' Exact compares the selected failures with alternative subsets. For
                ' Breslow and Efron, distinct tied failures are also alternatives
                ' to one another, so this strict proof handles only identical ties.
                If ties <> TieMethod.Exact AndAlso failures.Count > 1 AndAlso
                    failures.Skip(1).Any(Function(record) Not record.Covariates.SequenceEqual(failures(0).Covariates)) Then Return False
                For Each failure In failures
                    If Double.IsNegativeInfinity(upperRisk) Then Continue For
                    If Project(failure.Covariates, direction, -1) <= upperRisk Then Return False
                    anyStrict = True
                Next
                For Each failure In failures
                    upperRisk = Math.Max(upperRisk, Project(failure.Covariates, direction, 1))
                Next
            Next
        Next
        Return anyStrict
    End Function

    Private Shared Function Project(values As Double(), direction As Double(), bound As Integer) As Double
        Dim dot As Double = 0
        Dim absoluteSum As Double = 0
        For i = 0 To direction.Length - 1
            Dim product = values(i) * direction(i)
            dot += product
            absoluteSum += Math.Abs(product)
        Next
        ' Require disjoint bounds before treating a floating-point contrast as strict.
        Dim margin = (direction.Length + 4) * 2.2204460492503131E-16R * absoluteSum +
            (direction.Length + 4) * Double.Epsilon
        Return dot + bound * margin
    End Function

    Private Shared Function ValidCovariance(matrix As Double(,), dimensions As Integer) As Boolean
        If matrix Is Nothing OrElse matrix.GetLength(0) <> dimensions OrElse matrix.GetLength(1) <> dimensions Then Return False
        For i = 0 To dimensions - 1
            If Not Finite(matrix(i, i)) OrElse matrix(i, i) <= 0 Then Return False
            For j = 0 To i - 1
                Dim lower = matrix(i, j), upper = matrix(j, i)
                Dim scale = Math.Sqrt(matrix(i, i)) * Math.Sqrt(matrix(j, j))
                If Not Finite(lower) OrElse Not Finite(upper) OrElse Math.Abs(lower - upper) > 1.0E-10R * scale OrElse
                    Math.Abs(lower) > (1.0R + 1.0E-10R) * scale Then Return False
            Next
        Next
        Return True
    End Function

    Friend Shared Function Finite(value As Double) As Boolean
        Return SurvivalWorkflowPolicy.Finite(value)
    End Function
End Class
