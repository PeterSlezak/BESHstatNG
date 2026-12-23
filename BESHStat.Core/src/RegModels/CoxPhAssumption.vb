Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.Core.survival

''' <summary>Right-censored, unweighted proportional hazards score information at a completed fit.</summary>
Friend NotInheritable Class CoxPhAssumption
    Friend Shared ReadOnly TransformNames As IReadOnlyList(Of String) =
        Array.AsReadOnly({"identity", "log", "rank", "km"})
    Private Const BaseInformationUnavailable As String = "The fitted main-effect information is singular or ill-conditioned."
    Private Const TimeInformationUnavailable As String = "The time-effect information is singular or ill-conditioned for this hypothesis."
    Private ReadOnly _score As Double()()
    Private ReadOnly _information As Double()(,)
    Private ReadOnly _unavailable As String()
    Private ReadOnly _eventTransforms As Dictionary(Of Double, Double())

    Private Sub New(ties As TieMethod, score As Double()(), information As Double()(,),
                    unavailable As String(), eventTransforms As Dictionary(Of Double, Double()))
        Me.Ties = ties
        _score = score
        _information = information
        _unavailable = unavailable
        _eventTransforms = eventTransforms
    End Sub

    Friend ReadOnly Property Ties As TieMethod

    Friend Shared Function Unavailable(ties As TieMethod, reason As String) As CoxPhAssumption
        Return New CoxPhAssumption(DiagnosticTies(ties), Nothing, Nothing,
                                    Enumerable.Repeat(reason, TransformNames.Count).ToArray(), Nothing)
    End Function

    Private Shared Function DiagnosticTies(ties As TieMethod) As TieMethod
        Return If(ties = TieMethod.Efron, TieMethod.Efron, TieMethod.Breslow)
    End Function

    Friend Function TransformedEventTime(transform As Integer, time As Double) As Double
        Return _eventTransforms(time)(transform)
    End Function

    Friend Function Test(transform As Integer, columns As Integer()) As CoxPhAssumptionTest
        Dim reason = _unavailable(transform)
        If reason IsNot Nothing Then Return New CoxPhAssumptionTest(Nothing, Nothing, reason)

        Dim information = _information(transform)
        Dim score = _score(transform)
        Dim statistic As Double
        If columns.Length = 1 Then
            Dim column = columns(0)
            If information(column, column) <= 0.0R Then Return New CoxPhAssumptionTest(Nothing, Nothing, TimeInformationUnavailable)
            Dim normalized = score(column) / Math.Sqrt(information(column, column))
            statistic = normalized * normalized
        Else
            Dim factor = InformationFactor.Create(information, columns)
            If factor Is Nothing Then Return New CoxPhAssumptionTest(Nothing, Nothing, TimeInformationUnavailable)
            Dim standardized = factor.Standardize(columns.Select(Function(column) score(column)).ToArray())
            statistic = standardized.Sum(Function(value) value * value)
        End If
        If Not Finite(statistic) Then Return New CoxPhAssumptionTest(Nothing, Nothing, "The chi-square statistic exceeds the numeric range.")
        Dim pValue = BlockedChiSquareTail.Survival(statistic, columns.Length)
        If Not Finite(pValue) OrElse pValue <= 0.0R Then
            Return New CoxPhAssumptionTest(statistic, Nothing, "The upper-tail probability is below the representable range.")
        End If
        Return New CoxPhAssumptionTest(statistic, pValue, Nothing)
    End Function

    Friend Shared Function Compute(records As List(Of SurvivalRecord), beta As Double(), fitTies As TieMethod,
                                   cancellation As CancellationToken) As CoxPhAssumption
        CheckCancellation(cancellation)
        Dim ties = DiagnosticTies(fitTies)
        Dim width = beta.Length
        ' Bound the simultaneous work matrices independently of the size of the fitted worksheet.
        If CLng(width) * width > 400000L Then
            Return Unavailable(ties, "The fitted design exceeds the PH score test matrix workspace limit.")
        End If

        Dim transformCount = TransformNames.Count
        Dim failures As New Dictionary(Of Double, Double())()
        Dim failureCount = 0
        Dim survival = 1.0R
        Dim minimum(transformCount - 1) As Double, maximum(transformCount - 1) As Double
        For k = 0 To transformCount - 1
            minimum(k) = Double.PositiveInfinity
            maximum(k) = Double.NegativeInfinity
        Next
        Dim reasons(transformCount - 1) As String
        Dim ordered = records.OrderBy(Function(row) row.Time).ToArray()
        Dim first = 0
        While first < ordered.Length
            CheckCancellation(cancellation)
            Dim time = ordered(first).Time
            If Not Finite(time) Then Return Unavailable(ties, "The fitted follow-up times are outside the numeric range.")
            Dim last = first, deaths = 0
            While last < ordered.Length AndAlso ordered(last).Time = time
                If ordered(last).Censorship = 1 Then deaths += 1
                last += 1
            End While
            If deaths > 0 Then
                Dim values = {time, If(time > 0.0R, Math.Log(time), Double.NaN),
                              (CDbl(first) + last + 1.0R) * 0.5R, 1.0R - survival}
                failures.Add(time, values)
                failureCount += deaths
                For k = 0 To transformCount - 1
                    minimum(k) = Math.Min(minimum(k), values(k))
                    maximum(k) = Math.Max(maximum(k), values(k))
                Next
                survival *= 1.0R - CDbl(deaths) / (ordered.Length - first)
            End If
            first = last
        End While

        Dim centered As New Dictionary(Of Double, Double())(failures.Count)
        Dim mean(transformCount - 1) As Double
        Dim divisor(transformCount - 1) As Double
        Dim origin(transformCount - 1) As Double
        For k = 0 To transformCount - 1
            If Not Finite(minimum(k)) OrElse Not Finite(maximum(k)) Then
                reasons(k) = If(k = 1 AndAlso failureCount > 0, "Log time requires strictly positive failure times.",
                                "At least two distinct failure times are required.")
            ElseIf minimum(k) = maximum(k) Then
                reasons(k) = "The transformed failure times are constant."
            Else
                origin(k) = minimum(k) * 0.5R + maximum(k) * 0.5R
                divisor(k) = Math.Max(maximum(k) - origin(k), origin(k) - minimum(k))
            End If
        Next
        If reasons.All(Function(reason) reason IsNot Nothing) Then
            Return New CoxPhAssumption(ties, Nothing, Nothing, reasons, failures)
        End If
        For Each pair In failures
            CheckCancellation(cancellation)
            Dim values(transformCount - 1) As Double
            For k = 0 To transformCount - 1
                If reasons(k) Is Nothing Then values(k) = (pair.Value(k) - origin(k)) / divisor(k)
            Next
            centered.Add(pair.Key, values)
        Next
        Dim seen = 0
        For Each row In ordered
            If row.Censorship <> 1 Then Continue For
            seen += 1
            If (seen And 255) = 0 Then CheckCancellation(cancellation)
            Dim values = centered(row.Time)
            For k = 0 To transformCount - 1
                mean(k) += (values(k) - mean(k)) / seen
            Next
        Next
        For Each values In centered.Values
            For k = 0 To transformCount - 1
                values(k) -= mean(k)
            Next
        Next

        Dim low = DirectCast(records(0).Covariates.Clone(), Double())
        Dim high = DirectCast(low.Clone(), Double())
        Dim columnCenter(width - 1) As Double, columnScale(width - 1) As Double
        Dim visited = 0
        For Each row In records
            visited += 1
            If (visited And 255) = 0 Then CheckCancellation(cancellation)
            For col = 0 To width - 1
                low(col) = Math.Min(low(col), row.Covariates(col))
                high(col) = Math.Max(high(col), row.Covariates(col))
            Next
        Next
        For col = 0 To width - 1
            columnCenter(col) = low(col) * 0.5R + high(col) * 0.5R
            columnScale(col) = Math.Max(high(col) - columnCenter(col), columnCenter(col) - low(col))
            If Not Finite(columnScale(col)) OrElse columnScale(col) <= 0.0R Then Return Unavailable(ties, BaseInformationUnavailable)
        Next

        Dim a(width - 1, width - 1) As Double
        Dim score(transformCount - 1)() As Double
        Dim cross(transformCount - 1)(,) As Double
        Dim timeInfo(transformCount - 1)(,) As Double
        For k = 0 To transformCount - 1
            If reasons(k) IsNot Nothing Then Continue For
            score(k) = New Double(width - 1) {}
            cross(k) = New Double(width - 1, width - 1) {}
            timeInfo(k) = New Double(width - 1, width - 1) {}
        Next
        Dim risk As New WeightedMoments(width), dead As New WeightedMoments(width)
        Dim mixture As New WeightedMoments(width)
        Dim x(width - 1) As Double, blockScore(width - 1) As Double
        Dim blockInfo(width - 1, width - 1) As Double

        For Each stratum In records.GroupBy(Function(row) row.Stratum, StringComparer.Ordinal)
            CheckCancellation(cancellation)
            Dim rows = stratum.OrderByDescending(Function(row) row.Time).ThenBy(Function(row) row.Index).ToArray()
            risk.Clear()
            first = 0
            While first < rows.Length
                CheckCancellation(cancellation)
                Dim time = rows(first).Time
                Dim last = first, deaths = 0
                Array.Clear(blockScore, 0, width)
                dead.Clear()
                While last < rows.Length AndAlso rows(last).Time = time
                    If (last And 255) = 0 Then CheckCancellation(cancellation)
                    Dim row = rows(last)
                    Dim eta = 0.0R
                    For col = 0 To width - 1
                        eta += row.Covariates(col) * beta(col)
                        x(col) = (row.Covariates(col) - columnCenter(col)) / columnScale(col)
                    Next
                    If Not Finite(eta) Then Return Unavailable(ties, "A fitted linear predictor exceeds the numeric range.")
                    If row.Censorship = 1 Then
                        dead.Add(eta, x)
                        deaths += 1
                        For col = 0 To width - 1
                            blockScore(col) += x(col)
                        Next
                    Else
                        risk.Add(eta, x)
                    End If
                    last += 1
                End While

                If deaths > 0 Then
                    Array.Clear(blockInfo, 0, blockInfo.Length)
                    Dim substeps = If(ties = TieMethod.Efron, deaths, 1)
                    Dim multiplicity = If(ties = TieMethod.Efron, 1.0R, CDbl(deaths))
                    For stepIndex = 0 To substeps - 1
                        If (stepIndex And 63) = 0 Then CheckCancellation(cancellation)
                        mixture.Combine(risk, dead, CDbl(deaths - stepIndex) / deaths)
                        For col = 0 To width - 1
                            blockScore(col) -= multiplicity * mixture.Mean(col)
                            For other = 0 To col
                                blockInfo(col, other) += multiplicity * mixture.Covariance(col, other)
                            Next
                        Next
                    Next
                    Dim g = centered(time)
                    For col = 0 To width - 1
                        For other = 0 To col
                            a(col, other) += blockInfo(col, other)
                        Next
                        For k = 0 To transformCount - 1
                            If reasons(k) IsNot Nothing Then Continue For
                            score(k)(col) += g(k) * blockScore(col)
                            For other = 0 To col
                                Dim weighted = g(k) * blockInfo(col, other)
                                cross(k)(col, other) += weighted
                                timeInfo(k)(col, other) += g(k) * weighted
                            Next
                        Next
                    Next
                    ' The first substep retains all failures for earlier risk sets.
                    If substeps > 1 Then mixture.Combine(risk, dead, 1.0R)
                    Dim previousRisk = risk
                    risk = mixture
                    mixture = previousRisk
                End If
                first = last
            End While
        Next

        Dim allColumns = Enumerable.Range(0, width).ToArray()
        Dim nuisance = InformationFactor.Create(a, allColumns)
        If nuisance Is Nothing Then Return New CoxPhAssumption(ties, Nothing, Nothing,
            reasons.Select(Function(reason) If(reason, BaseInformationUnavailable)).ToArray(), failures)

        For k = 0 To transformCount - 1
            CheckCancellation(cancellation)
            If reasons(k) IsNot Nothing Then Continue For
            Dim standardized(width - 1)() As Double
            Dim column(width - 1) As Double
            For col = 0 To width - 1
                For row = 0 To width - 1
                    column(row) = cross(k)(Math.Max(row, col), Math.Min(row, col))
                Next
                standardized(col) = nuisance.Standardize(column)
            Next
            For col = 0 To width - 1
                Dim unadjusted = timeInfo(k)(col, col)
                For other = 0 To col
                    Dim adjustment = 0.0R
                    For row = 0 To width - 1
                        adjustment += standardized(col)(row) * standardized(other)(row)
                    Next
                    timeInfo(k)(col, other) -= adjustment
                Next
                ' A positive difference near roundoff carries no verified information.
                If timeInfo(k)(col, col) <= InformationFactor.RelativePivot(width) * unadjusted Then
                    timeInfo(k)(col, col) = 0.0R
                End If
            Next
        Next
        Return New CoxPhAssumption(ties, score, timeInfo, reasons, failures)
    End Function

    Private Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function

    Private Shared Sub CheckCancellation(cancellation As CancellationToken)
        cancellation.ThrowIfCancellationRequested()
        CoreServices.Regression.ThrowIfCancellationRequested("Cox proportional hazards assumption test cancelled.")
    End Sub

    ''' <summary>Normalized weighted central moments with a running log-weight scale.</summary>
    Private NotInheritable Class WeightedMoments
        Private _logScale As Double
        Private _weight As Double
        Private ReadOnly _difference As Double()
        Friend ReadOnly Mean As Double()
        Friend ReadOnly Covariance As Double(,)

        Friend Sub New(width As Integer)
            Mean = New Double(width - 1) {}
            Covariance = New Double(width - 1, width - 1) {}
            _difference = New Double(width - 1) {}
            Clear()
        End Sub

        Friend Sub Clear()
            _logScale = Double.NegativeInfinity
            _weight = 0.0R
        End Sub

        Friend Sub Add(eta As Double, values As Double())
            Dim scale = Math.Max(_logScale, eta)
            Dim oldWeight = _weight * Math.Exp(_logScale - scale)
            Dim newWeight = Math.Exp(eta - scale)
            Dim total = oldWeight + newWeight
            Dim left = oldWeight / total, right = newWeight / total
            ' Clear leaves old buffer contents in place and the zero fraction discards them.
            For col = 0 To Mean.Length - 1
                _difference(col) = values(col) - Mean(col)
                Mean(col) = If(right <= 0.5R, Mean(col) + right * _difference(col), values(col) - left * _difference(col))
                For other = 0 To col
                    Covariance(col, other) = left * Covariance(col, other) +
                        left * right * _difference(col) * _difference(other)
                Next
            Next
            _logScale = scale
            _weight = total
        End Sub

        Friend Sub Combine(risk As WeightedMoments, deaths As WeightedMoments, deathFraction As Double)
            _logScale = Math.Max(risk._logScale, deaths._logScale)
            Dim riskWeight = risk._weight * Math.Exp(risk._logScale - _logScale)
            Dim deathWeight = deathFraction * deaths._weight * Math.Exp(deaths._logScale - _logScale)
            _weight = riskWeight + deathWeight
            Dim left = riskWeight / _weight, right = deathWeight / _weight
            For col = 0 To Mean.Length - 1
                _difference(col) = risk.Mean(col) - deaths.Mean(col)
                Mean(col) = left * risk.Mean(col) + right * deaths.Mean(col)
                For other = 0 To col
                    Covariance(col, other) = left * risk.Covariance(col, other) +
                        right * deaths.Covariance(col, other) + left * right * _difference(col) * _difference(other)
                Next
            Next
        End Sub
    End Class

    ''' <summary>Cholesky of a diagonal-equilibrated principal block, with no ridge or rank truncation.</summary>
    Private NotInheritable Class InformationFactor
        Private ReadOnly _scale As Double()
        Private ReadOnly _lower As Double(,)

        Private Sub New(scale As Double(), lower As Double(,))
            _scale = scale
            _lower = lower
        End Sub

        Friend Shared Function RelativePivot(width As Integer) As Double
            Return 64.0R * width * 2.2204460492503131E-16R
        End Function

        Friend Shared Function Create(matrix As Double(,), columns As Integer()) As InformationFactor
            Dim width = columns.Length
            Dim scale(width - 1) As Double, lower(width - 1, width - 1) As Double
            For i = 0 To width - 1
                Dim diagonal = matrix(columns(i), columns(i))
                If Not Finite(diagonal) OrElse diagonal <= 0.0R Then Return Nothing
                scale(i) = Math.Sqrt(diagonal)
            Next
            For i = 0 To width - 1
                For j = 0 To i
                    Dim value = If(i = j, 1.0R,
                        matrix(Math.Max(columns(i), columns(j)), Math.Min(columns(i), columns(j))) / scale(i) / scale(j))
                    For inner = 0 To j - 1
                        value -= lower(i, inner) * lower(j, inner)
                    Next
                    If Not Finite(value) Then Return Nothing
                    If i = j Then
                        If value <= RelativePivot(width) Then Return Nothing
                        lower(i, i) = Math.Sqrt(value)
                    Else
                        lower(i, j) = value / lower(j, j)
                    End If
                Next
            Next
            Return New InformationFactor(scale, lower)
        End Function

        Friend Function Standardize(values As Double()) As Double()
            Dim result(values.Length - 1) As Double
            For i = 0 To values.Length - 1
                Dim value = values(i) / _scale(i)
                For j = 0 To i - 1
                    value -= _lower(i, j) * result(j)
                Next
                result(i) = value / _lower(i, i)
            Next
            Return result
        End Function
    End Class
End Class

Friend NotInheritable Class CoxPhAssumptionTest
    Friend Sub New(statistic As Double?, probability As Double?, unavailable As String)
        Me.Statistic = statistic
        Me.Probability = probability
        Me.Unavailable = unavailable
    End Sub

    Friend ReadOnly Property Statistic As Double?
    Friend ReadOnly Property Probability As Double?
    Friend ReadOnly Property Unavailable As String
End Class
