Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Threading

Namespace Nca
    Partial Public NotInheritable Class NcaEngine
        Private Const MinimumTerminalPoints As Integer = 3
        Private Const AdjustedTieTolerance As Double = 0.000000000001
        Private Const UnitRoundoff As Double = 1.1102230246251565E-16
        Private Const UnresolvedDecline As String = "unresolved-terminal-decline"

        Private NotInheritable Class TerminalScore
            Public Status As String
            Public Slope As Double?
            Public Intercept As Double?
            Public RSquared As Double?
            Public Adjusted As Double?
            Public FittedLast As Double?
        End Class

        Private Structure CompensatedTotal
            Private sum As Double
            Private correction As Double
            Public Magnitude As Double

            Public Sub Add(value As Double)
                Dim nextSum = sum + value
                correction += If(Math.Abs(sum) >= Math.Abs(value), (sum - nextSum) + value, (value - nextSum) + sum)
                sum = nextSum
                Magnitude += Math.Abs(value)
            End Sub

            Public ReadOnly Property Value As Double
                Get
                    Return sum + correction
                End Get
            End Property
        End Structure

        ' Center at the last quantifiable time and log concentration to retain close-point differences.
        ' Welford updates qualify all trailing windows in a single pass.
        Private NotInheritable Class TerminalRegression
            Private ReadOnly centerTime As Double, timeScale As Double, lastTime As Double, lastConcentration As Double
            Private ReadOnly lastLogConcentration As Double
            Private timeMean As Double, logMean As Double, timeVariance As Double, logVariance As Double
            Private covariance As Double, sampleCount As Integer
            Private sumX As CompensatedTotal, sumY As CompensatedTotal, sumXY As CompensatedTotal
            Private logError As Double, productLogError As Double
            Private sumTimeRadius As Double, sumTimeRadiusLogMagnitude As Double

            Public Sub New(last As NcaPoint, firstFitTime As Double, lastFitTime As Double)
                lastTime = last.Time
                centerTime = lastFitTime
                lastConcentration = last.Concentration
                lastLogConcentration = Math.Log(lastConcentration)
                Dim span = centerTime - firstFitTime
                timeScale = If(span > 0, span, 1)
            End Sub

            Public Sub Add(point As NcaPoint)
                Dim x = (point.Time - centerTime) / timeScale
                Dim y = If(point.Concentration >= lastConcentration,
                           LogDistance(lastConcentration, point.Concentration),
                           -LogDistance(point.Concentration, lastConcentration))
                sampleCount += 1
                Dim dx = x - timeMean, dy = y - logMean
                timeMean += dx / sampleCount
                logMean += dy / sampleCount
                timeVariance += dx * (x - timeMean)
                logVariance += dy * (y - logMean)
                covariance += dx * (y - logMean)

                sumX.Add(x)
                sumY.Add(y)
                sumXY.Add(x * y)
                Dim yError = LogRoundoff(point.Concentration, y)
                logError += yError
                productLogError += Math.Abs(x) * yError
                AccumulateTimeUncertainty(point.TimeUncertainty, Math.Abs(y) + yError)
            End Sub

            Private Sub AccumulateTimeUncertainty(radius As Double, logMagnitude As Double)
                If radius = 0 Then Return
                If Not NonnegativeFinite(radius) Then
                    sumTimeRadius = Double.PositiveInfinity
                    Return
                End If

                ' The regression works in scaled time, so scale each radius by the same span.
                ' Allow for rounding in the division and product, even at subnormal magnitudes.
                Dim scaledRadius = InflateTimeBound(radius / timeScale)
                sumTimeRadius += scaledRadius
                sumTimeRadiusLogMagnitude += If(logMagnitude = 0, 0, InflateTimeBound(scaledRadius * logMagnitude))
            End Sub

            Private Shared Function InflateTimeBound(value As Double) As Double
                Return value * (1 + 4 * UnitRoundoff) + Double.Epsilon
            End Function

            Private Function TimeAwareSignBound(arithmeticBound As Double, q As Double) As Double
                If sumTimeRadius = 0 Then Return arithmeticBound
                If Double.IsInfinity(sumTimeRadius) OrElse Double.IsInfinity(sumTimeRadiusLogMagnitude) Then
                    Return Double.PositiveInfinity
                End If

                ' The time-origin perturbation cancels because the log terms are centered.
                ' With scaled radii rho_i, sum rho_i*|y_i - mean(y)| is bounded by the
                ' two rolling sums below. Include log error both in each term and in the mean.
                Dim meanMagnitude = (Math.Abs(sumY.Value) + 2 * logError +
                                     (16 * UnitRoundoff + 2 * q * q) * sumY.Magnitude) / sampleCount
                Dim timeBound = (sumTimeRadiusLogMagnitude + sumTimeRadius * meanMagnitude) *
                                (1 + 2 * q + 16 * UnitRoundoff)
                Return InflateTimeBound(arithmeticBound + timeBound)
            End Function

            Private Function LogRoundoff(concentration As Double, y As Double) As Double
                If y = 0 Then Return 0
                Dim low = Math.Min(concentration, lastConcentration)
                Dim difference = Math.Abs(concentration - lastConcentration)
                Dim magnitude = Math.Abs(y)
                ' LogDistance uses a difference of logs for wide ratios and log(1 + fraction)
                ' for intermediate ratios. Their rounding scales differ from the small-fraction series.
                If difference > low / 2 Then
                    magnitude += 2 * Math.Abs(lastLogConcentration)
                ElseIf difference / low > 0.0001 Then
                    magnitude += 1
                End If
                Return 8 * UnitRoundoff * magnitude
            End Function

            Public Function Score() As TerminalScore
                Dim result As New TerminalScore With {.Status = "terminal-numeric-limit"}
                If timeVariance <= 0 Then Return result
                If logVariance = 0 Then
                    result.Slope = 0
                    result.Status = "nondeclining-terminal"
                    Return result
                End If
                If logVariance < 0 Then Return result

                ' Independently evaluate sum(x*y) - mean(x)*sum(y) using compensated sums of
                ' the shifted data. A bound based on absolute term magnitudes accounts for
                ' products and rounding of the shifted times and different log branches.
                ' q^2 covers the sum of residuals (roundoff in summing the Neumaier corrections);
                ' the first-order allowance covers the remaining arithmetic. This is independent
                ' of the physical time units. Both estimates use O(1) updates per added point and
                ' O(1) state, including flat or ambiguous windows.
                Dim meanX = sumX.Value / sampleCount
                Dim centeredCovariance = sumXY.Value - meanX * sumY.Value
                Dim nRoundoff = sampleCount * UnitRoundoff
                Dim q = nRoundoff / (1 - nRoundoff)
                Dim errorBound = (16 * UnitRoundoff + 2 * q * q) * (sumXY.Magnitude + Math.Abs(meanX) * sumY.Magnitude) +
                                 2 * (productLogError + Math.Abs(meanX) * logError) + sampleCount * Double.Epsilon
                If Not (Math.Abs(centeredCovariance) > TimeAwareSignBound(errorBound, q)) Then
                    result.Status = UnresolvedDecline
                    Return result
                End If
                If centeredCovariance > 0 Then
                    result.Slope = FiniteValue((centeredCovariance / timeVariance) / timeScale)
                    result.Status = "nondeclining-terminal"
                    Return result
                End If

                ' Keep the original estimate for a well-resolved recurrence. For an ambiguous
                ' recurrence, use the independently qualified covariance in all fit calculations.
                Dim qualifiedCovariance = If(Math.Abs(covariance - centeredCovariance) <= errorBound AndAlso covariance < -errorBound,
                                             covariance, centeredCovariance)
                Dim scaledSlope = qualifiedCovariance / timeVariance
                result.Slope = FiniteValue(scaledSlope / timeScale)
                If Not result.Slope.HasValue OrElse Not (result.Slope.Value < 0) Then Return result

                Dim correlation = qualifiedCovariance / Math.Sqrt(timeVariance) / Math.Sqrt(logVariance)
                Dim rSquared = Math.Min(1, correlation * correlation)
                result.RSquared = FiniteValue(rSquared)
                result.Adjusted = FiniteValue(1 - (1 - rSquared) * (sampleCount - 1) / (sampleCount - 2))
                If Not result.Adjusted.HasValue Then Return result

                Dim centerRelativeLog = logMean - scaledSlope * timeMean
                Dim fittedRelativeLog = centerRelativeLog + result.Slope.Value * (lastTime - centerTime)
                result.Intercept = FiniteValue(lastLogConcentration + centerRelativeLog - result.Slope.Value * centerTime)
                Dim predicted = If(Math.Abs(fittedRelativeLog) < 700,
                                   lastConcentration * Math.Exp(fittedRelativeLog),
                                   Math.Exp(lastLogConcentration + fittedRelativeLog))
                If predicted > 0 Then result.FittedLast = FiniteValue(predicted)
                result.Status = "available"
                Return result
            End Function
        End Class

        Private Shared Function TerminalFit(points As IReadOnlyList(Of NcaPoint), lastIndex As Integer, peakTime As Double,
                                            options As NcaOptions, cancellation As CancellationToken) As NcaTerminal
            Dim candidates As New List(Of NcaTerminalCandidate)
            If lastIndex < 0 Then Return RefuseTerminal("no-quantifiable-sample", candidates)
            If options.TerminalRows IsNot Nothing Then
                Return ManualTerminalFit(points, lastIndex, peakTime, options, candidates, cancellation)
            End If

            Dim firstIndex = lastIndex
            While firstIndex >= 0 AndAlso TerminalEligible(points(firstIndex), peakTime, options)
                cancellation.ThrowIfCancellationRequested()
                firstIndex -= 1
            End While
            firstIndex += 1
            If lastIndex - firstIndex + 1 < MinimumTerminalPoints Then
                Return RefuseTerminal("too-few-terminal-points", candidates)
            End If

            Dim regression As New TerminalRegression(points(lastIndex), points(firstIndex).Time, points(lastIndex).Time)
            Dim winner As TerminalScore = Nothing, winnerStart = -1
            Dim bestAdjusted = Double.NegativeInfinity
            Dim declined = False
            Dim unresolved = False
            For i = lastIndex To firstIndex Step -1
                cancellation.ThrowIfCancellationRequested()
                regression.Add(points(i))
                Dim count = lastIndex - i + 1
                If count < MinimumTerminalPoints Then Continue For

                Dim score = regression.Score()
                candidates.Add(New NcaTerminalCandidate(points(i).Row, points(lastIndex).Row, count,
                                                        score.Status, score.Slope, score.Adjusted))
                If score.Status = "nondeclining-terminal" Then declined = True
                If score.Status = UnresolvedDecline Then unresolved = True
                If Not score.Adjusted.HasValue Then Continue For

                ' Windows grow in this loop, so the latest qualifying candidate resolves a tie.
                If score.Adjusted.Value >= bestAdjusted - AdjustedTieTolerance Then
                    winner = score
                    winnerStart = i
                    bestAdjusted = Math.Max(bestAdjusted, score.Adjusted.Value)
                End If
            Next

            If winner Is Nothing Then
                Return RefuseTerminal(If(unresolved, UnresolvedDecline, If(declined, "nondeclining-terminal", "terminal-numeric-limit")), candidates)
            End If
            Dim rows(lastIndex - winnerStart) As Integer
            For i = winnerStart To lastIndex
                rows(i - winnerStart) = points(i).Row
            Next
            Return QualifiedTerminal(rows, candidates, winner)
        End Function

        Private Shared Function ManualTerminalFit(points As IReadOnlyList(Of NcaPoint), lastIndex As Integer, peakTime As Double,
                                                  options As NcaOptions, candidates As List(Of NcaTerminalCandidate),
                                                  cancellation As CancellationToken) As NcaTerminal
            Dim requested = options.TerminalRows
            If requested.Length < MinimumTerminalPoints Then Return RefuseTerminal("too-few-manual-terminal-points", candidates)

            Dim byRow As New Dictionary(Of Integer, Integer)
            For i = 0 To lastIndex
                cancellation.ThrowIfCancellationRequested()
                byRow.Add(points(i).Row, i)
            Next
            Dim indices(requested.Length - 1) As Integer
            Dim previous = -1
            For i = 0 To requested.Length - 1
                cancellation.ThrowIfCancellationRequested()
                Dim index As Integer
                If Not byRow.TryGetValue(requested(i), index) Then Return RefuseTerminal("manual-terminal-row-unavailable", candidates)
                If index <= previous Then Return RefuseTerminal("manual-terminal-row-order", candidates)
                If Not TerminalEligible(points(index), peakTime, options) Then
                    Return RefuseTerminal("manual-terminal-row-ineligible", candidates)
                End If
                indices(i) = index
                previous = index
            Next

            For i = indices(0) To previous
                cancellation.ThrowIfCancellationRequested()
                If Not TerminalEligible(points(i), peakTime, options) Then Return RefuseTerminal("manual-terminal-gap", candidates)
            Next

            Dim regression As New TerminalRegression(points(lastIndex), points(indices(0)).Time, points(previous).Time)
            For i = indices.Length - 1 To 0 Step -1
                regression.Add(points(indices(i)))
            Next
            Dim score = regression.Score()
            candidates.Add(New NcaTerminalCandidate(requested(0), requested(requested.Length - 1), requested.Length,
                                                    score.Status, score.Slope, score.Adjusted))
            If score.Status <> "available" Then Return RefuseTerminal(score.Status, candidates)
            Return QualifiedTerminal(DirectCast(requested.Clone(), Integer()), candidates, score)
        End Function

        Private Shared Function TerminalEligible(point As NcaPoint, peakTime As Double, options As NcaOptions) As Boolean
            If Not point.Observed OrElse Not (point.Concentration > 0) Then Return False
            If options.Route = NcaRoute.Infusion AndAlso
               NcaTimeBoundary.Compare(point.Time, options.InfusionDuration.Value, point.TimeUncertainty,
                                       options.InfusionDurationUncertainty) <= 0 Then Return False
            Return If(options.Route = NcaRoute.Bolus, point.Time >= peakTime, point.Time > peakTime)
        End Function

        Private Shared Function RefuseTerminal(status As String, candidates As List(Of NcaTerminalCandidate)) As NcaTerminal
            Return New NcaTerminal(status, Array.Empty(Of Integer)(), candidates)
        End Function

        Private Shared Function QualifiedTerminal(rows As Integer(), candidates As List(Of NcaTerminalCandidate),
                                                   score As TerminalScore) As NcaTerminal
            Return New NcaTerminal("available", rows, candidates, score.Slope, score.Intercept, score.RSquared,
                                   score.Adjusted, score.FittedLast)
        End Function
    End Class
End Namespace
