Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports BESHStatNG.Core.AppInfrastructure

Namespace parametric
    ''' <summary>Bounded Games-Howell inference used by the one-way ANOVA owners.
    ''' The studentized-range law is reused from Core; no R code or runtime dependency.</summary>
    Public NotInheritable Class GamesHowellBounded
        Private Sub New()
        End Sub
        Public NotInheritable Class Pair
            Public I As Integer
            Public J As Integer
            Public Difference As Double
            Public StandardError As Double
            Public Q As Double
            Public DegreesOfFreedom As Double
            Public P As Double
            Public Lower As Double
            Public Upper As Double
        End Class
        Public NotInheritable Class Packet
            Public ReadOnly Pairs As New List(Of Pair)()
            Public Evaluations As Integer
            Public RemainingWork As Integer
        End Class
        Public NotInheritable Class Probability
            Public Value As Double
            Public LogValue As Double
            Public EstimatedRelativeError As Double
            Public Evaluations As Integer
            Public Available As Boolean
            Public Diagnostic As String
            Friend FailureReason As Nullable(Of GamesHowellUnavailableReason)
        End Class
        Private Shared Function Finite(x As Double) As Boolean
            Return Not Double.IsNaN(x) AndAlso Not Double.IsInfinity(x)
        End Function
        Private Shared Sub AddCompensated(value As Double, ByRef sum As Double, ByRef compensation As Double)
            Dim total As Double = sum + value
            compensation += If(Math.Abs(sum) >= Math.Abs(value), (sum - total) + value, (value - total) + sum)
            sum = total
        End Sub
        Private Shared Sub Cancel()
            If CoreServices.Regression.IsCancellationRequested() Then Throw New OperationCanceledException("Games-Howell calculation interrupted.")
        End Sub
        ''' <summary>Direct positive survival law; errors are engineering estimates,
        ''' not interval enclosures. Work exhausted returns unavailable, never fake zero.</summary>
        Public Shared Function Survival(q As Double, groups As Integer, df As Double, ByRef remainingWork As Integer) As Probability
            Return Tail(q, groups, df, True, remainingWork)
        End Function
        Private Shared Function Tail(q As Double, groups As Integer, df As Double, upperTail As Boolean, ByRef remainingWork As Integer, Optional workspace As Global.BESHStatNG.Core.distributions.StudentizedRangeIntegration.GamesHowellWorkspace = Nothing) As Probability
            Cancel()
            If Not Finite(q) OrElse q < 0.0R OrElse groups < 2 OrElse groups > 32 OrElse
               Not Finite(df) OrElse df < 1.0R OrElse df > 10000.0R OrElse remainingWork < 32 Then
                Return New Probability With {.Value = Double.NaN, .LogValue = Double.NaN, .Diagnostic = "Outside bounded finite studentized-range domain/work."}
            End If
            If q = 0.0R Then Return New Probability With {.Value = If(upperTail, 1.0R, 0.0R), .LogValue = If(upperTail, 0.0R, Double.NegativeInfinity), .Available = True, .Diagnostic = "Exact endpoint."}
            If groups = 2 AndAlso df <= 120.0R Then
                Dim value As Double, logValue As Double
                If upperTail Then
                    value = 2.0R * Global.BESHStatNG.Core.distributions.T_RT(q / Math.Sqrt(2.0R), df)
                    logValue = If(value > 0.0R, Math.Log(value), Double.NaN)
                ElseIf q < 0.000001R Then
                    ' Integral of the even Student-t density around zero; the omitted
                    ' relative term is O(q^4), below1e-24 on this branch.
                    logValue = Math.Log(q) + 0.5R * Math.Log(2.0R) + Math.Log(Global.BESHStatNG.Core.distributions.T_PDF(0.0R, df)) +
                        Math.Log(1.0R - (df + 1.0R) * q * q / (12.0R * df))
                    value = Math.Exp(logValue)
                Else
                    Dim z As Double = q * q / (q * q + 2.0R * df)
                    value = If(Finite(z) AndAlso z < 1.0R, Global.BESHStatNG.Core.distributions.RegularizedIncompleteBeta(z, 0.5R, df / 2.0R),
                        1.0R - 2.0R * Global.BESHStatNG.Core.distributions.T_RT(q / Math.Sqrt(2.0R), df))
                    logValue = If(value > 0.0R, Math.Log(value), Double.NaN)
                End If
                remainingWork -= 1
                Return New Probability With {.Value = value, .LogValue = logValue,
                    .Available = Finite(value) AndAlso value > 0.0R AndAlso value <= 1.0R,
                    .EstimatedRelativeError = 0.000000000001R, .Evaluations = 1,
                    .Diagnostic = "Exact k=2 Student-t law; direct positive small CDF or SF. Zero without log-tail certificate is unavailable."}
            End If
            Dim startWork = remainingWork
            Dim result As Global.BESHStatNG.Core.distributions.StudentizedRangeIntegration.Result =
                Global.BESHStatNG.Core.distributions.StudentizedRangeIntegration.EvaluateGamesHowellProbability(q, df, groups, upperTail, remainingWork, workspace)
            Return New Probability With {.Value = result.Value, .LogValue = result.LogProbability,
                .EstimatedRelativeError = result.EstimatedRelativeError, .Evaluations = result.Evaluations,
                .Available = result.Converged,
                .FailureReason = If(result.Converged, CType(Nothing, Nullable(Of GamesHowellUnavailableReason)),
                    If(result.Evaluations >= Math.Min(500000, startWork),
                       If(remainingWork < 32, GamesHowellUnavailableReason.FamilyWorkLimit, GamesHowellUnavailableReason.ProbabilityWorkLimit),
                       GamesHowellUnavailableReason.NumericalAccuracy)),
                .Diagnostic = If(result.Converged,
                "Positive defining-law quadrature; relative engineering estimate <=1e-7, not rigorous enclosure.",
                "Unavailable within per-call/request work or numerical accuracy contract.")}
        End Function
        Public Shared Function Critical(alpha As Double, groups As Integer, df As Double, ByRef remainingWork As Integer) As Probability
            Return CriticalCore(alpha, groups, df, remainingWork, New Global.BESHStatNG.Core.distributions.StudentizedRangeIntegration.GamesHowellWorkspace())
        End Function
        Private Shared Function CriticalCore(alpha As Double, groups As Integer, df As Double, ByRef remainingWork As Integer, workspace As Global.BESHStatNG.Core.distributions.StudentizedRangeIntegration.GamesHowellWorkspace) As Probability
            If Not Finite(alpha) OrElse alpha <= 0.0R OrElse alpha >= 1.0R Then Return New Probability With {.Value = Double.NaN, .Diagnostic = "Invalid alpha."}
            Dim startWork As Integer = remainingWork, upperTail As Boolean = alpha <= 0.5R
            Dim target As Double = If(upperTail, alpha, 1.0R - alpha), logTarget As Double = Math.Log(target)
            Dim seed As Double = Global.BESHStatNG.Core.distributions.QTRNG0(1.0R - alpha, df, groups)
            If Not Finite(seed) OrElse seed <= 0.0R Then seed = 2.0R
            Dim lo As Double = 0.0R, hi As Double = seed, flo As Double = Double.PositiveInfinity, fhi As Double
            Dim value As Probability = Nothing
            For iteration As Integer = 0 To 63
                value = Tail(hi, groups, df, upperTail, remainingWork, workspace)
                If Not value.Available OrElse Not Finite(value.LogValue) Then Return New Probability With {.Value = Double.NaN, .Evaluations = startWork - remainingWork, .Diagnostic = "Quantile bracket unavailable.", .FailureReason = value.FailureReason}
                fhi = If(upperTail, value.LogValue - logTarget, logTarget - value.LogValue)
                If fhi < -0.0000002R Then Exit For
                lo = hi : flo = fhi : hi *= 2.0R
                If Not Finite(hi) OrElse iteration = 63 Then Return New Probability With {.Value = Double.NaN, .Diagnostic = "Quantile outside finite bracket."}
            Next
            For iteration As Integer = 0 To 79
                Dim trial As Double = If(lo > 0.0R AndAlso Finite(flo), (lo * fhi - hi * flo) / (fhi - flo), hi * 0.5R)
                If Not Finite(trial) OrElse trial <= lo OrElse trial >= hi OrElse iteration Mod 6 = 5 Then trial = lo + 0.5R * (hi - lo)
                value = Tail(trial, groups, df, upperTail, remainingWork, workspace)
                If Not value.Available OrElse Not Finite(value.LogValue) Then Return New Probability With {.Value = Double.NaN, .Evaluations = startWork - remainingWork, .Diagnostic = "Quantile probability unavailable.", .FailureReason = value.FailureReason}
                Dim f As Double = If(upperTail, value.LogValue - logTarget, logTarget - value.LogValue)
                If Math.Abs(f) <= 0.0000005R Then
                    Dim left As Probability = Tail(trial * (1.0R - 0.000002R), groups, df, upperTail, remainingWork, workspace)
                    Dim right As Probability = Tail(trial * (1.0R + 0.000002R), groups, df, upperTail, remainingWork, workspace)
                    If left.Available AndAlso right.Available AndAlso Finite(left.LogValue) AndAlso Finite(right.LogValue) Then
                        Dim fl As Double = If(upperTail, left.LogValue - logTarget, logTarget - left.LogValue)
                        Dim fr As Double = If(upperTail, right.LogValue - logTarget, logTarget - right.LogValue)
                        If fl > 1.01R * left.EstimatedRelativeError AndAlso fr < -1.01R * right.EstimatedRelativeError Then
                            Return New Probability With {.Value = trial, .Available = True, .Evaluations = startWork - remainingWork,
                                .EstimatedRelativeError = 0.000002R, .Diagnostic = "Smaller-tail log residual <=5e-7 and relative q bracket +/-2e-6 independently verified; engineering estimates, not interval certificate."}
                        End If
                    End If
                    Return New Probability With {.Value = Double.NaN, .Evaluations = startWork - remainingWork, .Diagnostic = "Quantile relative bracket could not be numerically verified.", .FailureReason = If(Not left.Available, left.FailureReason, right.FailureReason)}
                End If
                If f > 0.0R Then lo = trial : flo = f Else hi = trial : fhi = f
            Next
            Return New Probability With {.Value = Double.NaN, .Evaluations = startWork - remainingWork, .Diagnostic = "Quantile iteration cap."}
        End Function
        ''' <summary>Default complete-family allowance: the original 8m floor,
        ''' 1m checked units per comparison, capped at 32m. This is a family
        ''' allowance, not a per-pair cap or a relaxed numerical tolerance.</summary>
        Public Shared Function Compute(input As Double()(), alpha As Double) As Packet
            Dim count = If(input Is Nothing, 0, input.Length)
            Dim work = 8000000
            If count >= 2 AndAlso count <= 32 Then work = Math.Min(32000000, Math.Max(work, (count * (count - 1) \ 2) * 1000000))
            Dim optimized As Boolean = False
            If count >= 4 AndAlso count <= 32 Then
                Dim disabled As Boolean
                AppContext.TryGetSwitch("BESHStatNG.DisableGamesHowellOptimizations", disabled)
                optimized = Not disabled
            End If
            Return ComputeCore(input, alpha, work, 32000000, optimized)
        End Function

        ''' <summary>Preserves the original explicit caller-budget signature and
        ''' admission. A warmed/default route cannot override a forced budget.</summary>
        Public Shared Function Compute(input As Double()(), alpha As Double, Optional maximumWork As Integer = 8000000) As Packet
            Return ComputeCore(input, alpha, maximumWork, 8000000)
        End Function

        Private Shared Function ComputeCore(input As Double()(), alpha As Double, maximumWork As Integer, maximumAllowedWork As Integer,
                                           Optional optimizedIntegration As Boolean = False) As Packet
            If input Is Nothing OrElse input.Length < 2 OrElse input.Length > 32 OrElse
               Not Finite(alpha) OrElse alpha <= 0.0R OrElse alpha >= 1.0R OrElse maximumWork < 32 OrElse maximumWork > maximumAllowedWork Then
                Throw New ArgumentException("Games-Howell request outside the bounded candidate domain.")
            End If
            Dim k As Integer = input.Length, data(k - 1)() As Double, total As Integer = 0, largest As Double = 0.0R
            For g As Integer = 0 To k - 1
                If input(g) Is Nothing OrElse input(g).Length < 2 OrElse input(g).Length > 10001 Then Throw New ArgumentException("Every Games-Howell group requires2..10001finite observations.")
                data(g) = DirectCast(input(g).Clone(), Double()) : total += data(g).Length
                If total > 100000 Then Throw New ArgumentException("Games-Howell total observation budget exceeded.")
                For Each x As Double In data(g)
                    If Not Finite(x) Then Throw New ArgumentException("Games-Howell requires complete finite group observations.")
                    largest = Math.Max(largest, Math.Abs(x))
                Next
            Next
            If largest = 0.0R Then Throw New GamesHowellUnavailableException(GamesHowellUnavailableReason.DegenerateVariance, "Games-Howell inference unavailable: all variances are zero.")
            Dim exponent As Double = Math.Floor(Math.Log(largest) / Math.Log(2.0R))
            exponent = Math.Max(-1074.0R, Math.Min(1023.0R, exponent))
            Dim scale As Double = Math.Pow(2.0R, exponent), anchor As Double = data(0)(0) / scale
            Dim means(k - 1), vars(k - 1) As Double
            For g As Integer = 0 To k - 1
                Cancel()
                Dim sum As Double = 0.0R, comp As Double = 0.0R
                For Each x As Double In data(g)
                    AddCompensated(x / scale - anchor, sum, comp)
                Next
                means(g) = (sum + comp) / data(g).Length : sum = 0.0R : comp = 0.0R
                Dim varying As Boolean = False
                For Each x As Double In data(g)
                    varying = varying OrElse x <> data(g)(0)
                    Dim delta As Double = (x / scale - anchor) - means(g)
                    AddCompensated(delta * delta, sum, comp)
                Next
                vars(g) = (sum + comp) / (data(g).Length - 1)
                If Not Finite(vars(g)) OrElse vars(g) < 0.0R OrElse (varying AndAlso vars(g) = 0.0R) Then Throw New GamesHowellUnavailableException(GamesHowellUnavailableReason.NonrepresentableResult, "Games-Howell variance unavailable at the requested numerical scale.")
            Next
            Dim remaining As Integer = maximumWork, packet As New Packet()
            Dim workspace As New Global.BESHStatNG.Core.distributions.StudentizedRangeIntegration.GamesHowellWorkspace(optimizedIntegration)
            Dim criticals As New Dictionary(Of Long, Double)()
            Dim tails As New Dictionary(Of Tuple(Of Long, Long), Double)()
            Dim referenceWorkspace As Global.BESHStatNG.Core.distributions.StudentizedRangeIntegration.GamesHowellWorkspace = Nothing
            Dim referenceCriticals As HashSet(Of Long) = Nothing
            Dim referenceTails As HashSet(Of Tuple(Of Long, Long)) = Nothing
            For i As Integer = 0 To k - 2
                For j As Integer = i + 1 To k - 1
                    Cancel()
                    Dim ai As Double = vars(i) / data(i).Length, aj As Double = vars(j) / data(j).Length
                    Dim a As Double = ai + aj
                    If a <= 0.0R Then Throw New GamesHowellUnavailableException(GamesHowellUnavailableReason.DegenerateVariance, "Games-Howell pair inference unavailable: both group variances are zero.", maximumWork - remaining, maximumWork, i, j)
                    Dim ti As Double = ai / a, tj As Double = aj / a
                    Dim df As Double = 1.0R / (ti * ti / (data(i).Length - 1) + tj * tj / (data(j).Length - 1))
                    Dim diff As Double = (means(i) - means(j)) * scale, se As Double = Math.Sqrt(a) * scale
                    Dim q As Double = Math.Sqrt(2.0R) * Math.Abs(means(i) - means(j)) / Math.Sqrt(a)
                    If Not Finite(diff) OrElse Not Finite(se) OrElse se <= 0.0R OrElse Not Finite(q) Then Throw New GamesHowellUnavailableException(GamesHowellUnavailableReason.NonrepresentableResult, "Games-Howell difference/SE/statistic not representable.", maximumWork - remaining, maximumWork, i, j)
                    If Not Finite(df) OrElse df < 1.0R OrElse df > 10000.0R Then Throw New GamesHowellUnavailableException(GamesHowellUnavailableReason.UnsupportedDegreesOfFreedom, "Games-Howell tail unavailable: Outside bounded finite studentized-range domain/work.", maximumWork - remaining, maximumWork, i, j)
                    Dim key As Long = BitConverter.DoubleToInt64Bits(df), qkey = Tuple.Create(BitConverter.DoubleToInt64Bits(q), key)
                    Dim p As Double, crit As Double
                    If Not tails.TryGetValue(qkey, p) Then
                        Dim result As Probability = Tail(q, k, df, True, remaining, workspace)
                        If Not result.Available Then Throw Unavailable("Games-Howell tail unavailable: " & result.Diagnostic, maximumWork, remaining, result, i, j)
                        p = result.Value : tails.Add(qkey, p)
                    End If
                    If Not criticals.TryGetValue(key, crit) Then
                        Dim result As Probability = CriticalCore(alpha, k, df, remaining, workspace)
                        If Not result.Available Then Throw Unavailable("Games-Howell confidence interval unavailable: " & result.Diagnostic, maximumWork, remaining, result, i, j)
                        crit = result.Value : criticals.Add(key, crit)
                    End If
                    ' Both numerical routes retain the original decision rule. If a
                    ' declared error/bracket could affect its boundary, resolve this
                    ' exact q/df with the original algorithm under the SAME family work.
                    If optimizedIntegration AndAlso
                       (Math.Abs(p - alpha) <= 0.0000008R * Math.Min(alpha, 1.0R - alpha) OrElse
                        Math.Abs(q - crit) <= 0.000008R * Math.Max(q, crit)) Then
                        If referenceWorkspace Is Nothing Then
                            referenceWorkspace = New Global.BESHStatNG.Core.distributions.StudentizedRangeIntegration.GamesHowellWorkspace()
                            referenceCriticals = New HashSet(Of Long)() : referenceTails = New HashSet(Of Tuple(Of Long, Long))()
                        End If
                        If Not referenceTails.Contains(qkey) Then
                            Dim result = Tail(q, k, df, True, remaining, referenceWorkspace)
                            If Not result.Available Then Throw Unavailable("Games-Howell tail unavailable: " & result.Diagnostic, maximumWork, remaining, result, i, j)
                            p = result.Value : tails(qkey) = p : referenceTails.Add(qkey)
                        End If
                        If Not referenceCriticals.Contains(key) Then
                            Dim result = CriticalCore(alpha, k, df, remaining, referenceWorkspace)
                            If Not result.Available Then Throw Unavailable("Games-Howell confidence interval unavailable: " & result.Diagnostic, maximumWork, remaining, result, i, j)
                            crit = result.Value : criticals(key) = crit : referenceCriticals.Add(key)
                            ReplaceCritical(packet, key, crit, maximumWork, remaining)
                        End If
                        For Each previous In packet.Pairs
                            If BitConverter.DoubleToInt64Bits(previous.DegreesOfFreedom) = key AndAlso
                               BitConverter.DoubleToInt64Bits(previous.Q) = qkey.Item1 Then previous.P = p
                        Next
                    End If
                    Dim margin As Double = crit * (se / Math.Sqrt(2.0R)), lower As Double = diff - margin, upper As Double = diff + margin
                    If optimizedIntegration AndAlso
                       (Not Finite(lower) OrElse Not Finite(upper) OrElse
                        Double.MaxValue - Math.Max(Math.Abs(lower), Math.Abs(upper)) <= Math.Abs(margin) * 0.000008R) AndAlso
                       (referenceCriticals Is Nothing OrElse Not referenceCriticals.Contains(key)) Then
                        If referenceWorkspace Is Nothing Then
                            referenceWorkspace = New Global.BESHStatNG.Core.distributions.StudentizedRangeIntegration.GamesHowellWorkspace()
                            referenceCriticals = New HashSet(Of Long)() : referenceTails = New HashSet(Of Tuple(Of Long, Long))()
                        End If
                        Dim result = CriticalCore(alpha, k, df, remaining, referenceWorkspace)
                        If Not result.Available Then Throw Unavailable("Games-Howell confidence interval unavailable: " & result.Diagnostic, maximumWork, remaining, result, i, j)
                        crit = result.Value : criticals(key) = crit : referenceCriticals.Add(key)
                        ReplaceCritical(packet, key, crit, maximumWork, remaining)
                        margin = crit * (se / Math.Sqrt(2.0R)) : lower = diff - margin : upper = diff + margin
                    End If
                    If Not Finite(lower) OrElse Not Finite(upper) Then Throw New GamesHowellUnavailableException(GamesHowellUnavailableReason.NonrepresentableResult, "Games-Howell interval endpoints not representable.", maximumWork - remaining, maximumWork, i, j)
                    packet.Pairs.Add(New Pair With {.I = i, .J = j, .Difference = diff, .StandardError = se, .Q = q,
                        .DegreesOfFreedom = df, .P = p, .Lower = lower, .Upper = upper})
                Next
            Next
            packet.Evaluations = maximumWork - remaining : packet.RemainingWork = remaining
            Return packet
        End Function

        Private Shared Sub ReplaceCritical(packet As Packet, dfBits As Long, critical As Double, limit As Integer, remaining As Integer)
            ' The family is unpublished. Keep every reused exact-df calibration
            ' consistent if a later boundary comparison selects the original route.
            For Each pair In packet.Pairs
                If BitConverter.DoubleToInt64Bits(pair.DegreesOfFreedom) <> dfBits Then Continue For
                Dim margin As Double = critical * (pair.StandardError / Math.Sqrt(2.0R))
                Dim lower As Double = pair.Difference - margin, upper As Double = pair.Difference + margin
                If Not Finite(lower) OrElse Not Finite(upper) Then Throw New GamesHowellUnavailableException(GamesHowellUnavailableReason.NonrepresentableResult,
                    "Games-Howell interval endpoints not representable.", limit - remaining, limit, pair.I, pair.J)
                pair.Lower = lower : pair.Upper = upper
            Next
        End Sub

        Private Shared Function Unavailable(message As String, limit As Integer, remaining As Integer,
                                            probability As Probability, i As Integer, j As Integer) As GamesHowellUnavailableException
            Dim reason = probability.FailureReason.GetValueOrDefault(GamesHowellUnavailableReason.NumericalAccuracy)
            If remaining < 32 Then
                reason = GamesHowellUnavailableReason.FamilyWorkLimit
            End If
            Return New GamesHowellUnavailableException(reason, message, limit - remaining, limit, i, j)
        End Function
    End Class
End Namespace
