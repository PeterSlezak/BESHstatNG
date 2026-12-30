Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading

Namespace parametric
    ''' <summary>Explicit admitted-group identity; labels never select a control.</summary>
    Public NotInheritable Class DunnettGroup
        Public Sub New(id As String, label As String, count As Integer, mean As Double, withinSse As Double)
            Me.New(id, label, count, OneWayGroupMoments.FromSuppliedMean(mean, count, withinSse))
        End Sub
        Private ReadOnly moments As OneWayGroupMoments

        Friend Sub New(id As String, label As String, count As Integer, summary As OneWayGroupMoments)
            Me.Id = id : Me.Label = label : Me.Count = count : Me.Mean = summary.Mean : Me.WithinSse = summary.WithinSse
            moments = summary
        End Sub

        Friend Function MeanDifference(other As DunnettGroup, Optional ByRef ordering As Integer = 0) As Double
            Return moments.Difference(other.moments, ordering)
        End Function

        Public ReadOnly Property Id As String
        Public ReadOnly Property Label As String
        Public ReadOnly Property Count As Integer
        Public ReadOnly Property Mean As Double
        Public ReadOnly Property WithinSse As Double
    End Class

    Public NotInheritable Class DunnettProbability
        Friend Sub New(value As Double, errorBound As Double, available As Boolean, diagnostic As String, evaluations As Integer)
            Me.Value = value : Me.ErrorBound = errorBound : Me.Available = available
            Me.Diagnostic = diagnostic : Me.Evaluations = evaluations
        End Sub
        Public ReadOnly Property Value As Double
        ''' <summary>Estimated quadrature error plus explicit omitted-mass allowance; not a formal interval proof.</summary>
        Public ReadOnly Property ErrorBound As Double
        Public ReadOnly Property Available As Boolean
        Public ReadOnly Property Diagnostic As String
        Public ReadOnly Property Evaluations As Integer
    End Class

    Public NotInheritable Class DunnettComparison
        Friend Sub New(group As DunnettGroup, difference As Double, se As Double, statistic As Double,
                       probability As DunnettProbability, critical As Double, criticalLower As Double, criticalUpper As Double, alpha As Double)
            Me.Group = group : Me.Difference = difference : Me.StandardError = se : Me.Statistic = statistic
            Me.AdjustedProbability = probability : Me.Lower = difference - critical * se : Me.Upper = difference + critical * se
            Me.Reject = Math.Abs(statistic) > critical
            BoundaryUnresolved = (Math.Abs(statistic) >= criticalLower AndAlso Math.Abs(statistic) <= criticalUpper) OrElse
                Math.Abs(probability.Value - alpha) <= probability.ErrorBound OrElse (probability.Value < alpha) <> Reject OrElse
                ((Lower > 0 OrElse Upper < 0) <> Reject)
        End Sub
        Public ReadOnly Property Group As DunnettGroup
        Public ReadOnly Property Difference As Double
        Public ReadOnly Property StandardError As Double
        Public ReadOnly Property Statistic As Double
        Public ReadOnly Property AdjustedProbability As DunnettProbability
        Public ReadOnly Property Lower As Double
        Public ReadOnly Property Upper As Double
        ''' <summary>Authoritative unrounded strict |t| > stored critical decision; exact equality does not reject.</summary>
        Public ReadOnly Property Reject As Boolean
        Public ReadOnly Property BoundaryUnresolved As Boolean
        Public ReadOnly Property Diagnostic As String
            Get
                Return If(BoundaryUnresolved, "Numerical boundary/endpoint rounding unresolved; strict |t| > stored critical is authoritative.", "")
            End Get
        End Property
    End Class

    Public NotInheritable Class DunnettResult
        Private ReadOnly rows As DunnettComparison()
        Friend Sub New(groups As DunnettGroup(), control As DunnettGroup, alpha As Double, df As Double, mse As Double,
                       critical As Double, criticalLower As Double, criticalUpper As Double,
                       comparisons As DunnettComparison(), diagnostic As String)
            Me.Groups = Array.AsReadOnly(CType(groups.Clone(), DunnettGroup()))
            Me.Control = control : Me.Alpha = alpha : Me.DegreesOfFreedom = df : Me.MeanSquareError = mse
            Me.Critical = critical : Me.CriticalLower = criticalLower : Me.CriticalUpper = criticalUpper
            rows = CType(comparisons.Clone(), DunnettComparison()) : Me.Diagnostic = diagnostic
        End Sub
        Public ReadOnly Property Available As Boolean
            Get
                Return rows.Length > 0 AndAlso String.IsNullOrEmpty(Diagnostic)
            End Get
        End Property
        Public ReadOnly Property Groups As IReadOnlyList(Of DunnettGroup)
        Public ReadOnly Property Control As DunnettGroup
        Public ReadOnly Property Alpha As Double
        Public ReadOnly Property DegreesOfFreedom As Double
        Public ReadOnly Property MeanSquareError As Double
        Public ReadOnly Property Critical As Double
        Public ReadOnly Property CriticalLower As Double
        Public ReadOnly Property CriticalUpper As Double
        Public ReadOnly Property Diagnostic As String
        Public ReadOnly Property Method As String = "Dunnett two-sided single-step"
        Public ReadOnly Property Comparisons As DunnettComparison()
            Get
                Return CType(rows.Clone(), DunnettComparison())
            End Get
        End Property
        ''' <summary>Unit-diagonal multivariate-t scale, including df 1 and 2 where covariance is undefined.</summary>
        Public ReadOnly Property Correlation As Double(,)
            Get
                Dim result(rows.Length - 1, rows.Length - 1) As Double
                For i = 0 To rows.Length - 1
                    For j = 0 To rows.Length - 1
                        result(i, j) = If(i = j, 1.0, (1.0 / Control.Count) /
                            (Math.Sqrt(1.0 / rows(i).Group.Count + 1.0 / Control.Count) * Math.Sqrt(1.0 / rows(j).Group.Count + 1.0 / Control.Count)))
                    Next
                Next
                Return result
            End Get
        End Property
    End Class

    ''' <summary>Bounded deterministic common-control finite-df inference. No legacy distribution or ANOVA path is changed.</summary>
    Public NotInheritable Class Dunnett
        Private Sub New()
        End Sub
        Public Shared Function Finite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function
        Public Shared Function Summarize(id As String, label As String, values As Double()) As DunnettGroup
            Dim summary = OneWayGroupMoments.Summarize(values)
            Return New DunnettGroup(id, label, values.Length, summary)
        End Function

        ''' <summary>Summary contract: n>=1, finite mean, SSE>=0 (singleton SSE=0), nu=sum(n-1).
        ''' Optional host MSE must agree with admitted SSE/nu within an explicit floating point
        ''' accumulation bound; the exact supplied ANOVA MSE is then reused. Material disagreement is unavailable.</summary>
        Public Shared Function Analyze(groups As IEnumerable(Of DunnettGroup), controlId As String, Optional alpha As Double = 0.05,
                                       Optional cancellation As CancellationToken = Nothing, Optional maximumEvaluations As Integer = 64000000,
                                       Optional admittedAnovaMse As Double? = Nothing) As DunnettResult
            cancellation.ThrowIfCancellationRequested()
            Dim all = If(groups, Enumerable.Empty(Of DunnettGroup)()).ToArray()
            Dim control As DunnettGroup = Nothing, df As Double = 0, mse As Double = Double.NaN
            control = all.FirstOrDefault(Function(g) g IsNot Nothing AndAlso String.Equals(g.Id, controlId, StringComparison.Ordinal))
            Dim unavailable As Func(Of String, DunnettResult) = Function(reason) New DunnettResult(all, control, alpha, df, mse, Double.NaN, Double.NaN, Double.NaN, {}, reason)
            If all.Length < 2 OrElse all.Length > 21 OrElse all.Any(Function(g) g Is Nothing) Then Return unavailable("DUNNETT_GROUPS: require 2..21 admitted groups.")
            If Not Finite(alpha) OrElse alpha < 0.000001 OrElse alpha > 0.5 Then Return unavailable("DUNNETT_ALPHA: supported alpha is 0.000001..0.5.")
            Dim ids As New HashSet(Of String)(StringComparer.Ordinal)
            For Each g In all
                If String.IsNullOrEmpty(g.Id) OrElse Not ids.Add(g.Id) Then Return unavailable("DUNNETT_ID: group identities must be nonempty and unique.")
                If g.Count < 1 OrElse Not Finite(g.Mean) OrElse Not Finite(g.WithinSse) OrElse g.WithinSse < 0 OrElse
                    (g.Count = 1 AndAlso g.WithinSse <> 0) Then Return unavailable("DUNNETT_SUMMARY: invalid count, mean or within-group SSE.")
                If String.Equals(g.Id, controlId, StringComparison.Ordinal) Then control = g
                df += CDbl(g.Count) - 1
            Next
            If control Is Nothing Then Return unavailable("DUNNETT_CONTROL: explicitly select exactly one admitted control identity.")
            If df <= 0 OrElse df > 1000000 Then Return unavailable("DUNNETT_DF: supported pooled residual df is 1..1000000.")
            Dim sse = OneWayGroupMoments.WithinSum(all.Select(Function(g) g.WithinSse))
            ' Standalone Dunnett only requires the pooled mean square to fit.
            mse = If(Finite(sse), sse / df, all.Sum(Function(g) g.WithinSse / df))
            If Not Finite(mse) OrElse mse <= 0 Then Return unavailable("DUNNETT_VARIANCE: positive finite pooled residual variance is required.")
            If admittedAnovaMse.HasValue Then
                Dim supplied = admittedAnovaMse.Value
                Dim bound = 64 * 2.2204460492503131E-16 * all.Sum(Function(g) CDbl(g.Count)) * Math.Max(mse, Math.Abs(supplied))
                If Not Finite(supplied) OrElse supplied <= 0 OrElse Math.Abs(supplied - mse) > bound Then Return unavailable("DUNNETT_POOLED_DISAGREEMENT: admitted ANOVA MSE differs from within-group SSE/df.")
                mse = supplied
            End If
            Dim treatments = all.Where(Function(g) g IsNot control).ToArray()
            Dim counts = treatments.Select(Function(g) g.Count).ToArray()
            Dim evaluator As New DunnettIntegrator(counts, control.Count, df, cancellation, maximumEvaluations)
            Dim lo = Global.BESHStatNG.Core.distributions.T_Inv_2T(alpha, df), hi = Global.BESHStatNG.Core.distributions.T_Inv_2T(alpha / treatments.Length, df)
            Dim critical = lo
            Dim calibrationKey As String = Nothing, saved As McpCalibrationCertificate = Nothing
            'Nondefault budgets retain the original independent solve, even after warming.
            If treatments.Length > 1 AndAlso maximumEvaluations = 64000000 AndAlso McpCalibrationCache.Enabled Then
                calibrationKey = McpCalibrationCache.Key("Dunnett:two-sided:GK15-v1", counts, control.Count, df, alpha)
            End If
            Dim reused = calibrationKey IsNot Nothing AndAlso McpCalibrationCache.TryGet(calibrationKey, saved)
            If reused Then lo = saved.Lower : hi = saved.Upper : critical = saved.Critical
            Try
                If treatments.Length > 1 AndAlso Not reused Then
                    For iteration = 0 To 63
                        critical = lo + (hi - lo) / 2
                        Dim p = evaluator.Tail(critical)
                        If Not p.Available Then Return unavailable(p.Diagnostic)
                        If p.Value - p.ErrorBound > alpha Then
                            lo = critical
                        ElseIf p.Value + p.ErrorBound < alpha Then
                            hi = critical
                        Else
                            'Retain the enclosing root bracket when probability accuracy limits refinement.
                            Exit For
                        End If
                        If hi - lo <= 2.0E-8 * Math.Max(1, critical) Then Exit For
                    Next
                    critical = lo + (hi - lo) / 2
                    If hi - lo > 2.0E-6 * Math.Max(1, critical) Then Return unavailable("DUNNETT_CRITICAL: numerical accuracy cannot resolve a sufficiently narrow critical bracket.")
                End If
                Dim rows As New List(Of DunnettComparison), cache As New Dictionary(Of Double, DunnettProbability)
                For Each g In treatments
                    cancellation.ThrowIfCancellationRequested()
                    Dim difference = g.MeanDifference(control)
                    Dim se = Math.Sqrt(mse) * Math.Sqrt(1.0 / g.Count + 1.0 / control.Count)
                    Dim statistic = difference / se
                    If Not Finite(difference) OrElse Not Finite(se) OrElse se <= 0 OrElse Not Finite(statistic) Then Return unavailable("DUNNETT_CONTRAST: nonrepresentable difference, SE or t.")
                    Dim key = Math.Abs(statistic), p As DunnettProbability = Nothing
                    If Not cache.TryGetValue(key, p) Then
                        p = evaluator.Tail(key) : cache.Add(key, p)
                    End If
                    If Not p.Available Then Return unavailable(p.Diagnostic)
                    Dim row As New DunnettComparison(g, difference, se, statistic, p, critical, lo, hi, alpha)
                    If Not Finite(row.Lower) OrElse Not Finite(row.Upper) Then Return unavailable("DUNNETT_INTERVAL: simultaneous endpoints are not representable.")
                    rows.Add(row)
                Next
                cancellation.ThrowIfCancellationRequested()
                If calibrationKey IsNot Nothing AndAlso Not reused Then
                    McpCalibrationCache.Publish(calibrationKey, New McpCalibrationCertificate(lo, hi, critical))
                End If
                Return New DunnettResult(all, control, alpha, df, mse, critical, lo, hi, rows.ToArray(), "")
            Catch ex As DunnettWorkLimit
                Return unavailable("DUNNETT_WORK_LIMIT: deterministic quadrature did not resolve the whole family within its work budget.")
            End Try
        End Function

        Public Shared Function Tail(q As Double, treatmentCounts As Integer(), controlCount As Integer, df As Double,
                                    Optional cancellation As CancellationToken = Nothing, Optional maximumEvaluations As Integer = 8000000) As DunnettProbability
            cancellation.ThrowIfCancellationRequested()
            Try
                Return New DunnettIntegrator(treatmentCounts, controlCount, df, cancellation, maximumEvaluations).Tail(q)
            Catch ex As DunnettWorkLimit
                Return New DunnettProbability(Double.NaN, Double.NaN, False, "DUNNETT_WORK_LIMIT", maximumEvaluations)
            End Try
        End Function
    End Class

    Friend NotInheritable Class DunnettWorkLimit
        Inherits Exception
    End Class

    ''' <summary>Nested Gauss-Kronrod quadrature in z and standardized log radius.
    ''' The normal truncation is |z|<=12. Log-radius endpoints have chi-square
    ''' Chernoff bounds exp(-85) each. Direct conditional union recurrence preserves
    ''' tiny tails without subtracting a final CDF. All work/cancellation is per call.</summary>
    Friend NotInheritable Class DunnettIntegrator
        Private ReadOnly lambda As Double(), a As Double(), df As Double, token As CancellationToken, budget As Integer
        Private evaluations As Integer
        Private ReadOnly normal As McpNormalProbability
        Private ReadOnly valid As Boolean
        Private Shared ReadOnly nodes As Double() = {0.9914553711208126, 0.9491079123427585, 0.8648644233597691, 0.7415311855993945, 0.5860872354676911, 0.4058451513773972, 0.2077849550078985, 0}
        Private Shared ReadOnly weights As Double() = {0.02293532201052922, 0.06309209262997855, 0.1047900103222502, 0.1406532597155259, 0.1690047266392679, 0.1903505780647854, 0.2044329400752989, 0.2094821410847278}
        Private Shared ReadOnly gauss As Double() = {0.1294849661688697, 0.2797053914892766, 0.3818300505051189, 0.4179591836734694}
        Friend Sub New(counts As Integer(), nc As Integer, df As Double, token As CancellationToken, budget As Integer)
            Me.df = df : Me.token = token : Me.budget = budget
            valid = counts IsNot Nothing AndAlso counts.Length >= 1 AndAlso counts.Length <= 20 AndAlso nc >= 1 AndAlso
                counts.All(Function(n) n >= 1 AndAlso Math.Max(CDbl(n) / nc, CDbl(nc) / n) <= 10000) AndAlso
                Dunnett.Finite(df) AndAlso df >= 1 AndAlso df <= 1000000 AndAlso budget > 0
            If valid Then
                lambda = counts.Select(Function(n) Math.Sqrt(1.0 / (1.0 + CDbl(nc) / n))).ToArray()
                a = counts.Select(Function(n) Math.Sqrt(1.0 / (1.0 + CDbl(n) / nc))).ToArray()
                If counts.Length > 1 Then normal = New McpNormalProbability()
            Else
                lambda = {} : a = {}
            End If
        End Sub
        Private Sub Check()
            token.ThrowIfCancellationRequested()
            evaluations += 1
            If evaluations > budget Then Throw New DunnettWorkLimit()
        End Sub
        Private Function Integral(f As Func(Of Double, Double), left As Double, right As Double, tolerance As Double,
                                  ByRef errorEstimate As Double, Optional depth As Integer = 0,
                                  Optional absoluteTolerance As Double = 1.0E-32) As Double
            Check()
            Dim mid = left + (right - left) / 2, half = (right - left) / 2, center = f(mid)
            Dim k = weights(7) * center, g = gauss(3) * center
            For i = 0 To 6
                Dim pair = f(mid - half * nodes(i)) + f(mid + half * nodes(i))
                k += weights(i) * pair
                If i Mod 2 = 1 Then g += gauss(i \ 2) * pair
            Next
            k *= half : g *= half
            Dim errorValue = Math.Abs(k - g)
            If errorValue <= Math.Max(absoluteTolerance, tolerance * Math.Abs(k)) Then
                errorEstimate += errorValue
                Return k
            End If
            If depth >= 20 Then Throw New DunnettWorkLimit()
            Return Integral(f, left, mid, tolerance, errorEstimate, depth + 1, absoluteTolerance / 2) + Integral(f, mid, right, tolerance, errorEstimate, depth + 1, absoluteTolerance / 2)
        End Function
        Private Function ConditionalTail(b As Double) As Double
            If b > 40 Then Return 0
            Dim f As Func(Of Double, Double) =
                Function(z)
                    Check()
                    Dim outsideFamily As Double = 0
                    For j = 0 To a.Length - 1
                        Dim outside = normal.Evaluate((-b - lambda(j) * z) / a(j)) + normal.Evaluate((lambda(j) * z - b) / a(j))
                        outsideFamily += outside * (1 - outsideFamily)
                        If outsideFamily = 1 Then Exit For
                    Next
                    Return outsideFamily * 0.7978845608028654 * Math.Exp(-z * z / 2)
                End Function
            Dim result As Double = 0, err As Double = 0
            'Seeded intervals resolve a narrow common-control transition even at n/nc=10000.
            Dim breaks As New SortedSet(Of Double) From {0, 2, 4, 6, 8, 10, 12}
            For j = 0 To a.Length - 1
                For Each delta In {-8.0, -2.0, 0.0, 2.0, 8.0}
                    Dim z = (b + delta * a(j)) / lambda(j)
                    If z > 0 AndAlso z < 12 Then breaks.Add(z)
                Next
            Next
            Dim points = breaks.ToArray()
            'Every marginal numerator is N(0,1). Its tail is a lower bound on the
            'normal family tail and supplies an absolute error allocation without
            'over-resolving negligible pieces or weakening tiny-tail accuracy.
            Dim absoluteBudget = 2 * normal.Evaluate(-b) * 1.0E-10
            For i = 1 To points.Length - 1
                result += Integral(f, points(i - 1), points(i), 2.0E-9, err, absoluteTolerance:=absoluteBudget / (points.Length - 1))
            Next
            Return result
        End Function
        Private Function ResolveSmallTail(q As Double, marginal As Double) As DunnettProbability
            ' Inclusion-exclusion bounds the same finite-df family tail. For two
            ' exceedances with matching signs, their standardized sum exceeds
            ' q*sqrt(2/(1+rho)) in absolute value. Opposite signs use the difference.
            ' Summing those two direct t tails bounds the pairwise intersection.
            Dim unionUpper = Math.Min(1.0, a.Length * marginal)
            Dim pairUpper As Double = 0
            Dim correlatedPairs As New Dictionary(Of Double, Double)
            For i = 0 To lambda.Length - 2
                For j = i + 1 To lambda.Length - 1
                    Check()
                    Dim rho = lambda(i) * lambda(j)
                    Dim same = Global.BESHStatNG.Core.distributions.T_2T(q * Math.Sqrt(2 / (1 + rho)), df)
                    Check()
                    Dim opposite = Global.BESHStatNG.Core.distributions.T_2T(q * Math.Sqrt(2 / (1 - rho)), df)
                    If Not Dunnett.Finite(same) OrElse Not Dunnett.Finite(opposite) OrElse same < 0 OrElse opposite < 0 Then Return Nothing
                    Dim bound = Math.Max(Double.Epsilon, same) + Math.Max(Double.Epsilon, opposite)
                    If bound > 1.0E-8 * marginal Then
                        Dim angularBound As Double
                        If Not correlatedPairs.TryGetValue(rho, angularBound) Then
                            angularBound = PairTailInterval(q, rho, 64).Upper + PairTailInterval(q, -rho, 64).Upper
                            correlatedPairs.Add(rho, angularBound)
                        End If
                        bound = Math.Min(bound, angularBound)
                    End If
                    pairUpper += bound
                Next
            Next
            ' Allow for the floating-point evaluation of the direct marginal tails,
            ' accumulation and rounding of the representable endpoints.
            Dim rounding = Math.Max(4 * Double.Epsilon, 1.0E-10 * unionUpper)
            Dim lower = Math.Max(marginal, unionUpper - pairUpper) - rounding
            Dim upper = unionUpper + rounding
            Dim bounded = AcceptTailInterval(lower, upper)
            If bounded IsNot Nothing OrElse a.Length <> 2 Then Return bounded

            ' With two contrasts, subtracting their intersection is exact.
            ' Refine its upper and lower bounds even when the overlap is material.
            Dim correlation = lambda(0) * lambda(1)
            For Each panels In {256, 1024, 4096, 16384, 65536, 262144}
                Dim same = PairTailInterval(q, correlation, panels)
                Dim opposite = PairTailInterval(q, -correlation, panels)
                bounded = AcceptTailInterval(Math.Max(marginal, unionUpper - same.Upper - opposite.Upper) - rounding,
                    unionUpper - same.Lower - opposite.Lower + rounding)
                If bounded IsNot Nothing Then Return bounded
            Next
            Return Nothing
        End Function

        Private Function AcceptTailInterval(lower As Double, upper As Double) As DunnettProbability
            If Not Dunnett.Finite(lower) OrElse Not Dunnett.Finite(upper) OrElse lower <= 0 OrElse upper < lower Then Return Nothing
            Dim midpoint = lower + (upper - lower) / 2
            Dim uncertainty = Math.Max(midpoint - lower, upper - midpoint)
            If uncertainty > 5.0E-8 * midpoint Then Return Nothing
            Return New DunnettProbability(midpoint, uncertainty, True, "", evaluations)
        End Function

        Private Function PairTailInterval(q As Double, signedCorrelation As Double, panels As Integer) As (Lower As Double, Upper As Double)
            ' In the whitened two-dimensional t distribution the angle is uniform.
            ' For matching signs, symmetry gives 2/pi times the radial survival
            ' integrated from half the angle between the two axes to pi/2.
            ' Right and left sums enclose the integral of the decreasing
            ' radial survival. At pi/2 the required radius is infinite.
            Dim start = Math.Acos(signedCorrelation) / 2
            Dim stepSize = (Math.PI / 2 - start) / panels
            Dim scaled = q / Math.Sqrt(df)
            Dim firstRadius = scaled / Math.Cos(start)
            Dim first = Math.Exp(-(df / 2) * Global.BESHStatNG.Core.distributions.LogOnePlus(firstRadius * firstRadius))
            Dim weight = (2 / Math.PI) * stepSize
            Dim sum As Double = 0
            Check()
            For panel = 1 To panels - 1
                Check()
                Dim radius = scaled / Math.Cos(start + panel * stepSize)
                sum += Math.Exp(-(df / 2) * Global.BESHStatNG.Core.distributions.LogOnePlus(radius * radius))
            Next
            Return (weight * sum, Math.Max(Double.Epsilon, weight * (first + sum)))
        End Function

        Friend Function Tail(q As Double) As DunnettProbability
            token.ThrowIfCancellationRequested()
            If Not valid OrElse Not Dunnett.Finite(q) OrElse q < 0 Then Return New DunnettProbability(Double.NaN, Double.NaN, False, "DUNNETT_DOMAIN: m=1..20, df=1..1000000, positive counts with ratio<=10000 and finite q>=0 required.", evaluations)
            If q = 0 Then Return New DunnettProbability(1, 0, True, "", evaluations)
            Dim marginal = Global.BESHStatNG.Core.distributions.T_2T(q, df)
            If marginal <= 0 OrElse Not Dunnett.Finite(marginal) Then Return New DunnettProbability(Double.NaN, Double.NaN, False, "DUNNETT_TAIL_UNDERFLOW: positive finite-df marginal tail is not representable.", evaluations)
            If a.Length = 1 Then Return New DunnettProbability(marginal, Math.Max(Double.Epsilon, 8.0E-15 * marginal), True, "", evaluations)
            Const normalOmittedMass As Double = 4.0E-33
            Dim truncationAllowance = normalOmittedMass + 2 * Math.Exp(-85)
            If truncationAllowance > 5.0E-8 * Math.Min(1.0, a.Length * marginal) Then
                Dim bounded = ResolveSmallTail(q, marginal)
                If bounded IsNot Nothing Then Return bounded
            End If
            Dim scale = Math.Sqrt(2 * df), low As Double = -1, high As Double = 1
            While df / 2 * (Math.Exp(2 * low) - 1 - 2 * low) < 85
                low *= 2
            End While
            While df / 2 * (Math.Exp(2 * high) - 1 - 2 * high) < 85
                high *= 2
            End While
            Dim logConstant = Math.Log(2.0) + df / 2 * Math.Log(df / 2) - StatisticalSpecialFunctions.LogGamma(df / 2) - Math.Log(scale)
            Dim negligibleDensity As Double = 0
            Dim integrand As Func(Of Double, Double) =
                Function(u)
                    Check()
                    Dim t = u / scale, r = Math.Exp(t), b = q * r
                    If b > 40 Then Return 0
                    Dim density = Math.Exp(logConstant + df * t - df / 2 * r * r)
                    If density <= negligibleDensity Then Return 0
                    Return ConditionalTail(b) * density
                End Function
            Dim value As Double = 0, errorEstimate As Double = 0
            'At high df truncate to tight Chernoff roots, rather than an arbitrarily wide log interval.
            Dim lower = low, upper = 0.0
            For i = 0 To 55
                Dim mid = (lower + upper) / 2
                If df / 2 * (Math.Exp(2 * mid) - 1 - 2 * mid) > 85 Then lower = mid Else upper = mid
            Next
            low = lower * scale : lower = 0 : upper = high
            For i = 0 To 55
                Dim mid = (lower + upper) / 2
                If df / 2 * (Math.Exp(2 * mid) - 1 - 2 * mid) > 85 Then upper = mid Else lower = mid
            Next
            high = upper * scale
            'The skipped integrand is uniformly <= this density; total omitted
            'probability is bounded by 1e-12 times the marginal tail.
            negligibleDensity = 1.0E-12 * marginal / (high - low)
            Dim count = CInt(Math.Ceiling(high - low))
            For i = 0 To count - 1
                value += Integral(integrand, low + (high - low) * i / count, low + (high - low) * (i + 1) / count, 2.0E-9, errorEstimate, absoluteTolerance:=1.0E-10 * marginal / count)
            Next
            errorEstimate += 5.0E-9 * value + truncationAllowance + 1.0E-12 * marginal
            Dim maxTail = Math.Min(1.0, a.Length * marginal)
            Dim ok = Dunnett.Finite(value) AndAlso value > errorEstimate AndAlso value <= 1 AndAlso value + errorEstimate >= marginal AndAlso value - errorEstimate <= maxTail
            Return New DunnettProbability(value, errorEstimate, ok, If(ok, "", "DUNNETT_PROBABILITY: integration or marginal/union bounds unresolved."), evaluations)
        End Function
    End Class
End Namespace
