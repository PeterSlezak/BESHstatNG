Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Namespace parametric
    'Isolated one-sided specialization of the proven one-factor quadrature pattern.
    'Dunnett53 source, tolerances, defaults and two-sided arithmetic are untouched.
    Friend NotInheritable Class HsuMcbIntegrator56
        Private ReadOnly lambda As Double(), a As Double(), df As Double, token As CancellationToken, budget As Integer
        Private ReadOnly familyWork As HsuMcbWork56
        Private evaluations As Integer
        Private ReadOnly valid As Boolean
        Private Shared ReadOnly nodes As Double() = {0.9914553711208126, 0.9491079123427585, 0.8648644233597691, 0.7415311855993945, 0.5860872354676911, 0.4058451513773972, 0.2077849550078985, 0}
        Private Shared ReadOnly weights As Double() = {0.02293532201052922, 0.06309209262997855, 0.1047900103222502, 0.1406532597155259, 0.1690047266392679, 0.1903505780647854, 0.2044329400752989, 0.2094821410847278}
        Private Shared ReadOnly gauss As Double() = {0.1294849661688697, 0.2797053914892766, 0.3818300505051189, 0.4179591836734694}
        Friend Sub New(counts As Integer(), nc As Integer, df As Double, token As CancellationToken, budget As Integer, familyWork As HsuMcbWork56)
            Me.df = df : Me.token = token : Me.budget = budget : Me.familyWork=familyWork
            valid = counts IsNot Nothing AndAlso counts.Length >= 1 AndAlso counts.Length <= 20 AndAlso nc >= 1 AndAlso
                counts.All(Function(n) n >= 1 AndAlso Math.Max(CDbl(n) / nc, CDbl(nc) / n) <= 10000) AndAlso
                Dunnett53.Finite(df) AndAlso df >= 1 AndAlso df <= 1000000 AndAlso budget > 0
            If valid Then
                lambda = counts.Select(Function(n) Math.Sqrt(1.0 / (1.0 + CDbl(nc) / n))).ToArray()
                a = counts.Select(Function(n) Math.Sqrt(1.0 / (1.0 + CDbl(n) / nc))).ToArray()
            Else
                lambda = {} : a = {}
            End If
        End Sub
        Private Sub Check()
            token.ThrowIfCancellationRequested()
            familyWork.Charge()
            evaluations += 1
            If evaluations > budget Then Throw New HsuMcbWorkLimit56()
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
            If depth >= 20 Then Throw New HsuMcbWorkLimit56()
            Return Integral(f, left, mid, tolerance, errorEstimate, depth + 1, absoluteTolerance / 2) + Integral(f, mid, right, tolerance, errorEstimate, depth + 1, absoluteTolerance / 2)
        End Function
        Private Function ConditionalTail(b As Double) As Double
            If b > 40 Then Return 0
            Dim f As Func(Of Double, Double) =
                Function(z)
                    Check()
                    'Condition on the shared candidate error, including BOTH signs.
                    'Direct union recurrence avoids subtracting an approximately-one CDF.
                    Dim positive As Double=0, negative As Double=0,p As Double=0,n As Double=0
                    For j=0 To a.Length-1
                        If j=0 OrElse a(j)<>a(j-1) Then
                            p=Global.BESHStatNG.Core.distributions.PNorm((lambda(j)*z-b)/a(j))
                            n=Global.BESHStatNG.Core.distributions.PNorm((-lambda(j)*z-b)/a(j))
                        End If
                        positive+=p*(1-positive) : negative+=n*(1-negative)
                    Next
                    Return (positive+negative)*0.3989422804014327*Math.Exp(-z*z/2)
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
            Dim absoluteBudget = Global.BESHStatNG.Core.distributions.PNorm(-b) * 1.0E-10
            For i = 1 To points.Length - 1
                result += Integral(f, points(i - 1), points(i), 2.0E-9, err, absoluteTolerance:=absoluteBudget / (points.Length - 1))
            Next
            Return result
        End Function
        Friend Function Tail(q As Double) As HsuMcbProbability56
            token.ThrowIfCancellationRequested()
            If Not valid OrElse Not Dunnett53.Finite(q) OrElse q < 0 Then Return New HsuMcbProbability56(Double.NaN, Double.NaN, False, "HSU_MCB_DOMAIN: m=1..20, df=1..1000000, positive counts with ratio<=10000 and finite q>=0 required.", evaluations)
            If q=0 Then
                If a.Length=1 Then Return New HsuMcbProbability56(0.5,0,True,"",evaluations)
                Dim zeroTail=ConditionalTail(0)
                Return New HsuMcbProbability56(zeroTail,5e-9*zeroTail+4e-33,True,"",evaluations)
            End If
            Dim marginal = Global.BESHStatNG.Core.distributions.T_2T(q, df)/2
            If marginal <= 0 OrElse Not Dunnett53.Finite(marginal) Then Return New HsuMcbProbability56(Double.NaN, Double.NaN, False, "HSU_MCB_TAIL_UNDERFLOW: positive finite-df marginal tail is not representable.", evaluations)
            'The shared Student routine is unchanged. Independent high-df checks
            'show cancellation in its special-function arithmetic beyond 8e-15
            'relative. Use this method's validated 5e-9 relative computational
            'allowance; this is not a formal distribution error certificate.
            If a.Length = 1 Then Return New HsuMcbProbability56(marginal, Math.Max(Double.Epsilon, 5.0E-9 * marginal), True, "", evaluations)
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
            errorEstimate += 5.0E-9 * value + 4.0E-33 + 2 * Math.Exp(-85) + 1.0E-12 * marginal
            Dim maxTail = Math.Min(1.0, a.Length * marginal)
            Dim ok = Dunnett53.Finite(value) AndAlso value > errorEstimate AndAlso value <= 1 AndAlso value + errorEstimate >= marginal AndAlso value - errorEstimate <= maxTail
            Return New HsuMcbProbability56(value, errorEstimate, ok, If(ok, "", "HSU_MCB_PROBABILITY: integration or marginal/union bounds unresolved."), evaluations)
        End Function
    End Class
End Namespace
