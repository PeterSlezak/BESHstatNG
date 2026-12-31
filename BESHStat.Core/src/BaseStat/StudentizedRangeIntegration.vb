Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Threading
Imports BESHStatNG.Core.AppInfrastructure

Namespace distributions
    ' Exact defining-probability scale mixture. All error estimates are a posteriori
    ' quadrature estimates plus analytic tail/remainder bounds, not interval arithmetic.
    Friend NotInheritable Class StudentizedRangeIntegration
        Private Sub New()
        End Sub

        Private Const LogTwo As Double = 0.6931471805599453094
        Private Const LogTwoPi As Double = 1.8378770664093454836
        Private Const MachineEpsilon As Double = 0.0000000000000002220446049250313
        Private Const NormalRelativeBudget As Double = 0.000000000002
        Private Const OuterRelativeBudget As Double = 0.000000000003
        Private Const FinalRelativeBudget As Double = 0.00000000001
        Private Const TruncationRelativeBudget As Double = 0.0000000000002
        Private Const InverseLogBudget As Double = 0.0000000002
        Private Const MinimumNormal As Double = 2.2250738585072014E-308
        Private Const GamesHowellDensityCacheCapacity As Integer = 16384

        Private Shared ReadOnly KronrodNodes As Double() = {
            0.9914553711208126392, 0.9491079123427585245, 0.8648644233597690728,
            0.7415311855993944399, 0.5860872354676911303, 0.4058451513773971669,
            0.2077849550078984676, 0.0}
        Private Shared ReadOnly KronrodWeights As Double() = {
            0.02293532201052922496, 0.06309209262997855329, 0.1047900103222501838,
            0.1406532597155259187, 0.1690047266392679028, 0.1903505780647854099,
            0.2044329400752988924, 0.2094821410847278280}
        Private Shared ReadOnly GaussWeights As Double() = {
            0.1294849661688696933, 0.2797053914892766679,
            0.3818300505051189449, 0.4179591836734693878}

        Friend Structure Result
            Friend Value As Double
            Friend LogProbability As Double
            Friend EstimatedRelativeError As Double
            Friend Evaluations As Integer
            Friend Converged As Boolean
            Friend Quantized As Boolean
            Friend AbsoluteRoundingBound As Double
        End Structure

        Friend Structure Probability
            Friend LogValue As Double
            Friend RelativeError As Double
            Friend Success As Boolean

            Friend Sub New(logValue As Double, Optional relativeError As Double = 0.0,
                           Optional success As Boolean = True)
                Me.LogValue = logValue
                Me.RelativeError = relativeError
                Me.Success = success
            End Sub
        End Structure

        Private Structure Sample
            Friend Value As Double
            Friend ErrorEstimate As Double
            Friend Sub New(value As Double, Optional errorEstimate As Double = 0.0)
                Me.Value = value
                Me.ErrorEstimate = errorEstimate
            End Sub
        End Structure

        Private Structure Quadrature
            Friend Value As Double
            Friend ErrorEstimate As Double
            Friend Success As Boolean
            Friend Sub New(value As Double, errorEstimate As Double, Optional success As Boolean = True)
                Me.Value = value
                Me.ErrorEstimate = errorEstimate
                Me.Success = success
            End Sub
        End Structure

        Friend Structure NormalNode
            Friend LogDensity As Double
            Friend LogUpperTail As Double
        End Structure

        Friend NotInheritable Class Interval
            Friend Left As Double
            Friend Right As Double
            Friend Value As Double
            Friend ErrorEstimate As Double
            Friend Depth As Integer
        End Class

        Friend NotInheritable Class Context
            Friend Evaluations As Integer
            Friend Cancellation As CancellationToken
            Friend Success As Boolean = True
            Friend ReadOnly NormalNodes As New Dictionary(Of Double, NormalNode)()
            Friend ReadOnly NormalCdfValues As New Dictionary(Of Double, Probability)()
            Friend ReadOnly NormalSurvivalValues As New Dictionary(Of Double, Probability)()
            Friend PrecisionFactor As Double = 1.0
            Friend MaximumEvaluations As Integer = 4000000
            Friend StrictWorkLimit As Boolean = False
            Friend StrictInversePhase As Boolean
            Friend GamesHowellAdaptiveMesh As Boolean
            Friend GamesHowellDensityMixture As Boolean
            Friend GamesHowellDensityCache As Boolean
            Friend UsedDensityMixture As Boolean
            Friend DensityGroups As Double
            Friend DensityPrecisionFactor As Double
            Friend NormalRangeDensities As Dictionary(Of Double, Probability)
            Friend ErrorCoefficients As Global.BESHStatNG.Core.distributions.ErrorFunctionCoefficientWorkspace
            Friend ReuseQuadratureStorage As Boolean
            Friend ReadOnly RuleValuesPool As New Stack(Of Double())()
            Friend ReadOnly QuadraturePool As New Stack(Of QuadratureWorkspace)()
            Friend Function RentRuleValues() As Double()
                If (StrictWorkLimit OrElse ReuseQuadratureStorage) AndAlso RuleValuesPool.Count > 0 Then Return RuleValuesPool.Pop()
                Return New Double(13) {}
            End Function
            Friend Sub ReturnRuleValues(values As Double())
                If StrictWorkLimit OrElse ReuseQuadratureStorage Then RuleValuesPool.Push(values)
            End Sub

            Friend Sub UseCoarsePrecision()
                If Not StrictInversePhase Then SetPrecision(100000.0)
            End Sub

            Friend Sub UseStrictPrecision()
                StrictInversePhase = True
                SetPrecision(1.0)
            End Sub

            Private Sub SetPrecision(factor As Double)
                If PrecisionFactor <> factor Then
                    NormalCdfValues.Clear()
                    NormalSurvivalValues.Clear()
                    PrecisionFactor = factor
                End If
            End Sub

            Friend Sub Tick()
                If StrictWorkLimit AndAlso Evaluations >= MaximumEvaluations Then
                    Success = False : Return
                End If
                Evaluations += 1
                If Evaluations > MaximumEvaluations Then Success = False
                If (Evaluations And 511) = 0 Then
                    Cancellation.ThrowIfCancellationRequested()
                    CheckCancellation()
                End If
            End Sub
        End Class

        ' Request-owned quadrature storage; legacy callers retain their old route.
        Friend NotInheritable Class QuadratureWorkspace
            Friend ReadOnly Points As New List(Of Double)()
            Friend ReadOnly Mesh As New List(Of Double)()
            Friend ReadOnly Intervals As New List(Of Interval)()
        End Class
        Friend NotInheritable Class RepeatedMeasuresWorkspace
            Friend ReadOnly Scratch As New Context With {
                .ReuseQuadratureStorage = True,
                .ErrorCoefficients = New Global.BESHStatNG.Core.distributions.ErrorFunctionCoefficientWorkspace()
            }
        End Class

        Friend NotInheritable Class GamesHowellWorkspace
            Friend ReadOnly Scratch As New Context()

            Friend Sub New(Optional optimizedIntegration As Boolean = False)
                Scratch.GamesHowellAdaptiveMesh = optimizedIntegration
                Scratch.GamesHowellDensityMixture = optimizedIntegration
                If optimizedIntegration Then
                    Dim disabled As Boolean
                    AppContext.TryGetSwitch("BESHStatNG.DisableGamesHowellDensityCache", disabled)
                    Scratch.GamesHowellDensityCache = Not disabled
                    If Not disabled Then Scratch.NormalRangeDensities = New Dictionary(Of Double, Probability)()
                End If
            End Sub
        End Class

        Private Shared Function LogOnePlus(value As Double) As Double
            Return Distributions.LogOnePlus(value)
        End Function

        Private Shared Function ExponentialMinusOne(value As Double) As Double
            Return Distributions.ExpMinusOne(value)
        End Function

        Private Shared Function LogOneMinusExponential(value As Double) As Double
            Return Distributions.LogOneMinusExp(value)
        End Function

        Private Shared Function LogSum(first As Double, second As Double) As Double
            If Double.IsNegativeInfinity(first) AndAlso Double.IsNegativeInfinity(second) Then Return first
            Return Distributions.LogSumExp(first, second)
        End Function

        Private Shared Function ExponentialMinusOneMinusLinear(value As Double) As Double
            If Math.Abs(value) > 0.5 Then Return ExponentialMinusOne(value) - value
            Dim term As Double = value * value / 2.0
            Dim sum As Double = term
            For index As Integer = 3 To 79
                term *= value / index
                sum += term
                If Math.Abs(term) <= 0.0000000000000002 * Math.Abs(sum) Then Exit For
            Next
            Return sum
        End Function

        Private Shared Function LogNormalUpperTail(value As Double, context As Context) As Double
            If Double.IsPositiveInfinity(value) Then Return Double.NegativeInfinity
            If value < 0.0 Then Return LogOneMinusExponential(LogNormalUpperTail(-value, context))
            If value <= 8.0 Then
                If context.StrictWorkLimit OrElse context.ErrorCoefficients IsNot Nothing Then
                    If context.ErrorCoefficients Is Nothing Then context.ErrorCoefficients = New Global.BESHStatNG.Core.distributions.ErrorFunctionCoefficientWorkspace()
                    Return Math.Log(Distributions.ErfcWithCoefficientWorkspace(value / Math.Sqrt(2.0), context.ErrorCoefficients)) - LogTwo
                End If
                Return Math.Log(Distributions.Erfc(value / Math.Sqrt(2.0))) - LogTwo
            End If
            ' Integration by parts yields alternating Mills-ratio bounds; stop
            ' before terms grow, or when the next bound is below1e-14 relative.
            Dim term As Double = 1.0, sum As Double = 1.0, previous As Double = 1.0
            For index As Integer = 1 To 512
                Dim nextTerm As Double = -term * (2.0 * index - 1.0) / (value * value)
                If Math.Abs(nextTerm) >= previous Then Exit For
                sum += nextTerm
                term = nextTerm
                previous = Math.Abs(term)
                If previous < 0.00000000000001 * Math.Abs(sum) Then Exit For
            Next
            Return -0.5 * value * value - 0.5 * LogTwoPi - Math.Log(value) + Math.Log(sum)
        End Function

        Private Shared Function GetNormalNode(value As Double, context As Context) As NormalNode
            Dim node As NormalNode
            If Not context.NormalNodes.TryGetValue(value, node) Then
                node = New NormalNode With {.LogDensity = -0.5 * value * value - 0.5 * LogTwoPi,
                                            .LogUpperTail = LogNormalUpperTail(value, context)}
                If context.NormalNodes.Count < 8192 Then context.NormalNodes.Add(value, node)
            End If
            Return node
        End Function

        Private Shared Function LogNormalInterval(left As Double, logWidth As Double,
                                                   groups As Double, context As Context) As Double
            Return LogNormalInterval(left, logWidth, Math.Exp(logWidth), 0.5 * Math.Log(groups), context)
        End Function

        Private Shared Function LogNormalInterval(left As Double, logWidth As Double, width As Double,
                                                   halfLogGroups As Double, context As Context) As Double
            Dim midpoint As Double = left + width / 2.0
            Dim criterion As Double = logWidth + Math.Log(1.0 + Math.Abs(midpoint)) + halfLogGroups
            If criterion <= Math.Log(0.01) Then
                Dim square As Double = width * width, midpointSquare As Double = midpoint * midpoint
                Dim correction As Double = (midpointSquare - 1.0) * square / 24.0 +
                    (midpointSquare * midpointSquare - 6.0 * midpointSquare + 3.0) * square * square / 1920.0
                Return logWidth - 0.5 * midpointSquare - 0.5 * LogTwoPi + LogOnePlus(correction)
            End If
            If left >= 0.0 Then
                Dim first As Double = GetNormalNode(left, context).LogUpperTail
                Return first + LogOneMinusExponential(LogNormalUpperTail(left + width, context) - first)
            End If
            If left + width <= 0.0 Then
                Dim first As Double = LogNormalUpperTail(-left - width, context)
                Dim second As Double = LogOneMinusExponential(GetNormalNode(left, context).LogUpperTail)
                Return first + LogOneMinusExponential(second - first)
            End If
            Return LogOnePlus(-Math.Exp(LogOneMinusExponential(GetNormalNode(left, context).LogUpperTail)) -
                              Math.Exp(LogNormalUpperTail(left + width, context)))
        End Function

        Private Shared Function ApplyRule(integrand As Func(Of Double, Sample), left As Double,
                                           right As Double, depth As Integer, context As Context) As Interval
            Dim halfWidth As Double = (right - left) / 2.0, midpoint As Double = left + halfWidth
            Dim center As Sample = integrand(midpoint)
            Dim kronrod As Double = KronrodWeights(7) * center.Value
            Dim gauss As Double = GaussWeights(3) * center.Value
            Dim absolute As Double = KronrodWeights(7) * Math.Abs(center.Value)
            Dim propagated As Double = KronrodWeights(7) * center.ErrorEstimate
            Dim values As Double() = context.RentRuleValues()
            Try
            For index As Integer = 0 To 6
                Dim first As Sample = integrand(midpoint - halfWidth * KronrodNodes(index))
                Dim second As Sample = integrand(midpoint + halfWidth * KronrodNodes(index))
                values(2 * index) = first.Value : values(2 * index + 1) = second.Value
                kronrod += KronrodWeights(index) * (first.Value + second.Value)
                absolute += KronrodWeights(index) * (Math.Abs(first.Value) + Math.Abs(second.Value))
                propagated += KronrodWeights(index) * (first.ErrorEstimate + second.ErrorEstimate)
                If index Mod 2 = 1 Then gauss += GaussWeights(index \ 2) * (first.Value + second.Value)
            Next
            Dim mean As Double = kronrod / 2.0
            Dim asc As Double = KronrodWeights(7) * Math.Abs(center.Value - mean)
            For index As Integer = 0 To 6
                asc += KronrodWeights(index) * (Math.Abs(values(2 * index) - mean) + Math.Abs(values(2 * index + 1) - mean))
            Next
            Dim errorEstimate As Double = Math.Abs(kronrod - gauss) * halfWidth
            asc *= halfWidth : absolute *= halfWidth
            If asc > 0.0 AndAlso errorEstimate > 0.0 Then
                errorEstimate = asc * Math.Min(1.0, Math.Pow(200.0 * errorEstimate / asc, 1.5))
            End If
            errorEstimate = Math.Max(errorEstimate, 50.0 * MachineEpsilon * absolute) + propagated * halfWidth
            Return New Interval With {.Left = left, .Right = right, .Value = kronrod * halfWidth,
                .ErrorEstimate = errorEstimate, .Depth = depth}
            Finally
                context.ReturnRuleValues(values)
            End Try
        End Function

        Private Shared Function Integrate(integrand As Func(Of Double, Sample),
                                           splits As List(Of Double), relativeBudget As Double,
                                           context As Context, Optional initialPanelSpan As Double = 0.0R) As Quadrature
            Dim workspace As QuadratureWorkspace = Nothing
            If context.StrictWorkLimit OrElse context.ReuseQuadratureStorage Then
                workspace = If(context.QuadraturePool.Count > 0, context.QuadraturePool.Pop(), New QuadratureWorkspace())
            End If
            Try
            splits.Sort()
            Dim points As List(Of Double) = If(workspace Is Nothing, New List(Of Double)(), workspace.Points)
            For Each point As Double In splits
                If Double.IsNaN(point) OrElse Double.IsInfinity(point) Then
                    context.Success = False
                    Return New Quadrature(Double.NaN, Double.NaN, False)
                End If
                If points.Count = 0 OrElse point > points(points.Count - 1) Then points.Add(point)
            Next
            Dim mesh As List(Of Double) = If(workspace Is Nothing, New List(Of Double)(), workspace.Mesh)
            For index As Integer = 1 To points.Count - 1
                Dim span As Double = points(index) - points(index - 1)
                If span > 4096.0 Then context.Success = False : Return New Quadrature(Double.NaN, Double.NaN, False)
                Dim parts As Integer = Convert.ToInt32(Math.Ceiling(span))
                If context.GamesHowellAdaptiveMesh Then parts = Convert.ToInt32(Math.Ceiling(span / 4.0R))
                If initialPanelSpan > 0.0R Then parts = Convert.ToInt32(Math.Ceiling(span / initialPanelSpan))
                For part As Integer = 0 To parts - 1
                    mesh.Add(points(index - 1) + span * part / parts)
                Next
            Next
            mesh.Add(points(points.Count - 1))
            If mesh.Count > 4097 Then context.Success = False : Return New Quadrature(Double.NaN, Double.NaN, False)
            Dim intervals As List(Of Interval) = If(workspace Is Nothing, New List(Of Interval)(), workspace.Intervals)
            For index As Integer = 1 To mesh.Count - 1
                intervals.Add(ApplyRule(integrand, mesh(index - 1), mesh(index), 0, context))
            Next
            For iteration As Integer = 0 To 4095
                If Not context.Success Then Exit For
                Dim sum As Double = 0.0, errorSum As Double = 0.0
                For Each item As Interval In intervals
                    sum += item.Value : errorSum += item.ErrorEstimate
                Next
                If Double.IsNaN(sum) OrElse Double.IsInfinity(sum) OrElse Double.IsNaN(errorSum) OrElse Double.IsInfinity(errorSum) Then Exit For
                If sum > 0.0 AndAlso errorSum <= relativeBudget * Math.Abs(sum) Then Return New Quadrature(sum, errorSum)
                Dim selected As Integer = 0
                For index As Integer = 1 To intervals.Count - 1
                    If intervals(index).ErrorEstimate > intervals(selected).ErrorEstimate Then selected = index
                Next
                Dim old As Interval = intervals(selected)
                Dim midpoint As Double = old.Left + (old.Right - old.Left) / 2.0
                If old.Depth >= 26 OrElse midpoint = old.Left OrElse midpoint = old.Right Then Exit For
                intervals(selected) = ApplyRule(integrand, old.Left, midpoint, old.Depth + 1, context)
                intervals.Add(ApplyRule(integrand, midpoint, old.Right, old.Depth + 1, context))
            Next
            context.Success = False
            Return New Quadrature(Double.NaN, Double.NaN, False)
            Finally
                If workspace IsNot Nothing Then
                    workspace.Points.Clear() : workspace.Mesh.Clear() : workspace.Intervals.Clear()
                    context.QuadraturePool.Push(workspace)
                End If
            End Try
        End Function

        Private Shared Function Complement(probability As Probability) As Probability
            Dim logValue As Double = LogOneMinusExponential(probability.LogValue)
            Return New Probability(logValue, Math.Exp(probability.LogValue - logValue) * probability.RelativeError, probability.Success)
        End Function

        Private Shared Function UpperLogBound(value As Double) As Double
            If Double.IsNegativeInfinity(value) Then Return value
            Return value + 64.0 * MachineEpsilon * (1.0 + Math.Abs(value))
        End Function

        Private Shared Function LowerLogBound(value As Double) As Double
            If Double.IsNegativeInfinity(value) Then Return value
            Return value - 64.0 * MachineEpsilon * (1.0 + Math.Abs(value))
        End Function

        Private Shared Function LogNormalTailUpperBound(value As Double) As Double
            If value < 0.0 Then Return 0.0
            If Double.IsPositiveInfinity(value) Then Return Double.NegativeInfinity
            Dim exponent As Double = -0.5 * value * value
            Dim bound As Double = exponent - LogTwo
            If value > 0.0 Then bound = Math.Min(bound, exponent - 0.5 * LogTwoPi - Math.Log(value))
            Return UpperLogBound(bound)
        End Function

        Private Shared Function LogNormalTailLowerBound(value As Double) As Double
            If value <= 0.0 Then Return -LogTwo
            If Double.IsPositiveInfinity(value) Then Return Double.NegativeInfinity
            If value <= 0.5 Then Return LowerLogBound(Math.Log(0.5 - value / Math.Sqrt(2.0 * Math.PI)))
            Return LowerLogBound(-0.5 * value * value - 0.5 * LogTwoPi + Math.Log(value) -
                                 LogSum(0.0, 2.0 * Math.Log(value)))
        End Function

        Private Shared Function NormalCdfLowerBound(logWidth As Double, groups As Double) As Double
            Return LowerLogBound(Math.Log(0.5 * groups) - 0.125 - 0.5 * LogTwoPi +
                (groups - 1.0) * (Math.Min(logWidth, 0.0) - 0.5 - 0.5 * LogTwoPi))
        End Function

        Private Shared Function NormalCdfUpperBound(logWidth As Double, groups As Double) As Double
            Dim width As Double = Math.Exp(logWidth)
            Dim logMaximumInterval As Double
            If width < 0.01 Then
                logMaximumInterval = logWidth - 0.5 * LogTwoPi
            Else
                logMaximumInterval = Math.Min(0.0, Math.Min(logWidth - 0.5 * LogTwoPi,
                    LogOnePlus(-2.0 * Math.Exp(LogNormalTailLowerBound(width / 2.0)))))
            End If
            Return Math.Min(0.0, UpperLogBound(Math.Log(groups) + (groups - 1.0) * logMaximumInterval))
        End Function

        Private Shared Function NormalSurvivalLowerBound(logWidth As Double, groups As Double) As Double
            Return LowerLogBound(Math.Log(groups) - 0.5 - 0.5 * LogTwoPi - (groups - 1.0) * LogTwo +
                LogNormalTailLowerBound(Math.Exp(logWidth)))
        End Function

        Private Shared Function NormalSurvivalUpperBound(logWidth As Double, groups As Double) As Double
            Return Math.Min(0.0, UpperLogBound(Math.Log(groups) + Math.Log(groups - 1.0) +
                            LogNormalTailUpperBound(Math.Exp(logWidth) / Math.Sqrt(2.0))))
        End Function

        Private Shared Function NormalRange(logWidth As Double, groups As Double, upperTail As Boolean,
                                             context As Context, Optional raw As Boolean = False) As Probability
            If raw Then Return NormalRangeUncached(logWidth, groups, upperTail, context, True)
            Dim cache As Dictionary(Of Double, Probability) = If(upperTail, context.NormalSurvivalValues, context.NormalCdfValues)
            Dim cached As Probability
            If cache.TryGetValue(logWidth, cached) Then Return cached
            Dim calculated As Probability = NormalRangeUncached(logWidth, groups, upperTail, context, False)
            If calculated.Success AndAlso context.Success AndAlso cache.Count < 2048 Then cache.Add(logWidth, calculated)
            Return calculated
        End Function

        Private Shared Function NormalRangeUncached(logWidth As Double, groups As Double, upperTail As Boolean,
                                                     context As Context, raw As Boolean) As Probability
            If Double.IsNegativeInfinity(logWidth) Then Return New Probability(If(upperTail, 0.0, Double.NegativeInfinity))
            If logWidth > 709.0 Then Return New Probability(If(upperTail, Double.NegativeInfinity, 0.0))
            Dim width As Double = Math.Exp(logWidth), power As Double = groups - 1.0
            Dim square As Double = width * width
            If groups = Math.Floor(groups) AndAlso groups * square <= 0.000001 Then
                Dim coefficient As Double = (power / 24.0) * (1.0 + 2.0 / groups)
                Dim correction As Double = coefficient * square
                Dim logValue As Double = 0.5 * Math.Log(groups) - 0.5 * power * LogTwoPi +
                    power * logWidth + LogOnePlus(-correction)
                Dim relativeError As Double = (groups * square) * (groups * square) / (128.0 * (1.0 - correction)) +
                    8.0 * MachineEpsilon * (1.0 + Math.Abs(logValue))
                Dim probability As New Probability(logValue, relativeError)
                Return If(upperTail, Complement(probability), probability)
            End If
            If groups = 2.0 Then
                If upperTail Then Return New Probability(LogTwo + LogNormalUpperTail(width / Math.Sqrt(2.0), context), 0.0000000000002)
                Return New Probability(Math.Log(1.0 - Distributions.Erfc(width / 2.0)), 0.0000000000002)
            End If
            If Not raw Then
                If Not upperTail AndAlso NormalSurvivalUpperBound(logWidth, groups) < -LogTwo Then
                    Return Complement(NormalRange(logWidth, groups, True, context, True))
                End If
                If upperTail AndAlso NormalCdfUpperBound(logWidth, groups) < -LogTwo Then
                    Return Complement(NormalRange(logWidth, groups, False, context, True))
                End If
            End If
            Dim lowerBound As Double = If(upperTail, NormalSurvivalLowerBound(logWidth, groups), NormalCdfLowerBound(logWidth, groups))
            Dim logScale As Double = If(upperTail, NormalSurvivalUpperBound(logWidth, groups),
                Math.Min(0.0, Math.Log(groups) + power * Math.Min(0.0, logWidth - 0.5 * LogTwoPi)))
            Dim endpoint As Double = 1.0, bounded As Boolean = False
            For iteration As Integer = 0 To 63
                If UpperLogBound(LogTwo + Math.Log(groups) + LogNormalTailUpperBound(endpoint)) <=
                   lowerBound + Math.Log(TruncationRelativeBudget * context.PrecisionFactor) Then
                    bounded = True
                    Exit For
                End If
                endpoint *= 1.5
            Next
            If Not bounded OrElse Double.IsInfinity(logScale) OrElse Double.IsNaN(logScale) Then
                context.Success = False
                Return New Probability(Double.NaN, 0.0, False)
            End If
            endpoint = Math.Ceiling(endpoint)
            Dim logGroups As Double = Math.Log(groups), logPower As Double = Math.Log(power)
            Dim halfLogGroups As Double = 0.5 * logGroups
            Dim integrand As Func(Of Double, Sample) =
                Function(value As Double) As Sample
                    context.Tick()
                    If Not context.Success Then Return New Sample(Double.NaN)
                    Dim node As NormalNode = GetNormalNode(value, context)
                    Dim logIntegrand As Double = node.LogDensity + logGroups
                    If upperTail Then
                        Dim ratio As Double = LogNormalUpperTail(value + width, context) - node.LogUpperTail
                        If ratio > 0.0 Then ratio = 0.0
                        Dim logConditional As Double
                        If logPower + ratio < -30.0 Then
                            ' Relative omitted correction <= power*exp(ratio)/2 <5e-14.
                            logConditional = logPower + ratio
                        Else
                            logConditional = Math.Log(-ExponentialMinusOne(power * LogOneMinusExponential(ratio)))
                        End If
                        logIntegrand += power * node.LogUpperTail + logConditional
                    Else
                        logIntegrand += power * LogNormalInterval(value, logWidth, width, halfLogGroups, context)
                    End If
                    Dim sampleValue As Double = Math.Exp(logIntegrand - logScale)
                    Return New Sample(sampleValue, 0.0000000000002 * sampleValue)
                End Function
            Dim integral As Quadrature = Integrate(integrand, New List(Of Double) From {-endpoint, 0.0, endpoint},
                                                   NormalRelativeBudget * context.PrecisionFactor, context)
            If Not integral.Success OrElse Not context.Success Then Return New Probability(Double.NaN, 0.0, False)
            Dim truncation As Double = Math.Exp(UpperLogBound(LogTwo + Math.Log(groups) + LogNormalTailUpperBound(endpoint)) - logScale)
            Dim logProbability As Double = logScale + Math.Log(integral.Value)
            Dim errorEstimate As Double = (integral.ErrorEstimate + truncation) / integral.Value +
                8.0 * MachineEpsilon * (1.0 + Math.Abs(logProbability))
            Return New Probability(logProbability, errorEstimate)
        End Function


        Private Shared Function LogScaleDensity(value As Double, degreesOfFreedom As Double) As Double
            Dim h As Double = value / Math.Sqrt(degreesOfFreedom), shape As Double = degreesOfFreedom / 2.0
            Return LogTwo - 0.5 * Math.Log(degreesOfFreedom) +
                Global.BESHStatNG.Core.StatisticalSpecialFunctions.GammaLogPrefactor(shape, shape) -
                shape * ExponentialMinusOneMinusLinear(2.0 * h)
        End Function

        Private Shared Function MixtureCdfUpperBound(logQ As Double, degreesOfFreedom As Double, groups As Double) As Double
            Dim shape As Double = degreesOfFreedom / 2.0, power As Double = groups - 1.0, halfPower As Double = power / 2.0
            Return Math.Min(0.0, UpperLogBound(Math.Log(groups) + power * (logQ - 0.5 * LogTwoPi) +
                halfPower * (LogSum(Math.Log(shape), Math.Log(halfPower)) - Math.Log(shape))))
        End Function

        Private Shared Function MixtureSurvivalUpperBound(logQ As Double, degreesOfFreedom As Double, groups As Double) As Double
            Dim logX As Double = logQ - LogTwo / 2.0, logDf As Double = Math.Log(degreesOfFreedom)
            Dim bound As Double = -0.5 * LogTwoPi + (degreesOfFreedom - 1.0) / 2.0 * logDf - degreesOfFreedom * logX
            If Double.IsNaN(bound) Then bound = Double.PositiveInfinity
            If degreesOfFreedom > 1.0 Then
                Dim logRatio As Double = 2.0 * logX - logDf
                Dim logPower As Double = If(logRatio > 700.0, logRatio, LogOnePlus(Math.Exp(logRatio)))
                Dim logPdf As Double = -0.5 * LogTwoPi - (degreesOfFreedom + 1.0) / 2.0 * logPower
                Dim alternative As Double = logPdf + LogSum(logDf, 2.0 * logX) - Math.Log(degreesOfFreedom - 1.0) - logX
                If Not Double.IsNaN(alternative) Then bound = Math.Min(bound, alternative)
            End If
            Return Math.Min(0.0, UpperLogBound(Math.Log(groups) + Math.Log(groups - 1.0) + bound))
        End Function

        Private Shared Function MixtureLowerBound(logQ As Double, degreesOfFreedom As Double,
                                                   groups As Double, upperTail As Boolean) As Double
            Dim density As Double = LogScaleDensity(If(upperTail, -1.0, 1.0), degreesOfFreedom)
            If Not upperTail Then Return LowerLogBound(density + NormalCdfLowerBound(logQ, groups))
            Dim bound As Double = LowerLogBound(density + NormalSurvivalLowerBound(logQ, groups))
            If logQ > 0.0 Then
                Dim shape As Double = degreesOfFreedom / 2.0
                Dim mass As Double = Global.BESHStatNG.Core.StatisticalSpecialFunctions.GammaLogPrefactor(shape, shape) -
                    Math.Log(shape) - shape * ExponentialMinusOneMinusLinear(-2.0 * logQ)
                bound = Math.Max(bound, LowerLogBound(mass + NormalSurvivalLowerBound(0.0, groups)))
            End If
            Return bound
        End Function

        Private Shared Function AngularLogProbability(angle As Double, logQ As Double,
                                                       degreesOfFreedom As Double, upperTail As Boolean) As Double
            Dim logCosine As Double = Math.Log(Math.Cos(angle))
            Dim logPower As Double = 2.0 * logQ - 2.0 * LogTwo - 2.0 * logCosine
            Dim power As Double
            If Double.IsPositiveInfinity(degreesOfFreedom) Then
                power = Math.Exp(logPower)
            Else
                Dim logRatio As Double = 2.0 * logQ - LogTwo - Math.Log(degreesOfFreedom) - 2.0 * logCosine
                If logRatio < -36.0 Then
                    ' log(log1p(x)/x)=-x/2+O(x^2); here the neglected term is <1e-31.
                    logPower += LogOnePlus(-0.5 * Math.Exp(logRatio))
                    power = Math.Exp(logPower)
                Else
                    Dim logTerm As Double = If(logRatio > 36.0,
                        logRatio + LogOnePlus(Math.Exp(-logRatio)), LogOnePlus(Math.Exp(logRatio)))
                    power = (degreesOfFreedom / 2.0) * logTerm
                    logPower = Math.Log(power)
                End If
            End If
            If upperTail Then Return -power
            If logPower < -36.0 Then Return logPower + LogOnePlus(-0.5 * power)
            Return Math.Log(-ExponentialMinusOne(-power))
        End Function

        Private Shared Function ThreeGroupProbability(logQ As Double, degreesOfFreedom As Double,
                                                       upperTail As Boolean, context As Context) As Probability
            ' Residual-plane polar coordinates: the radius squared is chi-square2,
            ' independent of a uniform angle in[0,pi/6]; range=sqrt2*radius*cos(angle).
            Dim endpoint As Double = Math.PI / 6.0
            Dim logScale As Double = AngularLogProbability(If(upperTail, 0.0, endpoint), logQ, degreesOfFreedom, upperTail)
            If logScale < Math.Log(Double.Epsilon) - LogTwo Then Return New Probability(Double.NegativeInfinity)
            If Double.IsNaN(logScale) Then Return New Probability(Double.NaN, 0.0, False)
            Dim integrand As Func(Of Double, Sample) =
                Function(angle As Double) As Sample
                    context.Tick()
                    If Not context.Success Then Return New Sample(Double.NaN)
                    Dim logValue As Double = AngularLogProbability(angle, logQ, degreesOfFreedom, upperTail)
                    Dim value As Double = Math.Exp(logValue - logScale)
                    Dim arithmetic As Double = 8.0 * MachineEpsilon * (1.0 + Math.Abs(logValue))
                    Return New Sample(value, value * arithmetic)
                End Function
            Dim integral As Quadrature = Integrate(integrand, New List(Of Double) From {0.0, endpoint},
                                                   OuterRelativeBudget * context.PrecisionFactor, context)
            If Not integral.Success OrElse Not context.Success Then Return New Probability(Double.NaN, 0.0, False)
            Dim logProbability As Double = logScale + Math.Log(integral.Value / endpoint)
            Return New Probability(logProbability, integral.ErrorEstimate / integral.Value +
                8.0 * MachineEpsilon * (1.0 + Math.Abs(logProbability)))
        End Function

        ' For the normal range R and independent S=sqrt(chi-square/df), Tonelli gives
        ' P(R/S>q)=integral f_R(r)*P(chi-square<df*(r/q)^2)dr. The density depends
        ' only on k and r, so exact quadrature nodes can be shared across pair df.
        Private Shared Function NormalRangeDensity(radius As Double, groups As Double, context As Context) As Probability
            CheckCancellation()
            If radius = 0.0R Then Return New Probability(Double.NegativeInfinity)
            Dim cached As Probability
            If context.GamesHowellDensityCache AndAlso context.NormalRangeDensities.TryGetValue(radius, cached) Then Return cached
            Dim power As Double = groups - 2.0R, logRadius As Double = Math.Log(radius)
            Dim logHeight As Double = power * Math.Min(0.0R, logRadius - 0.5R * LogTwoPi)
            Dim logLower As Double = LowerLogBound(-1.0R + power * LogNormalInterval(1.0R - radius / 2.0R, logRadius, groups, context) - 0.0000000001R)
            Dim endpoint As Double = 1.0R
            Dim logBudget As Double = logLower + Math.Log(TruncationRelativeBudget * context.PrecisionFactor)
            For iteration As Integer = 0 To 63
                If UpperLogBound(-endpoint * endpoint - Math.Log(2.0R * endpoint)) <= logBudget Then Exit For
                endpoint *= 1.5R
            Next
            If Double.IsInfinity(endpoint) OrElse UpperLogBound(-endpoint * endpoint - Math.Log(2.0R * endpoint)) > logBudget Then
                Return New Probability(Double.NaN, 0.0R, False)
            End If
            Dim integrand As Func(Of Double, Sample) =
                Function(value As Double) As Sample
                    context.Tick()
                    If Not context.Success Then Return New Sample(Double.NaN)
                    Dim logInterval As Double = LogNormalInterval(value - radius / 2.0R, logRadius, groups, context)
                    Dim sampleValue As Double = Math.Exp(-value * value + power * logInterval - logHeight)
                    Return New Sample(sampleValue, (power + 1.0R) * 0.0000000000002R * sampleValue)
                End Function
            Dim integral As Quadrature = Integrate(integrand, New List(Of Double) From {0.0R, endpoint},
                                                   NormalRelativeBudget * context.PrecisionFactor, context)
            If Not integral.Success OrElse Not context.Success Then Return New Probability(Double.NaN, 0.0R, False)
            Dim truncation As Double = Math.Exp(UpperLogBound(-endpoint * endpoint - Math.Log(2.0R * endpoint)) - logHeight)
            Dim logDensity As Double = Math.Log(groups) + Math.Log(groups - 1.0R) - Math.Log(Math.PI) -
                radius * radius / 4.0R + logHeight + Math.Log(integral.Value)
            Dim errorEstimate As Double = (integral.ErrorEstimate + truncation) / integral.Value +
                16.0R * MachineEpsilon * (1.0R + Math.Abs(logDensity))
            Dim result As New Probability(logDensity, errorEstimate)
            If context.Success AndAlso Not Double.IsNaN(logDensity) AndAlso Not Double.IsInfinity(logDensity) AndAlso
               Not Double.IsNaN(errorEstimate) AndAlso Not Double.IsInfinity(errorEstimate) AndAlso
               errorEstimate <= 0.000000025R AndAlso context.GamesHowellDensityCache AndAlso
               context.NormalRangeDensities.Count < GamesHowellDensityCacheCapacity Then
                context.NormalRangeDensities.Add(radius, result)
            End If
            Return result
        End Function

        Private Shared Function DensityMixture(logQ As Double, degreesOfFreedom As Double, groups As Double,
                                              upperTail As Boolean, context As Context) As Probability
            If context.DensityGroups <> groups OrElse context.DensityPrecisionFactor <> context.PrecisionFactor Then
                If context.NormalRangeDensities IsNot Nothing Then context.NormalRangeDensities.Clear()
                context.DensityGroups = groups
                context.DensityPrecisionFactor = context.PrecisionFactor
            End If
            Dim logScale As Double = If(upperTail, MixtureSurvivalUpperBound(logQ, degreesOfFreedom, groups),
                                       MixtureCdfUpperBound(logQ, degreesOfFreedom, groups))
            Dim logBudget As Double = MixtureLowerBound(logQ, degreesOfFreedom, groups, upperTail) +
                Math.Log(TruncationRelativeBudget * context.PrecisionFactor)
            Dim endpoint As Double = 12.0R
            For iteration As Integer = 0 To 63
                If NormalSurvivalUpperBound(Math.Log(endpoint), groups) <= logBudget Then Exit For
                endpoint *= 1.5R
            Next
            If Double.IsInfinity(endpoint) OrElse NormalSurvivalUpperBound(Math.Log(endpoint), groups) > logBudget Then
                Return New Probability(Double.NaN, 0.0R, False)
            End If
            Dim integrand As Func(Of Double, Sample) =
                Function(radius As Double) As Sample
                    context.Tick()
                    If Not context.Success Then Return New Sample(Double.NaN)
                    Dim density As Probability = NormalRangeDensity(radius, groups, context)
                    If Not density.Success OrElse Not context.Success Then Return New Sample(Double.NaN)
                    Dim logX As Double = Math.Log(degreesOfFreedom) - LogTwo + 2.0R * (Math.Log(radius) - logQ)
                    Dim x As Double = Math.Exp(logX)
                    Dim mass As Double = If(upperTail,
                        Global.BESHStatNG.Core.StatisticalSpecialFunctions.LowerIncompleteGamma(degreesOfFreedom / 2.0R, x),
                        Global.BESHStatNG.Core.StatisticalSpecialFunctions.UpperIncompleteGamma(degreesOfFreedom / 2.0R, x))
                    If Double.IsNaN(mass) OrElse Double.IsInfinity(mass) OrElse mass < 0.0R OrElse mass > 1.0R Then Return New Sample(Double.NaN)
                    If mass = 0.0R Then Return New Sample(0.0R, Math.Exp(density.LogValue - logScale + Math.Log(Double.Epsilon)))
                    Dim sampleValue As Double = Math.Exp(density.LogValue + Math.Log(mass) - logScale)
                    Return New Sample(sampleValue, sampleValue * (density.RelativeError + 0.0000000002R))
                End Function
            ' A fixed unit initial grid preserves identical density-node keys across
            ' q/df. Adaptive refinement still resolves the chi-square transition.
            Dim integral As Quadrature = Integrate(integrand, New List(Of Double) From {0.0R, endpoint},
                                                   OuterRelativeBudget * context.PrecisionFactor, context, 1.0R)
            If Not integral.Success OrElse Not context.Success Then Return New Probability(Double.NaN, 0.0R, False)
            Dim truncation As Double = Math.Exp(NormalSurvivalUpperBound(Math.Log(endpoint), groups) - logScale)
            Dim logProbability As Double = logScale + Math.Log(integral.Value)
            Return New Probability(logProbability, (integral.ErrorEstimate + truncation) / integral.Value +
                16.0R * MachineEpsilon * (1.0R + Math.Abs(logProbability)))
        End Function

        Private Shared Function Mixture(logQ As Double, degreesOfFreedom As Double, groups As Double,
                                          upperTail As Boolean, context As Context) As Probability
            If context.GamesHowellDensityMixture Then
                context.UsedDensityMixture = False
                Dim logBound As Double = If(upperTail, MixtureSurvivalUpperBound(logQ, degreesOfFreedom, groups),
                                           MixtureCdfUpperBound(logQ, degreesOfFreedom, groups))
                If groups >= 4.0R AndAlso groups <= 32.0R AndAlso groups = Math.Floor(groups) AndAlso
                   logQ >= Math.Log(0.25R) AndAlso logQ < 100.0R AndAlso logBound > -500.0R Then
                    context.GamesHowellAdaptiveMesh = True
                    context.UsedDensityMixture = True
                    Return DensityMixture(logQ, degreesOfFreedom, groups, upperTail, context)
                End If
                ' Small ranges concentrate the direct CDF mixture at the origin;
                ' retain the original scale mixture there and for extreme log tails.
                context.GamesHowellAdaptiveMesh = False
            End If
            If groups = 3.0 Then Return ThreeGroupProbability(logQ, degreesOfFreedom, upperTail, context)
            If Double.IsPositiveInfinity(degreesOfFreedom) Then
                Dim upperBound As Double = If(upperTail, NormalSurvivalUpperBound(logQ, groups), NormalCdfUpperBound(logQ, groups))
                If upperBound < Math.Log(Double.Epsilon) - LogTwo Then Return New Probability(Double.NegativeInfinity)
                Return NormalRange(logQ, groups, upperTail, context)
            End If
            Dim logScale As Double = If(upperTail, MixtureSurvivalUpperBound(logQ, degreesOfFreedom, groups),
                                       MixtureCdfUpperBound(logQ, degreesOfFreedom, groups))
            If logScale < Math.Log(Double.Epsilon) - LogTwo Then Return New Probability(Double.NegativeInfinity)
            Dim lowerBound As Double = MixtureLowerBound(logQ, degreesOfFreedom, groups, upperTail)
            Dim logTailBudget As Double = lowerBound + Math.Log(TruncationRelativeBudget * context.PrecisionFactor)
            Dim rootDf As Double = Math.Sqrt(degreesOfFreedom), left As Double = -1.0, right As Double = 1.0
            Dim gammaShape As Double = degreesOfFreedom / 2.0
            Dim gammaPrefactor As Double = Global.BESHStatNG.Core.StatisticalSpecialFunctions.GammaLogPrefactor(gammaShape, gammaShape)
            Dim scaleDensityConstant As Double = LogTwo - 0.5 * Math.Log(degreesOfFreedom) + gammaPrefactor
            Dim chernoff As Func(Of Double, Double) =
                Function(value As Double) UpperLogBound(-(degreesOfFreedom / 2.0) * ExponentialMinusOneMinusLinear(2.0 * value / rootDf))
            Dim leftTailBound As Func(Of Double, Double) =
                Function(value As Double) As Double
                    Dim bound As Double = chernoff(value)
                    If Not upperTail Then
                        Dim shape As Double = degreesOfFreedom / 2.0, power As Double = groups - 1.0
                        Dim alternative As Double = LogTwo + gammaPrefactor +
                            shape + Math.Log(groups) + power * (logQ - 0.5 * LogTwoPi) +
                            (degreesOfFreedom + power) * value / rootDf - Math.Log(degreesOfFreedom + power)
                        If Not Double.IsNaN(alternative) Then bound = Math.Min(bound, UpperLogBound(alternative))
                    End If
                    Return bound
                End Function
            For iteration As Integer = 0 To 63
                If leftTailBound(left) <= logTailBudget Then Exit For
                left *= 1.5
            Next
            For iteration As Integer = 0 To 63
                If chernoff(right) <= logTailBudget Then Exit For
                right *= 1.5
            Next
            If leftTailBound(left) > logTailBudget OrElse chernoff(right) > logTailBudget OrElse
               Double.IsInfinity(left) OrElse Double.IsInfinity(right) OrElse Double.IsNaN(logTailBudget) Then
                context.Success = False
                Return New Probability(Double.NaN, 0.0, False)
            End If
            Dim logPointBudget As Double = lowerBound - logScale + Math.Log(0.00000000000001 * context.PrecisionFactor) - Math.Log(right - left)
            Dim integrand As Func(Of Double, Sample) =
                Function(value As Double) As Sample
                    context.Tick()
                    If Not context.Success Then Return New Sample(Double.NaN)
                    Dim logDensity As Double = scaleDensityConstant -
                        gammaShape * ExponentialMinusOneMinusLinear(2.0 * (value / rootDf))
                    Dim logWidth As Double = logQ + value / rootDf
                    Dim upperBound As Double = If(upperTail, NormalSurvivalUpperBound(logWidth, groups), NormalCdfUpperBound(logWidth, groups))
                    If logDensity + upperBound - logScale < logPointBudget Then
                        Return New Sample(0.0, Math.Exp(logDensity + upperBound - logScale))
                    End If
                    Dim probability As Probability = NormalRange(logWidth, groups, upperTail, context)
                    If Not probability.Success OrElse Not context.Success Then Return New Sample(Double.NaN)
                    Dim sampleValue As Double = Math.Exp(logDensity + probability.LogValue - logScale)
                    Return New Sample(sampleValue, sampleValue * probability.RelativeError)
                End Function
            Dim splits As New List(Of Double) From {left, 0.0, right}
            Dim survivalMode As Double = -0.5 * rootDf * LogOnePlus(Math.Exp(Math.Min(700.0, 2.0 * logQ - LogTwo - Math.Log(degreesOfFreedom))))
            Dim cdfMode As Double = 0.5 * rootDf * LogOnePlus((groups - 1.0) / degreesOfFreedom)
            Dim transition As Double = rootDf * (0.5 * Math.Log(8.0 * Math.Log(groups)) - logQ)
            For Each point As Double In New Double() {survivalMode, cdfMode, transition, -rootDf * logQ}
                If point > left AndAlso point < right Then splits.Add(point)
            Next
            Dim integral As Quadrature = Integrate(integrand, splits, OuterRelativeBudget * context.PrecisionFactor, context)
            If Not integral.Success OrElse Not context.Success Then Return New Probability(Double.NaN, 0.0, False)
            Dim truncation As Double = Math.Exp(leftTailBound(left) - logScale) + Math.Exp(chernoff(right) - logScale)
            Dim logProbability As Double = logScale + Math.Log(integral.Value)
            Dim errorEstimate As Double = (integral.ErrorEstimate + truncation) / integral.Value +
                8.0 * MachineEpsilon * (1.0 + Math.Abs(logProbability))
            Return New Probability(logProbability, errorEstimate)
        End Function

        Friend Shared Sub CheckCancellation()
            If CoreServices.Regression.IsCancellationRequested() Then
                Throw New OperationCanceledException("Studentized range calculation cancelled by user.")
            End If
        End Sub

        Private Shared Function Unavailable(context As Context) As Result
            Return New Result With {.Value = Double.NaN, .LogProbability = Double.NaN,
                .EstimatedRelativeError = Double.NaN, .Evaluations = context.Evaluations, .Converged = False}
        End Function

        Friend Shared Function EvaluateProbability(q As Double, degreesOfFreedom As Double,
                                                    groups As Double, upperTail As Boolean) As Result
            Return EvaluateProbabilityCore(q, degreesOfFreedom, groups, upperTail, New Context(), FinalRelativeBudget)
        End Function

        Friend Shared Function EvaluateProbability(q As Double, degreesOfFreedom As Double, groups As Double,
                                                    upperTail As Boolean, cancellation As CancellationToken) As Result
            cancellation.ThrowIfCancellationRequested()
            Return EvaluateProbabilityCore(q, degreesOfFreedom, groups, upperTail,
                                           New Context With {.Cancellation = cancellation}, FinalRelativeBudget)
        End Function

        Friend Shared Function EvaluateRepeatedMeasuresTail(q As Double, degreesOfFreedom As Double,
                                                             groups As Double, workspace As RepeatedMeasuresWorkspace) As Result
            Dim context = workspace.Scratch
            context.Evaluations = 0
            context.Success = True
            context.NormalCdfValues.Clear()
            context.NormalSurvivalValues.Clear()
            ' The retained standard normal nodes do not depend on q, df, or group count.
            Dim result = EvaluateProbabilityCore(q, degreesOfFreedom, groups, True, context, FinalRelativeBudget)
            If result.Converged Then Return result
            Return EvaluateProbability(q, degreesOfFreedom, groups, True)
        End Function

        ' GH precision/work policy; explicit/reference and legacy callers retain their old route.
        Friend Shared Function EvaluateGamesHowellProbability(q As Double, degreesOfFreedom As Double,
                                                               groups As Double, upperTail As Boolean, ByRef remainingWork As Integer, Optional workspace As GamesHowellWorkspace = Nothing) As Result
            Dim context As Context = If(workspace Is Nothing, New Context(), workspace.Scratch)
            ' Clear logical state but retain Dictionary backing capacity across Tail calls.
            context.Evaluations = 0 : context.Success = True
            context.UsedDensityMixture = False
            context.NormalNodes.Clear() : context.NormalCdfValues.Clear() : context.NormalSurvivalValues.Clear()
            context.PrecisionFactor = 10000.0R : context.MaximumEvaluations = Math.Min(500000, remainingWork)
            context.StrictWorkLimit = True : context.StrictInversePhase = False
            Dim result As Result = EvaluateProbabilityCore(q, degreesOfFreedom, groups, upperTail, context, 0.0000001R)
            If Not result.Converged AndAlso context.GamesHowellDensityMixture AndAlso context.UsedDensityMixture AndAlso
               context.Evaluations + 32 < context.MaximumEvaluations Then
                Dim mesh As Boolean = context.GamesHowellAdaptiveMesh
                context.GamesHowellDensityMixture = False : context.GamesHowellAdaptiveMesh = False
                context.UsedDensityMixture = False : context.Success = True
                Try
                    ' Both attempts share the original per-probability checked budget.
                    result = EvaluateProbabilityCore(q, degreesOfFreedom, groups, upperTail, context, 0.0000001R)
                Finally
                    context.GamesHowellDensityMixture = True : context.GamesHowellAdaptiveMesh = mesh
                End Try
            End If
            remainingWork -= context.Evaluations
            Return result
        End Function

        Private Shared Function EvaluateProbabilityCore(q As Double, degreesOfFreedom As Double,
                                                         groups As Double, upperTail As Boolean,
                                                         context As Context, allowedRelativeError As Double) As Result
            CheckCancellation()
            If q <= 0.0 Then Return New Result With {.Value = If(upperTail, 1.0, 0.0),
                .LogProbability = If(upperTail, 0.0, Double.NegativeInfinity), .Converged = True}
            If Double.IsPositiveInfinity(q) Then Return New Result With {.Value = If(upperTail, 0.0, 1.0),
                .LogProbability = If(upperTail, Double.NegativeInfinity, 0.0), .Converged = True}
            Dim logQ As Double = Math.Log(q)
            ' The approximation selects a tail only; it never supplies a probability.
            Dim chooseUpper As Boolean = q > Distributions.QTRNG0(0.5, degreesOfFreedom, groups)
            Dim probability As Probability = Mixture(logQ, degreesOfFreedom, groups, chooseUpper, context)
            If Not probability.Success OrElse Not context.Success Then Return Unavailable(context)
            If probability.LogValue > -LogTwo Then
                chooseUpper = Not chooseUpper
                probability = Mixture(logQ, degreesOfFreedom, groups, chooseUpper, context)
                If Not probability.Success OrElse Not context.Success Then Return Unavailable(context)
            End If
            If chooseUpper <> upperTail Then probability = Complement(probability)
            Dim value As Double = Math.Exp(probability.LogValue)
            If Double.IsNaN(value) OrElse Double.IsInfinity(value) OrElse value < 0.0 OrElse value > 1.0 OrElse
               Double.IsNaN(probability.RelativeError) OrElse Double.IsInfinity(probability.RelativeError) OrElse
               probability.RelativeError > allowedRelativeError Then Return Unavailable(context)
            Return New Result With {.Value = value, .LogProbability = probability.LogValue,
                .EstimatedRelativeError = probability.RelativeError, .Evaluations = context.Evaluations, .Converged = True,
                .Quantized = value < MinimumNormal,
                .AbsoluteRoundingBound = Math.Max(Double.Epsilon, Math.Abs(value) * MachineEpsilon)}
        End Function

        Private Shared Function RootResidual(probability As Probability, logTarget As Double, upperTail As Boolean) As Double
            Return If(upperTail, logTarget - probability.LogValue, probability.LogValue - logTarget)
        End Function

        Private Shared Function CheckQuantile(logQ As Double, logTarget As Double, degreesOfFreedom As Double,
                                               groups As Double, upperTail As Boolean, context As Context) As Boolean
            context.UseStrictPrecision()
            Dim lower As Probability = Mixture(logQ - InverseLogBudget, degreesOfFreedom, groups, upperTail, context)
            Dim upper As Probability = Mixture(logQ + InverseLogBudget, degreesOfFreedom, groups, upperTail, context)
            Return lower.Success AndAlso upper.Success AndAlso context.Success AndAlso
                RootResidual(lower, logTarget, upperTail) + 1.01 * lower.RelativeError < 0.0 AndAlso
                RootResidual(upper, logTarget, upperTail) - 1.01 * upper.RelativeError > 0.0
        End Function

        Friend Shared Function EvaluateCriticalValue(alpha As Double, degreesOfFreedom As Double,
                                                      groups As Double,
                                                      Optional reuseStorage As Boolean = False) As Result
            CheckCancellation()
            ' Each solve owns its precision phase, cached nodes and work budget.
            ' Tail workspaces never receive the root solver's probability caches.
            Dim context = If(reuseStorage, New RepeatedMeasuresWorkspace().Scratch, New Context())
            context.UseCoarsePrecision()
            Dim upperTail As Boolean = alpha <= 0.5
            Dim target As Double = If(upperTail, alpha, 1.0 - alpha), logTarget As Double = Math.Log(target)
            Dim confidence As Double = 1.0 - alpha
            Dim seed As Double = If(confidence > 0.0 AndAlso confidence < 1.0,
                Distributions.QTRNG0(confidence, degreesOfFreedom, groups), Double.NaN)
            Dim logSeed As Double
            If seed > 0.0 AndAlso Not Double.IsInfinity(seed) Then
                logSeed = Math.Log(seed)
            ElseIf upperTail Then
                logSeed = If(Double.IsPositiveInfinity(degreesOfFreedom),
                    Math.Log(1.0 + Math.Sqrt(-2.0 * logTarget)), -logTarget / degreesOfFreedom)
            Else
                logSeed = logTarget / (groups - 1.0)
            End If
            Dim minimumLog As Double = Math.Log(Double.Epsilon), maximumLog As Double = Math.Log(Double.MaxValue)
            logSeed = Math.Max(minimumLog, Math.Min(maximumLog, logSeed))
            Dim low As Double = logSeed, high As Double = logSeed
            Dim start As Probability = Mixture(logSeed, degreesOfFreedom, groups, upperTail, context)
            If Not start.Success OrElse Not context.Success Then Return Unavailable(context)
            Dim fLow As Double = RootResidual(start, logTarget, upperTail), fHigh As Double = fLow
            Dim eLow As Double = 1.01 * start.RelativeError, eHigh As Double = eLow
            If Math.Abs(fLow) <= 1.01 * start.RelativeError Then
                If CheckQuantile(logSeed, logTarget, degreesOfFreedom, groups, upperTail, context) Then
                    Return QuantileResult(logSeed, context)
                End If
                low -= LogTwo : high += LogTwo
                Dim lower As Probability = Mixture(low, degreesOfFreedom, groups, upperTail, context)
                Dim upper As Probability = Mixture(high, degreesOfFreedom, groups, upperTail, context)
                If Not lower.Success OrElse Not upper.Success OrElse Not context.Success Then Return Unavailable(context)
                fLow = RootResidual(lower, logTarget, upperTail) : fHigh = RootResidual(upper, logTarget, upperTail)
                eLow = 1.01 * lower.RelativeError : eHigh = 1.01 * upper.RelativeError
            End If
            Dim stepSize As Double = LogTwo, bracketed As Boolean = False

            For iteration As Integer = 0 To 63
                If fLow + eLow < 0.0 AndAlso fHigh - eHigh > 0.0 Then
                    bracketed = True
                    Exit For
                End If
                If fLow + eLow >= 0.0 Then
                    low = Math.Max(minimumLog, low - stepSize)
                    Dim probability As Probability = Mixture(low, degreesOfFreedom, groups, upperTail, context)
                    If Not probability.Success OrElse Not context.Success Then Return Unavailable(context)
                    fLow = RootResidual(probability, logTarget, upperTail)
                    eLow = 1.01 * probability.RelativeError
                    If Math.Abs(fLow) <= eLow AndAlso CheckQuantile(low, logTarget, degreesOfFreedom, groups, upperTail, context) Then
                        Return QuantileResult(low, context)
                    End If
                End If
                If fHigh - eHigh <= 0.0 Then
                    high = Math.Min(maximumLog, high + stepSize)
                    Dim probability As Probability = Mixture(high, degreesOfFreedom, groups, upperTail, context)
                    If Not probability.Success OrElse Not context.Success Then Return Unavailable(context)
                    fHigh = RootResidual(probability, logTarget, upperTail)
                    eHigh = 1.01 * probability.RelativeError
                    If Math.Abs(fHigh) <= eHigh AndAlso CheckQuantile(high, logTarget, degreesOfFreedom, groups, upperTail, context) Then
                        Return QuantileResult(high, context)
                    End If
                End If
                stepSize *= 1.5
            Next
            If Not bracketed Then Return Unavailable(context)
            Dim best As Double = high, bestResidual As Double = fHigh, other As Double = low, otherResidual As Double = fLow
            If Math.Abs(fLow) < Math.Abs(fHigh) Then
                best = low : bestResidual = fLow : other = high : otherResidual = fHigh
            End If
            For iteration As Integer = 0 To 99
                Dim candidate As Double = best - bestResidual * (best - other) / (bestResidual - otherResidual)
                If iteration Mod 4 = 3 OrElse Double.IsNaN(candidate) OrElse candidate <= low OrElse candidate >= high Then
                    candidate = low + (high - low) / 2.0
                End If
                If Math.Abs(bestResidual) < 0.001 Then context.UseStrictPrecision()
                Dim probability As Probability = Mixture(candidate, degreesOfFreedom, groups, upperTail, context)
                If Not probability.Success OrElse Not context.Success Then Return Unavailable(context)
                Dim residual As Double = RootResidual(probability, logTarget, upperTail)
                Dim errorEstimate As Double = probability.RelativeError * 1.01
                If Not context.StrictInversePhase AndAlso (Math.Abs(residual) < 0.001 OrElse Math.Abs(residual) <= 4.0 * errorEstimate) Then
                    context.UseStrictPrecision()
                    probability = Mixture(candidate, degreesOfFreedom, groups, upperTail, context)
                    If Not probability.Success OrElse Not context.Success Then Return Unavailable(context)
                    residual = RootResidual(probability, logTarget, upperTail)
                    errorEstimate = probability.RelativeError * 1.01
                End If
                Dim slope As Double = Math.Abs((fHigh - fLow) / (high - low))
                If Math.Abs(residual) <= Math.Max(4.0 * errorEstimate, 2.0 * InverseLogBudget * slope) Then
                    If CheckQuantile(candidate, logTarget, degreesOfFreedom, groups, upperTail, context) Then
                        Return QuantileResult(candidate, context)
                    End If
                End If
                If residual + errorEstimate < 0.0 Then
                    low = candidate : fLow = residual : eLow = errorEstimate
                ElseIf residual - errorEstimate > 0.0 Then
                    high = candidate : fHigh = residual : eHigh = errorEstimate
                Else
                    Return Unavailable(context)
                End If
                If Math.Abs(residual) < Math.Abs(bestResidual) Then
                    other = best : otherResidual = bestResidual : best = candidate : bestResidual = residual
                ElseIf Math.Abs(residual) < Math.Abs(otherResidual) Then
                    other = candidate : otherResidual = residual
                End If
                If high - low < InverseLogBudget Then
                    Dim midpoint As Double = low + (high - low) / 2.0
                    If CheckQuantile(midpoint, logTarget, degreesOfFreedom, groups, upperTail, context) Then Return QuantileResult(midpoint, context)
                    Return Unavailable(context)
                End If
            Next
            Return Unavailable(context)
        End Function

        Private Shared Function QuantileResult(logQ As Double, context As Context) As Result
            Dim value As Double = Math.Exp(logQ)
            If Not context.Success OrElse Double.IsInfinity(value) OrElse Double.IsNaN(value) OrElse value <= 0.0 Then Return Unavailable(context)
            Return New Result With {.Value = value, .LogProbability = Double.NaN,
                .EstimatedRelativeError = InverseLogBudget, .Evaluations = context.Evaluations, .Converged = True,
                .Quantized = value < MinimumNormal, .AbsoluteRoundingBound = Math.Max(Double.Epsilon, value * MachineEpsilon)}
        End Function
    End Class
End Namespace
