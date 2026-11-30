Option Explicit On
Option Strict On
Imports BESHStatNG.Core.distributions

Imports System
Imports System.Linq
Imports System.Threading
Imports System.Reflection
Imports BESHStatNG, BESHStatNG.Core
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class KolmogorovSmirnov62Tests
    Private Shared Sub Near(expected As Double, actual As Double)
        Assert.IsFalse(Double.IsNaN(actual) OrElse Double.IsInfinity(actual))
        Assert.AreEqual(expected, actual, 2.0E-13 + 1.0E-12 * Math.Abs(expected))
    End Sub
    Private Shared Sub ProbabilityNear(expected As Double, actual As Double?)
        Assert.IsTrue(actual.HasValue, "Probability unexpectedly unavailable.")
        Assert.IsFalse(Double.IsNaN(actual.Value) OrElse Double.IsInfinity(actual.Value))
        Dim tolerance = If(expected > 0 AndAlso expected <= 1.0E-8, expected * 0.01, 1.0E-10 + 1.0E-8 * Math.Abs(expected))
        Assert.AreEqual(expected, actual.Value, tolerance)
    End Sub
    'Reflection keeps this exact same test linked into net48 without broadening
    'Core's friend-assembly/public API solely for a numerical test seam.
    Private Shared Function Survival(n As Integer, d As Double) As Double?
        Dim method = GetType(KolmogorovSmirnov62).GetMethod("SurvivalProbability", BindingFlags.NonPublic Or BindingFlags.Static)
        Dim result = method.Invoke(Nothing, New Object() {n, d, CancellationToken.None})
        If result Is Nothing Then Return Nothing
        Return CDbl(result)
    End Function
    <TestMethod>
    Public Sub MandatoryUniformRationalEndpointsAndBothDirections()
        Dim result = KolmogorovSmirnov62.Compute({0.1, 0.3, 0.8}, New FixedUniformCdf62(0, 1))
        Assert.IsTrue(result.StatisticAvailable AndAlso result.CalibrationAvailable AndAlso result.DecisionAvailable, result.Diagnostic)
        Assert.AreEqual(3, result.N)
        Near(11.0 / 30, result.DPlus) : Near(2.0 / 15, result.DMinus) : Near(11.0 / 30, result.D)
        Near(0.3, result.PositiveWitness.X) : Near(2.0 / 3, result.PositiveWitness.Empirical) : Near(0.3, result.PositiveWitness.Reference)
        Near(0.8, result.NegativeWitness.X) : Near(2.0 / 3, result.NegativeWitness.Empirical) : Near(0.8, result.NegativeWitness.Reference)
        Assert.AreEqual("+", result.PositiveWitness.Direction) : Assert.AreEqual("-", result.NegativeWitness.Direction)
        Assert.IsTrue(result.PositiveWitness.IsGlobalMaximum) : Assert.IsFalse(result.NegativeWitness.IsGlobalMaximum)
        CollectionAssert.AreEqual(New Integer() {2}, result.PositiveWitness.Ordinals)
        ProbabilityNear(0.6871111111111111, result.PValue)
        Dim second = KolmogorovSmirnov62.Compute({0.2, 0.6}, New FixedUniformCdf62(0, 1))
        Near(0.4, second.DPlus) : Near(0.2, second.DMinus) : ProbabilityNear(0.82, second.PValue)
        Dim equal = KolmogorovSmirnov62.Compute({0.25, 0.75}, New FixedUniformCdf62(0, 1))
        Near(0.25, equal.DPlus) : Near(0.25, equal.DMinus) : ProbabilityNear(1, equal.PValue)
        Assert.IsTrue(equal.PositiveWitness.IsGlobalMaximum AndAlso equal.NegativeWitness.IsGlobalMaximum)
        Near(0.25, equal.PositiveWitness.X) : Near(0.25, equal.NegativeWitness.X)
    End Sub
    <TestMethod>
    Public Sub TiesRetainBlockGeometryWithQualifiedLimitingProbability()
        Dim result = KolmogorovSmirnov62.Compute({0.1, 0.1, 0.8}, New FixedUniformCdf62(0, 1))
        Assert.IsTrue(result.StatisticAvailable AndAlso result.HasTies)
        Assert.IsTrue(result.CalibrationAvailable AndAlso result.DecisionAvailable)
        ProbabilityNear(0.29036608835762256, result.PValue)
        StringAssert.Contains(result.CalibrationMethod, "Approximate")
        StringAssert.Contains(result.Diagnostic, "unrounded continuous reference")
        StringAssert.Contains(result.Diagnostic, "small N")
        Near(17.0 / 30, result.DPlus) : Near(2.0 / 15, result.DMinus)
        Near(2.0 / 3, result.PositiveWitness.Empirical) : Near(0.1, result.PositiveWitness.Reference)
        CollectionAssert.AreEqual(New Integer() {1, 2}, result.PositiveWitness.Ordinals)
        StringAssert.Contains(result.Diagnostic, "ties")
        Dim constant = KolmogorovSmirnov62.Compute({7.0, 7.0, 7.0}, New FixedNormalCdf62(7, 2))
        Assert.IsTrue(constant.StatisticAvailable)
        Near(0.5, constant.DPlus) : Near(0.5, constant.DMinus)
        ProbabilityNear(0.44130555778619707, constant.PValue)
    End Sub
    <DataTestMethod> <DataRow(0.5)> <DataRow(0.01)> <DataRow(0.99)> <DataRow(0.123456789)>
    Public Sub SingleObservationHasAnalyticFiniteTail(x As Double)
        Dim result = KolmogorovSmirnov62.Compute({x}, New FixedUniformCdf62(0, 1))
        Near(Math.Max(x, 1 - x), result.D)
        ProbabilityNear(2 * (1 - result.D), result.PValue)
        Assert.IsTrue(result.CalibrationMethod.StartsWith("Finite-sample", StringComparison.Ordinal))
    End Sub
    <TestMethod>
    Public Sub ObservationsRequestsAndResultArraysAreIndependentSnapshots()
        Dim raw = New Double() {0.8, 0.1, 0.3}
        Dim request As New KsRequest62(raw, New FixedUniformCdf62(0, 1), 0.05)
        raw(0) = 99
        Dim requested = request.Values : requested(1) = 55
        Dim result = KolmogorovSmirnov62.Compute(request)
        CollectionAssert.AreEqual(New Double() {0.8, 0.1, 0.3}, result.OriginalValues)
        CollectionAssert.AreEqual(New Double() {0.1, 0.3, 0.8}, result.SortedValues)
        CollectionAssert.AreEqual(New Integer() {2, 3, 1}, result.SortedOrdinals)
        Dim copy = result.SortedValues : copy(0) = 9
        copy = result.CdfValues : copy(1) = 9
        Dim ordinals = result.PositiveWitness.Ordinals : ordinals(0) = 999
        Near(0.1, result.SortedValues(0)) : Near(0.3, result.CdfValues(1))
        CollectionAssert.AreEqual(New Integer() {3}, result.PositiveWitness.Ordinals)
        ProbabilityNear(result.PValue.Value, KolmogorovSmirnov62.Compute(request).PValue)
    End Sub
    <TestMethod>
    Public Sub ReflectionPermutationAndNearEqualMaximaDoNotUseAnEpsilon()
        Dim values = New Double() {0.1, 0.3, 0.8}
        Dim original = KolmogorovSmirnov62.Compute(values, New FixedUniformCdf62(0, 1))
        Dim reflected = KolmogorovSmirnov62.Compute(values.Select(Function(x) 1 - x).ToArray(), New FixedUniformCdf62(0, 1))
        Near(original.DPlus, reflected.DMinus) : Near(original.DMinus, reflected.DPlus)
        Near(original.D, reflected.D) : ProbabilityNear(original.PValue.Value, reflected.PValue)
        Dim permuted = KolmogorovSmirnov62.Compute(values.Reverse().ToArray(), New FixedUniformCdf62(0, 1))
        Assert.AreEqual(original.D, permuted.D)
        Dim nearEqual = KolmogorovSmirnov62.Compute({0.250000000001, 0.75}, New FixedUniformCdf62(0, 1))
        Assert.IsTrue(nearEqual.DMinus > nearEqual.DPlus)
        Assert.IsTrue(nearEqual.NegativeWitness.IsGlobalMaximum)
        Assert.IsFalse(nearEqual.PositiveWitness.IsGlobalMaximum)
    End Sub
    <TestMethod>
    Public Sub FixedNormalParametersAndScaleAreNotFittedFromTheSample()
        'Python NormalDist inverse-quantile observations; actual base R 4.5.1
        'ks.test(...,"pnorm",mean=0,sd=1,exact=TRUE) reference is retained.
        Dim values = New Double() {-1.0815515655446004, -0.3244005127080409, 0.2, 0.7244005127080408, 1.4815515655446003}
        Dim result = KolmogorovSmirnov62.Compute(values, New FixedNormalCdf62(0, 1))
        Near(0.0692298273217775, result.DPlus) : Near(0.179259709439103, result.DMinus)
        ProbabilityNear(0.987988600720653, result.PValue)
        Dim transformed = KolmogorovSmirnov62.Compute(values.Select(Function(x) 123.0 + 7 * x).ToArray(), New FixedNormalCdf62(123, 7))
        Near(result.D, transformed.D) : ProbabilityNear(result.PValue.Value, transformed.PValue)
        Dim different = KolmogorovSmirnov62.Compute(values, New FixedNormalCdf62(3, 0.5))
        Assert.IsTrue(Math.Abs(different.D - result.D) > 0.5)
        Assert.AreEqual(0.0, result.Mean.Value) : Assert.AreEqual(1.0, result.StandardDeviation.Value)
        Dim statistic = KolmogorovSmirnov62.ComputeStatistic(values, New FixedNormalCdf62(0, 1))
        Assert.IsTrue(statistic.StatisticAvailable)
        Assert.IsFalse(statistic.CalibrationAvailable OrElse statistic.DecisionAvailable)
        Near(result.D, statistic.D)
    End Sub
    <DataTestMethod>
    <DataRow(20, 0.35, 0.010754963444390508)>
    <DataRow(50, 0.45, 9.261187857225947E-10)>
    <DataRow(99, 0.2, 0.0006018712428205788)>
    <DataRow(99, 0.35, 2.400153690796317E-11)>
    <DataRow(99, 0.4, 8.293459749662778E-15)>
    <DataRow(99, 0.45, 8.149387765993137E-19)>
    <DataRow(99, 0.49, 1.9222472248029368E-22)>
    <DataRow(99, 0.499999, 2.0662634068272693E-23)>
    Public Sub FiniteMatrixComplementMatchesIndependentDecimal70(n As Integer, d As Double, probability As Double)
        'Published MTW equations independently evaluated with Python Decimal70.
        'R's 1-CDF cancellation is not used as a tiny-tail precision oracle.
        ProbabilityNear(probability, Survival(n, d))
    End Sub
    <TestMethod>
    Public Sub DirectDisjointTailsAndRepresentationalUnderflowAreDistinct()
        ProbabilityNear(2.065796492794568E-23, Survival(99, 0.5))
        ProbabilityNear(2.392395040880042E-10, Survival(20, 0.7))
        ProbabilityNear(0.00064, Survival(5, 0.8))
        Dim tiny = Survival(99, 0.999)
        Assert.IsTrue(tiny.HasValue AndAlso tiny.Value > 0)
        ProbabilityNear(2.0E-297, tiny)
        Assert.IsFalse(Survival(99, 0.9999).HasValue)
        Assert.IsFalse(Survival(10000, 0.5).HasValue)
        ProbabilityNear(0, Survival(99, 1)) 'Genuine exact support, not underflow.
        Dim outside = KolmogorovSmirnov62.Compute({2.0, 3.0}, New FixedUniformCdf62(0, 1))
        ProbabilityNear(0, outside.PValue)
        Dim saturated = KolmogorovSmirnov62.Compute({100.0, 101.0}, New FixedNormalCdf62(0, 1))
        Assert.IsTrue(saturated.StatisticAvailable)
        Assert.IsFalse(saturated.CalibrationAvailable OrElse saturated.DecisionAvailable)
        StringAssert.Contains(saturated.Diagnostic, "saturated")
    End Sub
    <TestMethod>
    Public Sub ExactCutoffAndAsymptoticLawAreLabeledAndComparedSeparately()
        Dim exactValues = Enumerable.Range(0, 99).Select(Function(i) Math.Pow((i + 0.5) / 99, 1.7)).ToArray()
        Dim asymValues = Enumerable.Range(0, 100).Select(Function(i) Math.Pow((i + 0.5) / 100, 1.7)).ToArray()
        Dim exact = KolmogorovSmirnov62.Compute(exactValues, New FixedUniformCdf62(0, 1))
        Dim asym = KolmogorovSmirnov62.Compute(asymValues, New FixedUniformCdf62(0, 1))
        ProbabilityNear(0.000707588038138751, exact.PValue)
        ProbabilityNear(0.000790664073857272, asym.PValue)
        StringAssert.Contains(exact.CalibrationMethod, "Finite-sample exact")
        StringAssert.Contains(asym.CalibrationMethod, "Asymptotic")
        ProbabilityNear(2.532833109818835E-14, Survival(100, 0.4))
        ProbabilityNear(2.767793053473475E-87, Survival(100, 1))
        ProbabilityNear(1, Survival(100, 0.005))
        'The exact n=100 reference is deliberately NOT the limiting expectation.
        Assert.IsTrue(Math.Abs(asym.PValue.Value - 0.000656917655782685) > 1.0E-5)
    End Sub
    <TestMethod>
    Public Sub AlphaEqualityInvalidBoundsAndNormalExtremeScale()
        Dim values = New Double() {0.1, 0.3, 0.8}, null As New FixedUniformCdf62(0, 1)
        Dim result = KolmogorovSmirnov62.Compute(values, null)
        Assert.IsTrue(KolmogorovSmirnov62.Compute(values, null, result.PValue.Value).Reject.Value)
        Assert.IsFalse(KolmogorovSmirnov62.Compute(values, null, Double.Epsilon).Reject.Value)
        For Each alpha In {0.0, 1.0, Double.NaN, Double.PositiveInfinity}
            Assert.IsFalse(KolmogorovSmirnov62.Compute(values, null, alpha).StatisticAvailable)
        Next
        Dim huge = New FixedNormalCdf62(-Double.MaxValue, Double.MaxValue)
        Near(Global.BESHStatNG.Core.distributions.PNorm(2), huge.Evaluate(Double.MaxValue))
        Near(0.5, New FixedUniformCdf62(-Double.MaxValue, Double.MaxValue).Evaluate(0))
        Assert.IsFalse(KolmogorovSmirnov62.Compute({1.0}, New FixedNormalCdf62(0, 0)).StatisticAvailable)
        Assert.IsFalse(KolmogorovSmirnov62.Compute({1.0}, New FixedNormalCdf62(Double.NaN, 1)).StatisticAvailable)
        Assert.IsFalse(KolmogorovSmirnov62.Compute({1.0}, New FixedUniformCdf62(1, 1)).StatisticAvailable)
    End Sub
    Private Class DeclaredCdf
        Implements IFixedContinuousCdf62
        Friend Mode As String = "valid", Count As Integer, Work As Action
        Public ReadOnly Property Identity As String Implements IFixedContinuousCdf62.Identity
            Get
                Return "Externally declared fixed continuous test CDF"
            End Get
        End Property
        Public ReadOnly Property ParameterDescription As String Implements IFixedContinuousCdf62.ParameterDescription
            Get
                Return "No sample fitting"
            End Get
        End Property
        Public ReadOnly Property Provenance As String Implements IFixedContinuousCdf62.Provenance
            Get
                Return "Independent synthetic fixture; continuity is an attestation, not proved by observed points."
            End Get
        End Property
        Public ReadOnly Property IsContinuous As Boolean Implements IFixedContinuousCdf62.IsContinuous
            Get
                Return Mode <> "discrete"
            End Get
        End Property
        Public Function Evaluate(x As Double) As Double Implements IFixedContinuousCdf62.Evaluate
            Count += 1 : Work?.Invoke()
            Select Case Mode
                Case "nonmonotone" : Return 1 - x
                Case "nonfinite" : Return Double.NaN
                Case "out-of-range" : Return 2
                Case "inconsistent" : Return Count / 10.0
                Case "throw" : Throw New InvalidOperationException("fixture evaluator failure")
                Case Else : Return x
            End Select
        End Function
    End Class
    <DataTestMethod>
    <DataRow("nonmonotone")> <DataRow("nonfinite")> <DataRow("out-of-range")>
    <DataRow("inconsistent")> <DataRow("discrete")> <DataRow("throw")>
    Public Sub InvalidOrUnsupportedDeclaredCdfNeverProducesPartialInference(mode As String)
        Dim result = KolmogorovSmirnov62.Compute({0.1, 0.1, 0.8}, New DeclaredCdf With {.Mode = mode})
        Assert.IsFalse(result.StatisticAvailable OrElse result.CalibrationAvailable OrElse result.DecisionAvailable)
        Assert.IsFalse(result.PValue.HasValue OrElse result.Reject.HasValue)
        Assert.IsFalse(String.IsNullOrWhiteSpace(result.Diagnostic))
    End Sub
    <TestMethod>
    Public Sub InvalidObservationsCapsCancellationAndGeneralContract()
        For Each values In {Nothing, Array.Empty(Of Double)(), New Double() {Double.NaN}, New Double() {Double.PositiveInfinity}, New Double(10000) {}}
            Assert.IsFalse(KolmogorovSmirnov62.Compute(values, New FixedUniformCdf62(0, 1)).StatisticAvailable)
        Next
        Dim cdf As New DeclaredCdf
        Dim valid = KolmogorovSmirnov62.Compute({0.1, 0.3, 0.8}, cdf)
        Assert.IsTrue(valid.CalibrationAvailable) : Assert.AreEqual(3, cdf.Count)
        ProbabilityNear(0.6871111111111111, valid.PValue)
        Using source As New CancellationTokenSource
            source.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(Sub() KolmogorovSmirnov62.Compute({0.1}, New FixedUniformCdf62(0, 1), cancellation:=source.Token))
            Assert.ThrowsException(Of OperationCanceledException)(Sub() KolmogorovSmirnov62.Compute(DirectCast(Nothing, KsRequest62), source.Token))
        End Using
        Using source As New CancellationTokenSource
            Dim callback As New DeclaredCdf With {.Work = Sub() source.Cancel()}
            Assert.ThrowsException(Of OperationCanceledException)(Sub() KolmogorovSmirnov62.Compute({0.1, 0.3, 0.8}, callback, cancellation:=source.Token))
        End Using
    End Sub
    <DataTestMethod> <DataRow(99)> <DataRow(100)>
    Public Sub TiedSmallAndLargeNAlwaysUseLimitWhileUntiedBranchIsUnchanged(n As Integer)
        Dim tied = KolmogorovSmirnov62.Compute(Enumerable.Repeat(0.01, n).ToArray(), New FixedUniformCdf62(0, 1))
        Assert.IsTrue(tied.HasTies AndAlso tied.CalibrationAvailable)
        ProbabilityNear(If(n=99,1.0517915960323548E-84,1.4812407557735072E-85),tied.PValue)
        StringAssert.Contains(tied.CalibrationMethod,"continuous Kolmogorov limit; ties")
        Dim untied=KolmogorovSmirnov62.Compute(Enumerable.Range(0,n).Select(Function(i) (i+0.5)/n).ToArray(),New FixedUniformCdf62(0,1))
        StringAssert.Contains(untied.CalibrationMethod,If(n=99,"Finite-sample exact","Asymptotic"))
        Assert.IsFalse(untied.HasTies)
    End Sub
    <TestMethod>
    Public Sub TiedGuardsStatisticOnlyTinyTailAndStoredAlphaStayDistinct()
        Dim values As Double()={0.1,0.1,0.8},cdf As New FixedUniformCdf62(0,1)
        Dim first=KolmogorovSmirnov62.Compute(values,cdf)
        Assert.IsTrue(KolmogorovSmirnov62.Compute(values,cdf,first.PValue.Value).Reject.Value)
        Assert.IsFalse(KolmogorovSmirnov62.Compute(values,cdf,first.PValue.Value*(1-1.0E-15)).Reject.Value)
        Dim statistic=KolmogorovSmirnov62.ComputeStatistic(values,cdf)
        Assert.IsFalse(statistic.PValue.HasValue OrElse statistic.DecisionAvailable)
        Assert.AreEqual(first.D,statistic.D)
        CollectionAssert.AreEqual(first.PositiveWitness.Ordinals,statistic.PositiveWitness.Ordinals)
        Dim saturated=KolmogorovSmirnov62.Compute({100.0,100.0,101.0},New FixedNormalCdf62(0,1))
        Assert.IsTrue(saturated.StatisticAvailable AndAlso saturated.HasTies)
        Assert.IsFalse(saturated.PValue.HasValue OrElse saturated.Reject.HasValue)
        StringAssert.Contains(saturated.Diagnostic,"saturated") : StringAssert.Contains(saturated.Diagnostic,"ties")
        Dim unresolved=KolmogorovSmirnov62.Compute(Enumerable.Repeat(0.001,10000).ToArray(),cdf)
        Assert.IsTrue(unresolved.StatisticAvailable AndAlso unresolved.HasTies)
        Assert.IsFalse(unresolved.PValue.HasValue OrElse unresolved.Reject.HasValue)
        Assert.AreEqual("Unavailable",unresolved.CalibrationMethod)
        StringAssert.Contains(unresolved.Diagnostic,"unresolved") : StringAssert.Contains(unresolved.Diagnostic,"ties")
        For Each alpha In {0.0,1.0,Double.NaN,Double.PositiveInfinity}
            Assert.IsFalse(KolmogorovSmirnov62.Compute(values,cdf,alpha).StatisticAvailable)
        Next
        Assert.ThrowsException(Of OperationCanceledException)(Sub() KolmogorovSmirnov62.Compute(values,cdf,cancellation:=New CancellationToken(True)))
    End Sub
End Class
