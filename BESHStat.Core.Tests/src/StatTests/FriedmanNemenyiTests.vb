Option Explicit On
Option Strict On
Imports BESHStatNG.Core.distributions
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.TestSupport
Imports I = BESHStatNG.Core.distributions.StudentizedRangeIntegration
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class FriedmanNemenyiTests
    Public Shared Function RangeRows() As IEnumerable(Of Object())
        Return ReadNemenyiReferenceRows("range").Select(Function(row) New Object() {row(0), CInt(ParseNemenyiReferenceNumber(row(1))), ParseNemenyiReferenceNumber(row(2)), ParseNemenyiReferenceNumber(row(3))})
    End Function

    <DataTestMethod, DynamicData(NameOf(RangeRows), DynamicDataSourceType.Method)>
    Public Sub InfiniteRangeMatchesIndependentIntegral(kind As String, k As Integer, input As Double, expected As Double)
        Dim result = If(kind = "critical", I.EvaluateCriticalValue(input, Double.PositiveInfinity, k), I.EvaluateProbability(input, Double.PositiveInfinity, k, True))
        Assert.IsTrue(result.Converged)
        Dim budget = If(kind = "critical", 0.0000001 + 0.000001 * Math.Abs(expected), 0.00000001 + 0.000001 * Math.Abs(expected))
        Assert.AreEqual(expected, result.Value, budget)
        If kind = "tail" AndAlso expected > 0 AndAlso expected <= 0.000001 Then
            Assert.IsTrue(result.Value > 0)
            Assert.IsTrue(Math.Abs(result.Value / expected - 1) <= 0.01)
        End If
        If kind = "critical" Then
            Dim upper = input <= 0.5
            Dim inverse = I.EvaluateProbability(result.Value, Double.PositiveInfinity, k, upper)
            Assert.IsTrue(inverse.Converged)
            Dim target = If(upper, input, 1 - input)
            Assert.IsTrue(Math.Abs(inverse.LogProbability - Math.Log(target)) < 0.000001)
        End If
    End Sub

    <DataTestMethod>
    <DataRow("worked", 0.05)> <DataRow("worked", 0.01)> <DataRow("missing", 0.05)> <DataRow("missing", 0.01)>
    <DataRow("identical", 0.05)> <DataRow("identical", 0.01)> <DataRow("equal", 0.05)> <DataRow("equal", 0.01)>
    <DataRow("four", 0.05)> <DataRow("four", 0.01)> <DataRow("mixed", 0.05)> <DataRow("mixed", 0.01)>
    Public Sub TypedPairsMatchIndependentBlockedReference(key As String, alpha As Double)
        Dim x = FriedmanInputMatrix(key), model As New Friedman(x, CreateTreatmentNames(x.GetLength(1)))
        model.compute()
        Dim result = model.Nemenyi(alpha)
        Assert.IsTrue(result.IsAvailable, result.Diagnostic)
        Assert.AreEqual(x.GetLength(0), result.BlockCount)
        Assert.AreEqual(x.GetLength(1), result.TreatmentCount)
        Assert.AreEqual(result.TreatmentCount * (result.TreatmentCount - 1) \ 2, result.Comparisons.Count)
        Dim expected = ReadNemenyiReferenceRows("pairs").Where(Function(row) row(0) = key AndAlso ParseNemenyiReferenceNumber(row(3)) = alpha).ToArray()
        Assert.AreEqual(expected.Length, result.Comparisons.Count)
        For index = 0 To expected.Length - 1
            Dim row = expected(index), pair = result.Comparisons(index)
            Assert.AreEqual(CInt(ParseNemenyiReferenceNumber(row(4))), pair.FirstTreatment.Ordinal)
            Assert.AreEqual(CInt(ParseNemenyiReferenceNumber(row(5))), pair.SecondTreatment.Ordinal)
            Assert.AreEqual(ParseNemenyiReferenceNumber(row(6)), pair.MeanRankDifference, 0.000000000001)
            Assert.AreEqual(ParseNemenyiReferenceNumber(row(7)), pair.Q, 0.000000000001)
            Assert.AreEqual(ParseNemenyiReferenceNumber(row(8)), pair.AdjustedPValue, 0.00000001 + 0.000001 * ParseNemenyiReferenceNumber(row(8)))
            If ParseNemenyiReferenceNumber(row(8)) <= 0.000001 Then Assert.IsTrue(Math.Abs(pair.AdjustedPValue / ParseNemenyiReferenceNumber(row(8)) - 1) < 0.01)
            Assert.AreEqual(ParseNemenyiReferenceNumber(row(9)), result.CriticalDifference.Value, 0.0000001 + 0.000001 * ParseNemenyiReferenceNumber(row(9)))
            Assert.AreEqual(ParseNemenyiReferenceNumber(row(10)), result.QCritical.Value, 0.0000001 + 0.000001 * ParseNemenyiReferenceNumber(row(10)))
            Assert.AreEqual(Boolean.Parse(row(11)), pair.Reject)
            Assert.IsFalse(pair.PValueDecisionDisagreement)
        Next
        CollectionAssert.AreEqual(FriedmanSumRankCases.ReferenceSums(x), result.Treatments.Select(Function(t) t.SumRank).ToArray())
        Assert.AreEqual(key <> "four" AndAlso key <> "equal", result.HasTies.Value)
        Assert.AreEqual(key = "identical", result.NoWithinBlockDiscrimination.Value)
        If key = "identical" Then Assert.IsFalse(result.LegacyOmnibusAvailable.Value)
        If key = "equal" OrElse key = "identical" Then
            Assert.IsTrue(result.Comparisons.All(Function(p) p.MeanRankDifference = 0 AndAlso p.AdjustedPValue = 1 AndAlso Not p.Reject))
        End If
    End Sub

    <DataTestMethod> <DataRow(2)> <DataRow(4)> <DataRow(10)> <DataRow(30)> <DataRow(100)> <DataRow(120)>
    Public Sub CDScalesWithAdmittedBlocksAndAlphaWithoutExtraAdjustment(blocks As Integer)
        Dim x(blocks - 1, 3) As Double
        For r = 0 To blocks - 1
            For c = 0 To 3
                x(r, c) = c + 1
            Next
        Next
        Dim model As New Friedman(x, CreateTreatmentNames(4))
        model.compute()
        Dim result = model.Nemenyi(0.05)
        Assert.IsTrue(result.IsAvailable, result.Diagnostic)
        Assert.AreEqual(3.633159574902633 * Math.Sqrt(20.0 / (12.0 * blocks)), result.CriticalDifference.Value, 0.0000001)
        Dim previous = 0.0
        For Each alpha In New Double() {0.1, 0.05, 0.01, 0.001}
            Dim current = model.Nemenyi(alpha)
            Assert.IsTrue(current.IsAvailable, current.Diagnostic)
            Assert.IsTrue(current.CriticalDifference.Value > previous)
            previous = current.CriticalDifference.Value
            CollectionAssert.AreEqual(result.Comparisons.Select(Function(p) p.AdjustedPValue).ToArray(), current.Comparisons.Select(Function(p) p.AdjustedPValue).ToArray())
        Next
        Dim ordered = result.Comparisons.OrderBy(Function(p) p.Q).ToArray()
        For index = 1 To ordered.Length - 1
            Assert.IsTrue(ordered(index).AdjustedPValue <= ordered(index - 1).AdjustedPValue)
        Next
    End Sub

    <TestMethod>
    Public Sub StrictDecisionEqualityAndNeighboringDoublesHaveNoEpsilon()
        Dim model As New Friedman(FriedmanInputMatrix("four"), CreateTreatmentNames(4))
        model.compute()
        Dim result = model.Nemenyi()
        Dim cd = result.CriticalDifference.Value
        Assert.IsFalse(FriedmanNemenyi.RejectFromCD(cd, cd))
        Assert.IsTrue(FriedmanNemenyi.RejectFromCD(Math.BitIncrement(cd), cd))
        Assert.IsFalse(FriedmanNemenyi.RejectFromCD(Math.BitDecrement(cd), cd))
        Dim below = I.EvaluateProbability(result.QCritical.Value * (1 - 0.000001), Double.PositiveInfinity, 4, True)
        Dim above = I.EvaluateProbability(result.QCritical.Value * (1 + 0.000001), Double.PositiveInfinity, 4, True)
        Assert.IsTrue(below.Value > result.Alpha AndAlso above.Value < result.Alpha)
    End Sub

    <TestMethod>
    Public Sub CloseBoundaryUsesCDAndReportsAnyPDecisionPrecisionDisagreement()
        Dim model As New Friedman(FriedmanInputMatrix("four"), CreateTreatmentNames(4))
        model.compute()
        Dim scale = Math.Sqrt(20.0 / 144.0)
        Dim alpha = I.EvaluateProbability(1.0 / scale, Double.PositiveInfinity, 4, True).Value
        Dim result = model.Nemenyi(alpha)
        Assert.IsTrue(result.IsAvailable, result.Diagnostic)
        Dim pair = result.Comparisons(0)
        Assert.AreEqual(pair.AbsoluteMeanRankDifference > result.CriticalDifference.Value, pair.Reject)
        Assert.AreEqual(pair.Reject <> (pair.AdjustedPValue < alpha), pair.PValueDecisionDisagreement)
        Assert.IsTrue(Math.Abs(Math.Log(result.CriticalDifference.Value)) <= result.QuantileRelativeUncertainty.Value)
        If pair.PValueDecisionDisagreement Then StringAssert.Contains(result.Diagnostic, "precision")
        Assert.IsTrue(result.LegacyOmnibusAvailable.Value)
    End Sub

    <TestMethod>
    Public Sub InvalidLabelShapeHasExplicitUnavailableIdentityStatus()
        Dim model As New Friedman(FriedmanInputMatrix("four"), {"short"})
        model.compute()
        Assert.AreEqual(FriedmanNemenyiStatus.InvalidTreatmentIdentities, model.Nemenyi().Status)
    End Sub

    <TestMethod>
    Public Sub PermutationDuplicateLabelsAndCapturedStateRemainIndependent()
        Dim x = FriedmanInputMatrix("worked"), names = {"same", "same", "C"}, model As New Friedman(x, names)
        Assert.AreEqual(FriedmanNemenyiStatus.RanksUnavailable, model.Nemenyi().Status)
        model.compute()
        Dim first = model.Nemenyi()
        names(0) = "changed"
        x(0, 0) = Double.NaN
        Assert.AreEqual("same", model.Nemenyi().Treatments(0).Label)
        Assert.AreEqual(8.5, first.Treatments(0).SumRank)
        Assert.AreEqual(3, first.Comparisons.Count)
        Assert.ThrowsException(Of NotSupportedException)(Sub() DirectCast(first.Treatments, IList(Of FriedmanNemenyiTreatment)).Clear())
        model.compute()
        Assert.AreEqual(FriedmanNemenyiStatus.RanksUnavailable, model.Nemenyi().Status)
        Assert.AreEqual(0, model.Nemenyi().Comparisons.Count)
        x(0, 0) = 1
        model.compute()
        Assert.IsTrue(model.Nemenyi().IsAvailable)
        Dim reordered(3, 2) As Double
        For r = 0 To 3
            For c = 0 To 2
                reordered(r, c) = x(r, 2 - c)
            Next
        Next
        Dim other As New Friedman(reordered, {"C", "same", "same"})
        other.compute()
        Dim reversed = other.Nemenyi()
        For Each pair In first.Comparisons
            Dim match = reversed.Comparisons.Single(Function(p) p.FirstTreatment.Ordinal = 4 - pair.SecondTreatment.Ordinal AndAlso p.SecondTreatment.Ordinal = 4 - pair.FirstTreatment.Ordinal)
            Assert.AreEqual(-pair.MeanRankDifference, match.MeanRankDifference)
            Assert.AreEqual(pair.AdjustedPValue, match.AdjustedPValue)
        Next
    End Sub

    <DataTestMethod> <DataRow("empty")> <DataRow("nan")> <DataRow("one")>
    Public Sub UnavailableNeverFabricatesPairPValuesOrCD(key As String)
        Dim x = FriedmanInputMatrix(key), model As New Friedman(x, CreateTreatmentNames(x.GetLength(1)))
        model.compute()
        Dim result = model.Nemenyi()
        Assert.IsFalse(result.IsAvailable)
        Assert.AreEqual(0, result.Comparisons.Count)
        Assert.IsFalse(result.CriticalDifference.HasValue)
        Assert.IsFalse(result.QCritical.HasValue)
    End Sub

    <DataTestMethod> <DataRow(2)> <DataRow(201)>
    Public Sub UnsupportedTreatmentCountsAreExplicit(k As Integer)
        Dim model As New Friedman(New Double(1, k - 1) {}, CreateTreatmentNames(k))
        model.compute()
        Dim result = model.Nemenyi()
        Assert.AreEqual(If(k = 2, FriedmanNemenyiStatus.InsufficientTreatments, FriedmanNemenyiStatus.UnsupportedTreatmentCount), result.Status)
        Assert.AreEqual(0, result.Comparisons.Count)
    End Sub

    <DataTestMethod> <DataRow(0.0)> <DataRow(1.0)> <DataRow(-0.1)> <DataRow(Double.NaN)> <DataRow(Double.PositiveInfinity)>
    Public Sub AlphaRetainsExistingFiniteOpenUnitContract(alpha As Double)
        Dim model As New Friedman(FriedmanInputMatrix("worked"), CreateTreatmentNames(3))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() model.Nemenyi(alpha))
    End Sub

    <TestMethod>
    Public Sub LargeKHasEveryUniquePairAndPerCallDuplicateTailReuse()
        Dim x(1, 199) As Double
        For r = 0 To 1
            For c = 0 To 199
                x(r, c) = c
            Next
        Next
        Dim watch = Diagnostics.Stopwatch.StartNew(), model As New Friedman(x, CreateTreatmentNames(200))
        model.compute()
        Dim result = model.Nemenyi(0.001)
        Assert.IsTrue(result.IsAvailable, result.Diagnostic)
        Assert.AreEqual(19900, result.Comparisons.Count)
        Assert.IsTrue(watch.Elapsed.TotalSeconds < 10, "Bounded k=200 case exceeded 10 seconds")
    End Sub

    <TestMethod>
    Public Sub NonrepresentableTailReturnsUnavailableAndCancellationPropagates()
        Dim x(999, 3) As Double
        For r = 0 To 999
            For c = 0 To 3
                x(r, c) = c
            Next
        Next
        Dim model As New Friedman(x, CreateTreatmentNames(4))
        model.compute()
        Dim result = model.Nemenyi()
        Assert.AreEqual(FriedmanNemenyiStatus.NumericalFailure, result.Status)
        Assert.AreEqual(0, result.Comparisons.Count)
        Dim saved = CoreServices.Regression.CancellationRequested
        Try
            CoreServices.Regression.CancellationRequested = Function() True
            Assert.ThrowsException(Of OperationCanceledException)(Sub() model.Nemenyi())
        Finally
            CoreServices.Regression.CancellationRequested = saved
        End Try
    End Sub
End Class
