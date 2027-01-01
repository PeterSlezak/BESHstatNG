Option Strict On

Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class StepwiseBlockTests
    <TestMethod>
    Public Sub FactorialBlocksAndFitBudget()
        Dim pair = Factorial(False)
        Dim triple = Factorial(True)
        CheckAic(pair, 464.0R, 64.0R, 5, 103.2827663423R, 77.5867428405R)
        CheckAic(triple, 464.0R, 64.0R, 9, 103.2827663423R, 85.5867428405R)
        CheckJointF(pair, 3, 25.0R, 0.00001896207R)
        CheckJointF(triple, 7, 50.0R / 7.0R, 0.00634704R)

        Dim complete = RunLinear(pair, New StepwiseOptions(StepwiseDirection.Forward, True, fitBudget:=4, fullTrace:=True))
        Assert.IsTrue(complete.Complete)
        Assert.AreEqual(4, complete.FitAttempts)
        Assert.AreEqual(2, complete.Path.Count)
        CollectionAssert.AreEqual({"A", "B", "A:B"}, complete.Path.Last().AddedTerms.ToArray())
        CollectionAssert.AreEqual({"A", "B", "A:B"}, complete.Trace.Where(Function(move) move.Term IsNot Nothing).
            Select(Function(move) move.Term).ToArray())
        Dim shortRun = RunLinear(pair, New StepwiseOptions(StepwiseDirection.Forward, True, fitBudget:=3))
        Assert.AreEqual(StepwiseStop.FitBudget, shortRun.StopReason)
        Assert.AreEqual(3, shortRun.FitAttempts)
        Assert.AreEqual(1, shortRun.Path.Count)
    End Sub

    <TestMethod>
    Public Sub QuadraticBlockAndScoreCriteria()
        Dim quadratic = Powers(False)
        CheckAic(quadratic, 514.0R, 10.0R, 4, 125.6873611662R, 50.8945977170R)
        CheckJointF(quadratic, 2, 428.4R)
        Dim cubic = Powers(True)
        For Each criterion In {StepwiseCriterion.Bic, StepwiseCriterion.Aicc, StepwiseCriterion.AdjustedRSquared, StepwiseCriterion.CustomPenalty}
            Dim result = RunLinear(cubic, New StepwiseOptions(StepwiseDirection.Forward, True, criterion, penalty:=3.0R))
            Assert.IsTrue(result.Complete, criterion.ToString())
            CollectionAssert.AreEqual({"X", "X^2", "X^3"}, result.Path.Last().AddedTerms.ToArray())
            Dim logRatio = 20.0R * Math.Log(10.0R / 1450.0R)
            Dim expected As Double
            Select Case criterion
                Case StepwiseCriterion.Bic
                    expected = logRatio + 3.0R * Math.Log(20.0R)
                Case StepwiseCriterion.Aicc
                    expected = logRatio + 6.0R + 60.0R / 14.0R - 12.0R / 17.0R
                Case StepwiseCriterion.AdjustedRSquared
                    expected = 1.0R - (10.0R / 1450.0R) * 19.0R / 16.0R
                Case Else
                    expected = logRatio + 9.0R
            End Select
            Assert.AreEqual(expected, result.Path.Last().Difference, 1.0E-9R, criterion.ToString())
        Next
    End Sub

    <TestMethod>
    Public Sub ProtectedAndCustomStartsAndWeightedJointTest()
        Dim pair = Factorial(False)
        Dim chosen = RunLinear(pair, New StepwiseOptions(StepwiseDirection.Forward, True, StepwiseCriterion.Threshold, forced:={"A"}))
        CollectionAssert.AreEqual({"B", "A:B"}, chosen.Path.Last().AddedTerms.ToArray())
        Assert.AreEqual(2, chosen.Path.Last().Degrees)
        Assert.AreEqual(37.5R, chosen.Path.Last().Statistic, 1.0E-10R)

        Dim weights = Enumerable.Range(0, 16).Select(Function(row) If((row And 8) = 0, 1.0R, 3.0R)).ToArray()
        Dim weighted = RunLinear(pair, New StepwiseOptions(StepwiseDirection.Both, True, StepwiseCriterion.Threshold,
            forced:={"A"}, start:={"A"}, fullTrace:=True), weights)
        Assert.IsTrue(weighted.Complete)
        Assert.AreEqual(37.5R, weighted.Path.Last().Statistic, 1.0E-10R)
        Assert.IsTrue(weighted.Trace.Any(Function(move) move.Term = "A" AndAlso move.Reason = "Protected term."))
        Assert.IsTrue(weighted.Trace.Any(Function(move) move.Term = "B" AndAlso move.Reason = "Required by a retained term."))

        Dim opts As New StepwiseOptions(StepwiseDirection.Both, True)
        CollectionAssert.AreEqual({"A", "B", "A:B"}, StepwiseSearch.InitialTerms(pair.Terms, True, opts))
        Assert.ThrowsException(Of ArgumentException)(Sub() StepwiseSearch.InitialTerms(pair.Terms, False, opts))
        Assert.ThrowsException(Of ArgumentException)(Sub() StepwiseSearch.InitialTerms(pair.Terms, True,
            New StepwiseOptions(StepwiseDirection.Forward, True, start:={"A:B"})))
        Assert.ThrowsException(Of ArgumentException)(Sub() StepwiseSearch.InitialTerms({pair.Terms.Last()}, True, opts))
        Assert.ThrowsException(Of ArgumentException)(Sub()
            Dim invalid As New StepwiseOptions(StepwiseDirection.Backward, True)
        End Sub)
    End Sub

    <TestMethod>
    Public Sub SingletonCompetitionCacheAndCancellation()
        Dim pair = Factorial(False, 10.0R)
        Dim selected = RunLinear(pair, New StepwiseOptions(StepwiseDirection.Both, True, start:=Array.Empty(Of String)()))
        Assert.IsTrue(selected.Complete)
        Assert.AreEqual("C", selected.Path(1).Term)
        Assert.IsTrue(selected.CacheHits > 0)
        Assert.AreEqual("A:B", selected.Path(2).Term)

        Using source As New CancellationTokenSource
            Assert.ThrowsException(Of OperationCanceledException)(Sub() StepwiseSearch.Run(pair.Terms, True,
                New StepwiseOptions(StepwiseDirection.Forward, True),
                Function(ids) As RegressionFitEvaluation
                    If ids.Contains("A:B") Then source.Cancel()
                    Return LinearFit(pair, ids, Nothing)
                End Function, source.Token))
        End Using
    End Sub

    <TestMethod>
    Public Sub BernoulliJointLikelihoodRatioAndSeparatedBlock()
        Dim terms = {New StepwiseTerm("A", {}), New StepwiseTerm("B", {}), New StepwiseTerm("A:B", {"A", "B"})}
        Dim spec As New StepwiseOptions(StepwiseDirection.Forward, True, StepwiseCriterion.Threshold, fullTrace:=True)
        Dim regular = StepwiseSearch.Run(terms, True, spec, Function(ids) BernoulliFit(ids, False))
        Assert.IsTrue(regular.Complete)
        Assert.AreEqual(3, regular.Path.Last().Degrees)
        Assert.AreEqual(2.0R * (32.0R * Math.Log(0.8R) + 8.0R * Math.Log(0.2R) - 40.0R * Math.Log(0.5R)),
                        regular.Path.Last().Statistic, 1.0E-9R)
        Dim separated = StepwiseSearch.Run(terms, True, spec, Function(ids) BernoulliFit(ids, True))
        Assert.AreEqual(StepwiseStop.IncompleteNeighborhood, separated.StopReason)
        Assert.AreEqual(1, separated.Path.Count)
        Assert.IsNotNull(separated.Trace.Last().Reason)
    End Sub

    <TestMethod>
    Public Sub AiccOutsideDomainAndTieUseTheOrdinaryNeighborhoodRules()
        Dim terms = {New StepwiseTerm("B", {}), New StepwiseTerm("A", {}), New StepwiseTerm("A:B", {"A", "B"})}
        Dim spec As New StepwiseOptions(StepwiseDirection.Forward, True, StepwiseCriterion.Aicc, fullTrace:=True)
        Dim fallback = StepwiseSearch.Run(terms, True, spec,
            Function(ids) New RegressionFitEvaluation(6, ids.Count + 1, ids.Count + 2, If(ids.Count = 0, -30.0R, -20.0R)))
        Assert.IsTrue(fallback.Complete)
        Assert.AreEqual("B", fallback.Path(1).Term)
        Assert.AreEqual("AICc requires n > K + 1.", fallback.Trace.Single(Function(move) move.StepNumber = 1 AndAlso move.Term = "A:B").Reason)
        Dim changedCohort = StepwiseSearch.Run(terms, True, spec,
            Function(ids) New RegressionFitEvaluation(If(ids.Count = 3, 5, 6), ids.Count + 1, ids.Count + 2,
                                                     If(ids.Count = 0, -30.0R, -20.0R)))
        Assert.AreEqual(StepwiseStop.IncompleteNeighborhood, changedCohort.StopReason)
    End Sub

    Private Shared Sub CheckAic(data As Fixture, initialRss As Double, finalRss As Double, finalK As Integer,
                                initialAic As Double, finalAic As Double)
        Dim legacy = RunLinear(data, New StepwiseOptions(StepwiseDirection.Forward))
        Assert.IsTrue(legacy.Complete)
        Assert.AreEqual(1, legacy.Path.Count)
        Assert.AreEqual(2, legacy.Path(0).Fit.ParameterCount)
        Assert.AreEqual(initialAic, legacy.Path(0).Score, 1.0E-9R)
        Assert.AreEqual(initialRss, Math.Exp(legacy.Path(0).Fit.LogResidualSum), 1.0E-8R)
        Dim block = RunLinear(data, New StepwiseOptions(StepwiseDirection.Forward, True))
        Assert.IsTrue(block.Complete)
        Assert.AreEqual(2, block.Path.Count)
        Dim move = block.Path(1)
        Assert.AreEqual(finalK, move.Fit.ParameterCount)
        Assert.AreEqual(finalRss, Math.Exp(move.Fit.LogResidualSum), 1.0E-9R)
        Assert.AreEqual(finalAic, move.Score, 1.0E-9R)
        Assert.AreEqual(data.Terms.Last().Id, move.Term)
        CollectionAssert.AreEqual(data.Terms.Select(Function(term) term.Id).ToArray(), move.AddedTerms.ToArray())
    End Sub

    Private Shared Sub CheckJointF(data As Fixture, expectedDf As Integer, expectedF As Double, Optional expectedP As Double = Double.NaN)
        Dim block = RunLinear(data, New StepwiseOptions(StepwiseDirection.Forward, True, StepwiseCriterion.Threshold))
        Assert.IsTrue(block.Complete)
        Dim move = block.Path(1)
        Assert.AreEqual(expectedDf, move.Degrees)
        Assert.AreEqual(expectedF, move.Statistic, 1.0E-9R)
        If Not Double.IsNaN(expectedP) Then Assert.AreEqual(expectedP, move.Probability, 1.0E-8R)
    End Sub

    Private Shared Function RunLinear(data As Fixture, spec As StepwiseOptions, Optional weights As Double() = Nothing) As StepwiseResult
        Return StepwiseSearch.Run(data.Terms, True, spec, Function(ids) LinearFit(data, ids, weights))
    End Function

    Private Shared Function LinearFit(data As Fixture, ids As IReadOnlyList(Of String), weights As Double()) As RegressionFitEvaluation
        Dim fit As New LinearModel()
        fit.Data(data.Matrix(ids), {"Y"}.Concat(ids).ToArray(), weights:=weights)
        Return fit.FitForEvaluation(True)
    End Function

    Private Shared Function BernoulliFit(ids As IReadOnlyList(Of String), separated As Boolean) As RegressionFitEvaluation
        Dim data(39, ids.Count) As Double
        For row As Integer = 0 To 39
            Dim a = If((row \ 10 And 1) = 0, -1.0R, 1.0R)
            Dim b = If((row \ 10 And 2) = 0, -1.0R, 1.0R)
            Dim count = If(a * b = 1.0R, If(separated, 10, 8), If(separated, 0, 2))
            data(row, 0) = If(row Mod 10 < count, 1.0R, 0.0R)
            For col As Integer = 0 To ids.Count - 1
                data(row, col + 1) = If(ids(col) = "A", a, If(ids(col) = "B", b, a * b))
            Next
        Next
        Dim fit As New GLM(New Binomial(), New Logit())
        fit.setVarNames({"Y"}.Concat(ids).ToArray())
        fit.data(data)
        Return fit.FitForEvaluation(True)
    End Function

    Private Shared Function Factorial(triple As Boolean, Optional competitor As Double = 0.0R) As Fixture
        Dim terms As New List(Of StepwiseTerm) From {New StepwiseTerm("A", {}), New StepwiseTerm("B", {})}
        If triple OrElse competitor <> 0.0R Then terms.Add(New StepwiseTerm("C", {}))
        terms.Add(New StepwiseTerm("A:B", {"A", "B"}))
        If triple Then
            terms.Add(New StepwiseTerm("A:C", {"A", "C"}))
            terms.Add(New StepwiseTerm("B:C", {"B", "C"}))
            terms.Add(New StepwiseTerm("A:B:C", {"A:B", "A:C", "B:C"}))
        End If
        Dim rows As New List(Of Dictionary(Of String, Double))
        For row As Integer = 0 To 15
            Dim a = If((row And 1) = 0, -1.0R, 1.0R)
            Dim b = If((row And 2) = 0, -1.0R, 1.0R)
            Dim c = If((row And 4) = 0, -1.0R, 1.0R)
            Dim d = If((row And 8) = 0, -1.0R, 1.0R)
            Dim y = If(triple, 100 + 5 * a * b * c + 2 * d, 100 + 5 * a * b + 2 * c)
            If competitor <> 0.0R Then y = 100 + 5 * a * b + competitor * c + 2 * d
            rows.Add(New Dictionary(Of String, Double) From {
                {"Y", y}, {"A", a}, {"B", b}, {"C", c},
                {"A:B", a * b}, {"A:C", a * c}, {"B:C", b * c}, {"A:B:C", a * b * c}})
        Next
        Return New Fixture(terms.ToArray(), rows)
    End Function

    Private Shared Function Powers(cubic As Boolean) As Fixture
        Dim terms As New List(Of StepwiseTerm) From {New StepwiseTerm("X", {}), New StepwiseTerm("X^2", {"X"})}
        If cubic Then terms.Add(New StepwiseTerm("X^3", {"X^2"}))
        Dim rows As New List(Of Dictionary(Of String, Double))
        For x As Integer = -2 To 2
            For Each noise As Integer In {-1, 0, 1, 0}
                ' x^3 - 3.4 x is orthogonal to the linear and quadratic terms.
                Dim y = 30 + If(cubic, 5 * (x * x * x - 3.4R * x), 3 * x * x) + noise
                rows.Add(New Dictionary(Of String, Double) From {{"Y", y}, {"X", x}, {"X^2", x * x}, {"X^3", x * x * x}})
            Next
        Next
        Return New Fixture(terms.ToArray(), rows)
    End Function

    Private NotInheritable Class Fixture
        Friend Sub New(terms As StepwiseTerm(), rows As List(Of Dictionary(Of String, Double)))
            Me.Terms = terms
            Me.rows = rows
        End Sub

        Friend ReadOnly Terms As StepwiseTerm()
        Private ReadOnly rows As List(Of Dictionary(Of String, Double))

        Friend Function Matrix(ids As IReadOnlyList(Of String)) As Double(,)
            Dim result(rows.Count - 1, ids.Count) As Double
            For row As Integer = 0 To rows.Count - 1
                result(row, 0) = rows(row)("Y")
                For col As Integer = 0 To ids.Count - 1
                    result(row, col + 1) = rows(row)(ids(col))
                Next
            Next
            Return result
        End Function
    End Class
End Class
