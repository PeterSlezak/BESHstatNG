Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core.Nca
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class NcaTerminalQualificationTests
    <TestMethod>
    Public Sub SymmetricTerminalWindowRefusesAutomaticDecline()
        VerifySymmetricWindow(Nothing)
    End Sub

    <TestMethod>
    Public Sub SymmetricTerminalWindowRefusesManualDecline()
        VerifySymmetricWindow({4, 5, 6})
    End Sub

    <TestMethod>
    Public Sub AutomaticSearchContinuesPastUnresolvedWindow()
        Dim result = NcaEngine.Run(Profile({0, 1, 2, 4, 5, 6}, {0, 8, 4, 1, 3, 1}),
                                   New NcaOptions With {.Dose = 40, .Integration = NcaIntegration.Linear})
        Assert.AreEqual(2, result.Terminal.CandidateCount)
        Assert.AreEqual("unresolved-terminal-decline", result.Terminal.Candidates(0).Status)
        Assert.AreEqual("available", result.Terminal.Status)
        CollectionAssert.AreEqual({4, 5, 6, 7}, result.Terminal.Rows.ToArray())
    End Sub

    <TestMethod>
    Public Sub FlatAndRisingTerminalWindowsRemainIneligible()
        Dim times As Double() = {0, 1, 2, 3, 4, 5}
        For Each concentrations As Double() In {New Double() {0, 8, 1, 1, 1, 1}, New Double() {0, 8, 1, 2, 3, 4}}
            Dim options As New NcaOptions With {.Dose = 40, .Integration = NcaIntegration.Linear}
            Dim result = NcaEngine.Run(Profile(times, concentrations), options)
            Assert.AreEqual("nondeclining-terminal", result.Terminal.Status)
            Assert.AreEqual(2, result.Terminal.CandidateCount)
            Assert.IsFalse(result.Terminal.LambdaZ.HasValue)

            options.TerminalRows = {4, 5, 7}
            Dim manual = NcaEngine.Run(Profile(times, concentrations), options)
            Assert.AreEqual("nondeclining-terminal", manual.Terminal.Status)
            Assert.AreEqual(1, manual.Terminal.CandidateCount)
            Assert.IsFalse(manual.Terminal.LambdaZ.HasValue)
        Next
    End Sub

    <TestMethod>
    Public Sub GenuineShallowDeclineSurvivesConcentrationAndTimeScaling()
        For Each scale In {1.0E-8, 1.0, 1.0E8, 1.0E16}
            Dim times = Enumerable.Range(0, 5).Select(Function(i) CDbl(i) * scale).ToArray()
            Dim options As New NcaOptions With {
                .Dose = 160, .Route = NcaRoute.Bolus, .Integration = NcaIntegration.LogLinear
            }
            Dim automatic = NcaEngine.Run(Profile(times, {16, 8, 4, 2, 1}), options)
            Dim expected = Math.Log(2) / scale
            Assert.AreEqual("available", automatic.Terminal.Status)
            Assert.AreEqual(expected, automatic.Terminal.LambdaZ.Value, expected * 2.0E-12)
            CollectionAssert.AreEqual({2, 3, 4, 5, 6}, automatic.Terminal.Rows.ToArray())

            options.TerminalRows = {3, 4, 5, 6}
            Dim manual = NcaEngine.Run(Profile(times, {16, 8, 4, 2, 1}), options)
            Assert.AreEqual("available", manual.Terminal.Status)
            Assert.AreEqual(expected, manual.Terminal.LambdaZ.Value, expected * 2.0E-12)
            CollectionAssert.AreEqual({3, 4, 5, 6}, manual.Terminal.Rows.ToArray())
        Next

        Const stepSize As Double = 1.0 / 4398046511104.0
        Dim shallow = NcaEngine.Run(Profile({0, 1, 2, 3, 4},
                                            {1 + 4 * stepSize, 1 + 3 * stepSize, 1 + 2 * stepSize, 1 + stepSize, 1}),
                                    New NcaOptions With {.Dose = 160, .Route = NcaRoute.Bolus})
        Assert.AreEqual("available", shallow.Terminal.Status)
        Assert.AreEqual(stepSize, shallow.Terminal.LambdaZ.Value, stepSize * 2.0E-12)
    End Sub

    <TestMethod>
    Public Sub InvalidOrUnboundedTimeRadiusWithholdsTerminalEstimates()
        For Each radius In {Double.NaN, -1.0, Double.PositiveInfinity, Double.MaxValue}
            Dim points = Profile({0, 0.1, 0.2, 0.3, 0.4}, {0, 8, 4, 2, 1})
            points(3) = New NcaPoint(0.3, 2, 5, timeUncertainty:=radius)
            Dim result = NcaEngine.Run(points, New NcaOptions With {.Dose = 40, .Integration = NcaIntegration.Linear})
            Assert.AreEqual("unresolved-terminal-decline", result.Terminal.Status)
            Assert.IsFalse(result.Terminal.LambdaZ.HasValue)
            Assert.IsFalse(ValueOf(result, "auc-inf-observed").HasValue)
            Assert.IsTrue(ValueOf(result, "auct").HasValue)
        Next
    End Sub

    Private Shared Sub VerifySymmetricWindow(manualRows As Integer())
        Dim options As New NcaOptions With {.Dose = 40, .Integration = NcaIntegration.Linear, .TerminalRows = manualRows}
        Dim result = NcaEngine.Run(Profile({0, 1, 2, 3, 4}, {0, 8, 1, 3, 1}), options)
        Console.WriteLine(String.Format(CultureInfo.InvariantCulture,
                          "Mode={0}; status={1}; candidate-slope={2:G17}; lambda={3:G17}; observed-AUC-inf={4:G17}",
                          If(manualRows Is Nothing, "automatic", "manual"), result.Terminal.Status,
                          result.Terminal.Candidates.Single().Slope, result.Terminal.LambdaZ,
                          ValueOf(result, "auc-inf-observed")))
        Assert.AreEqual(8.0, ValueOf(result, "cmax").Value)
        Assert.AreEqual(1.0, ValueOf(result, "tmax").Value)
        Assert.AreEqual(1.0, ValueOf(result, "clast").Value)
        Assert.AreEqual(4.0, ValueOf(result, "tlast").Value)
        Assert.AreEqual(12.5, ValueOf(result, "auct").Value)
        Assert.AreEqual(21.0, ValueOf(result, "aumct").Value)
        CollectionAssert.AreEqual({4.0, 4.5, 2.0, 2.0}, result.Intervals.Select(Function(interval) interval.Auc.Value).ToArray())
        Assert.AreEqual(3, result.PeakRow.Value)
        Assert.AreEqual(6, result.LastRow.Value)

        Assert.AreEqual("unresolved-terminal-decline", result.Terminal.Status)
        Assert.AreEqual("unresolved-terminal-decline", result.Terminal.Candidates.Single().Status)
        Assert.AreEqual(0, result.Terminal.Rows.Count)
        Assert.IsFalse(result.Terminal.LambdaZ.HasValue)
        Assert.IsFalse(result.Terminal.HalfLife.HasValue)
        Assert.IsFalse(result.Terminal.FittedLast.HasValue)
        For Each id In {"lambda-z", "half-life", "clast-fitted"}
            AssertUnavailable(result, id, result.Terminal.Status)
        Next
        For Each branch In {"observed", "fitted"}
            For Each id In {"auc-extrap-fraction", "aumc-extrap-fraction", "auc-inf", "aumc-inf", "mrt-raw", "mrt-inf", "cl", "vz"}
                AssertUnavailable(result, id & "-" & branch, result.Terminal.Status)
            Next
            AssertUnavailable(result, "vss-" & branch, "route-not-applicable")
        Next
    End Sub

    Private Shared Function Profile(times As Double(), concentrations As Double()) As NcaPoint()
        Return times.Select(Function(time, index) New NcaPoint(time, concentrations(index), index + 2)).ToArray()
    End Function

    Private Shared Function ValueOf(result As NcaResult, id As String) As Double?
        Return result.Metrics.Single(Function(item) item.Id = id).Value
    End Function

    Private Shared Sub AssertUnavailable(result As NcaResult, id As String, reason As String)
        Dim metric = result.Metrics.Single(Function(item) item.Id = id)
        Assert.AreEqual(reason, metric.Status, id)
        Assert.IsFalse(metric.Value.HasValue, id)
    End Sub
End Class
