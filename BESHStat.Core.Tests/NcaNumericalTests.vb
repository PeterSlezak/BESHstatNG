Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Nca
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class NcaNumericalTests
    Private Const AbsoluteTolerance As Double = 0.000000000002
    Private Const RelativeTolerance As Double = 0.000000000002

    <TestMethod>
    Public Sub Bolus_AnalyticExponentialMeasuredOrigin()
        Dim points = Profile({0, 1, 2, 3, 4}, {16, 8, 4, 2, 1})
        Dim k = Math.Log(2)
        Dim run = NcaEngine.Run(points, New NcaOptions With {
            .Route = NcaRoute.Bolus, .Dose = 160, .Integration = NcaIntegration.LogLinear
        })

        Assert.AreEqual("measured-time-zero", run.OriginStatus)
        Assert.AreSame(points(0), run.OriginPoint)
        Assert.AreEqual(2, run.PeakRow.Value)
        Assert.AreEqual(6, run.LastRow.Value)
        Assert.AreEqual(3, run.Terminal.CandidateCount)
        CollectionAssert.AreEqual({2, 3, 4, 5, 6}, run.Terminal.Rows.ToArray())
        AssertMetric(run, "lambda-z", k, "1/h")
        AssertMetric(run, "half-life", 1, "h")
        AssertMetric(run, "auct", 15 / k, "mg*h/L")
        AssertMetric(run, "aumct", 15 / (k * k) - 4 / k, "mg*h^2/L")
        For Each branch In {"observed", "fitted"}
            AssertMetric(run, "auc-inf-" & branch, 16 / k, "mg*h/L")
            AssertMetric(run, "aumc-inf-" & branch, 16 / (k * k), "mg*h^2/L")
            AssertMetric(run, "mrt-inf-" & branch, 1 / k, "h")
            AssertMetric(run, "cl-" & branch, 10 * k, "L/h")
            AssertMetric(run, "vz-" & branch, 10, "L")
            AssertMetric(run, "vss-" & branch, 10, "L")
        Next

        Dim linear = NcaEngine.Run(points, New NcaOptions With {
            .Route = NcaRoute.Bolus, .Dose = 160, .Integration = NcaIntegration.Linear
        })
        AssertMetric(linear, "auct", 22.5, "mg*h/L")
        AssertMetric(linear, "aumct", 24, "mg*h^2/L")
    End Sub

    <TestMethod>
    Public Sub EV_LinearLagTiedPeakAndDifferentLastTails()
        Dim points = Profile({0, 1, 2, 3, 4, 5, 6, 7}, {0, 0, 8, 8, 6, 4, 3, 2})
        Dim options As New NcaOptions With {
            .Dose = 300, .Integration = NcaIntegration.Linear, .TerminalRows = {6, 7, 9}
        }
        Dim run = NcaEngine.Run(points, options)

        Assert.AreEqual(4, run.PeakRow.Value)
        Assert.AreEqual(9, run.LastRow.Value)
        AssertMetric(run, "tmax", 2, "h")
        AssertMetric(run, "lag-last-zero", 1, "h")
        AssertMetric(run, "lag-first-positive", 2, "h")
        AssertMetric(run, "auct", 30, "mg*h/L")
        AssertMetric(run, "aumct", 109, "mg*h^2/L")
        Assert.AreEqual(1, run.Terminal.CandidateCount)
        CollectionAssert.AreEqual({6, 7, 9}, run.Terminal.Rows.ToArray())
        AssertMetric(run, "lambda-z", 0.3633997382308846, "1/h")
        AssertMetric(run, "clast-fitted", 1.9832444337876478, "mg/L")
        AssertMetric(run, "auc-inf-observed", 35.5035812896742, "mg*h/L")
        AssertMetric(run, "auc-inf-fitted", 35.457473479322104, "mg*h/L")
        AssertMetric(run, "aumc-inf-observed", 162.6697725337454, "mg*h^2/L")
        AssertMetric(run, "aumc-inf-fitted", 162.2201388200999, "mg*h^2/L")
        AssertMetric(run, "mrt-inf-observed", 4.581784896755077, "h")
        AssertMetric(run, "mrt-inf-fitted", 4.575061979943454, "h")
        AssertMetric(run, "cl-observed", 8.449851792479635, "L/h")
        AssertMetric(run, "vz-observed", 23.252223112805474, "L")
        AssertUnavailable(run, "vss-observed", "route-not-applicable")

        options.TerminalRows = {5, 6, 7}
        Dim refused = NcaEngine.Run(points, options)
        Assert.AreEqual("manual-terminal-row-ineligible", refused.Terminal.Status)
        AssertMetric(refused, "auct", 30, "mg*h/L")
        AssertUnavailable(refused, "auc-inf-observed", "manual-terminal-row-ineligible")
    End Sub

    <TestMethod>
    Public Sub Bolus_ZeroOriginBlocksCumulativeExposureButRetainsLocalIntervals()
        Const refusal As String = "nonpositive-bolus-time-zero"
        Dim points = Profile({0, 1, 2, 3, 4}, {0, 8, 4, 2, 1})
        Dim options As New NcaOptions With {
            .Dose = 160, .Route = NcaRoute.Bolus, .Integration = NcaIntegration.Linear,
            .Cutoff = 4, .PartialStart = 1, .PartialEnd = 2,
            .TerminalRows = {4, 5, 6}
        }
        Dim run = NcaEngine.Run(points, options)
        Assert.AreEqual(refusal, run.OriginStatus)
        Assert.AreSame(points(0), run.OriginPoint)
        Assert.AreEqual(0.0, run.OriginPoint.Concentration)
        CollectionAssert.AreEqual({2}, run.OriginBasisRows.ToArray())
        CollectionAssert.AreEqual({4, 5, 6}, run.Terminal.Rows.ToArray())
        AssertMetric(run, "cmax", 8, "mg/L")
        AssertMetric(run, "tmax", 1, "h")
        AssertMetric(run, "clast", 1, "mg/L")
        AssertMetric(run, "tlast", 4, "h")
        AssertMetric(run, "lambda-z", Math.Log(2), "1/h")
        AssertMetric(run, "half-life", 1, "h")
        AssertMetric(run, "clast-fitted", 1, "mg/L")
        AssertMetric(run, "partial-auc", 6, "mg*h/L")
        AssertMetric(run, "partial-aumc", 8, "mg*h^2/L")
        For Each id In {"auct", "aumct", "mrtt", "cutoff-auc", "cutoff-aumc"}
            AssertUnavailable(run, id, refusal)
        Next
        For Each branch In {"observed", "fitted"}
            For Each id In {"auc-inf", "aumc-inf", "mrt-raw", "mrt-inf", "cl", "vz", "vss",
                            "auc-extrap-fraction", "aumc-extrap-fraction"}
                AssertUnavailable(run, id & "-" & branch, refusal)
            Next
        Next
        For Each purpose In {"observed", "cutoff"}
            Dim segments = run.Intervals.Where(Function(segment) segment.Purpose = purpose).ToArray()
            Assert.AreEqual(4, segments.Length, purpose)
            Assert.AreEqual(refusal, segments(0).Status)
            Assert.AreSame(points(0), segments(0).Start)
            Assert.IsFalse(segments(0).Auc.HasValue)
            Assert.AreEqual(6.0, segments(1).Auc.Value)
            Assert.IsTrue(segments.All(Function(segment) Not segment.CumulativeAuc.HasValue AndAlso
                                                         Not segment.CumulativeAumc.HasValue), purpose)
        Next

        For Each partialStart In {0.0, 0.5}
            options.PartialStart = partialStart
            Dim dependent = NcaEngine.Run(points, options)
            AssertUnavailable(dependent, "partial-auc", refusal)
            AssertUnavailable(dependent, "partial-aumc", refusal)
        Next

        For Each replacement In {NcaOrigin.Supplied, NcaOrigin.FirstSample, NcaOrigin.BackExtrapolated}
            options.Origin = replacement
            options.SuppliedC0 = 16
            Dim refused = NcaEngine.Run(points, options)
            Assert.AreSame(points(0), refused.OriginPoint)
            AssertUnavailable(refused, "auct", refusal)
        Next
    End Sub

    <TestMethod>
    Public Sub Bolus_OriginExplicitStrategiesAndRefusals()
        Dim points = Profile({1, 2, 3, 4}, {8, 4, 2, 1})
        Dim options As New NcaOptions With {.Dose = 160, .Route = NcaRoute.Bolus}
        Dim unspecified = NcaEngine.Run(points, options)
        Assert.AreEqual("bolus-c0-required", unspecified.OriginStatus)
        AssertUnavailable(unspecified, "auct", "bolus-c0-required")
        AssertMetric(unspecified, "cmax", 8, "mg/L")
        AssertMetric(unspecified, "lambda-z", Math.Log(2), "1/h")

        options.Origin = NcaOrigin.Supplied
        options.SuppliedC0 = 15
        Dim supplied = NcaEngine.Run(points, options)
        Assert.AreEqual("supplied-c0", supplied.OriginStatus)
        Assert.AreEqual(0, supplied.OriginPoint.Row)
        Assert.AreEqual(15.0, supplied.OriginPoint.Concentration)
        Assert.IsFalse(supplied.OriginPoint.Observed)
        CollectionAssert.AreEqual({2, 3, 4, 5}, supplied.Terminal.Rows.ToArray())

        options.Origin = NcaOrigin.FirstSample
        Dim first = NcaEngine.Run(points, options)
        Assert.AreEqual("first-sample-c0", first.OriginStatus)
        Assert.AreEqual(8.0, first.OriginPoint.Concentration)
        CollectionAssert.AreEqual({2}, first.OriginBasisRows.ToArray())

        options.Origin = NcaOrigin.BackExtrapolated
        Dim extrapolated = NcaEngine.Run(points, options)
        Assert.AreEqual("back-extrapolated-c0", extrapolated.OriginStatus)
        AssertClose(16, extrapolated.OriginPoint.Concentration, "back-extrapolated origin")
        CollectionAssert.AreEqual({2, 3}, extrapolated.OriginBasisRows.ToArray())
        Assert.AreEqual("back-extrapolation-needs-declining-positive-samples",
                        NcaEngine.EvaluateOrigin(Profile({1, 2, 3}, {4, 8, 2}), options).Status)
        Assert.AreEqual("time-zero-replacement-refused",
                        NcaEngine.EvaluateOrigin(Profile({0, 1, 2}, {16, 8, 4}), options).Status)
    End Sub

    <TestMethod>
    Public Sub Log_EqualNearEqualRisingFallingAndWideEndpoints()
        Dim options As New NcaOptions With {
            .Dose = 10, .Route = NcaRoute.Bolus, .Integration = NcaIntegration.LogLinear
        }
        Dim equal = NcaEngine.Run(Profile({0, 4}, {4, 4}), options)
        AssertMetric(equal, "auct", 16, "mg*h/L")
        AssertMetric(equal, "aumct", 32, "mg*h^2/L")

        Dim higher = 4 * (1 + Math.Pow(2, -28))
        Dim rising = NcaEngine.Run(Profile({0, 4}, {4, higher}), options)
        Dim falling = NcaEngine.Run(Profile({0, 4}, {higher, 4}), options)
        ' Values from a power expansion in the relative concentration difference of 2^-28.
        AssertMetric(rising, "auct", 16.000000029802322, "mg*h/L")
        AssertMetric(falling, "auct", 16.000000029802322, "mg*h/L")
        AssertMetric(rising, "aumct", 32.00000007947286, "mg*h^2/L")
        AssertMetric(falling, "aumct", 32.00000003973643, "mg*h^2/L")
        Assert.AreEqual(NcaIntegration.LogLinear, rising.Intervals(0).Method)

        Dim wide = NcaEngine.Run(Profile({0, 2}, {1.0E+300, 1.0E-300}), options)
        Dim z = 600 * Math.Log(10)
        AssertMetric(wide, "auct", 2.0E+300 / z, "mg*h/L")
        AssertMetric(wide, "aumct", 4.0E+300 / (z * z), "mg*h^2/L")
    End Sub

    <TestMethod>
    Public Sub PartialAndCutoff_ClipLinearAndLogWithoutChangingObservedLast()
        Dim points = Profile({0, 1, 2, 3, 4}, {16, 8, 4, 2, 1})
        Dim options As New NcaOptions With {
            .Dose = 160, .Route = NcaRoute.Bolus, .Integration = NcaIntegration.Linear,
            .Cutoff = 2.5, .PartialStart = 0.5, .PartialEnd = 1.5
        }
        Dim linear = NcaEngine.Run(points, options)
        AssertMetric(linear, "partial-auc", 8.5, "mg*h/L")
        AssertMetric(linear, "partial-aumc", 7.75, "mg*h^2/L")
        AssertMetric(linear, "auct", 18, "mg*h/L")
        AssertMetric(linear, "tlast", 2, "h")
        AssertMetric(linear, "cutoff-auc", 19.75, "mg*h/L")
        Dim boundary = linear.Intervals.Last()
        Assert.AreEqual(0, boundary.End.Row)
        Assert.AreEqual(4, boundary.SourceStartRow)
        Assert.AreEqual(5, boundary.SourceEndRow)
        Assert.AreEqual("cutoff", boundary.Purpose)
        Assert.AreEqual(2.5, boundary.End.Time)
        Assert.AreEqual(3.0, boundary.End.Concentration)

        options.Integration = NcaIntegration.LogLinear
        Dim logarithmic = NcaEngine.Run(points, options)
        Dim k = Math.Log(2)
        Dim a = options.PartialStart.Value, b = options.PartialEnd.Value
        AssertMetric(logarithmic, "partial-auc", (16 / k) * (Math.Exp(-k * a) - Math.Exp(-k * b)), "mg*h/L")
        AssertMetric(logarithmic, "partial-aumc",
                     (16 / k) * ((a + 1 / k) * Math.Exp(-k * a) - (b + 1 / k) * Math.Exp(-k * b)), "mg*h^2/L")
        AssertClose(Math.Sqrt(8), logarithmic.Intervals.Last().End.Concentration, "interpolated concentration")
        CollectionAssert.AreEqual({2, 3, 4}, logarithmic.Terminal.Rows.ToArray())
    End Sub

    <TestMethod>
    Public Sub Terminal_InvalidManualAndGapsPreserveObservedResults()
        Dim points = Profile({0, 1, 2, 3, 4, 5, 6}, {16, 8, Double.NaN, 4, 2, 1, 0.5})
        Dim options As New NcaOptions With {.Dose = 160, .Route = NcaRoute.Bolus}
        Dim automatic = NcaEngine.Run(points, options)
        CollectionAssert.AreEqual({5, 6, 7, 8}, automatic.Terminal.Rows.ToArray())
        AssertMetric(automatic, "clast", 0.5, "mg/L")
        AssertMetric(automatic, "lambda-z", Math.Log(2), "1/h")
        AssertUnavailable(automatic, "auct", "invalid-gap")
        AssertUnavailable(automatic, "auc-inf-observed", "invalid-gap")
        Assert.AreEqual(2, automatic.Intervals.Where(Function(interval) interval.Status = "invalid-gap").Count())
        Assert.IsTrue(automatic.Intervals.Last().Auc.HasValue)
        Assert.IsFalse(automatic.Intervals.Last().CumulativeAuc.HasValue)

        options.TerminalRows = {3, 6, 8}
        Dim acrossGap = NcaEngine.Run(points, options)
        Assert.AreEqual("manual-terminal-gap", acrossGap.Terminal.Status)
        Assert.AreEqual(0, acrossGap.Terminal.CandidateCount)
        options.TerminalRows = {5, 7, 7}
        Assert.AreEqual("manual-terminal-row-order", NcaEngine.Run(points, options).Terminal.Status)

        Dim increasing = NcaEngine.Run(Profile({0, 1, 2, 3, 4}, {0, 4, 1, 2, 3}), New NcaOptions With {.Dose = 10})
        AssertUnavailable(increasing, "lambda-z", "nondeclining-terminal")
        Assert.IsTrue(Metric(increasing, "auct").Value.HasValue)
        Dim tooFew = NcaEngine.Run(Profile({0, 1, 2}, {0, 4, 2}), New NcaOptions With {.Dose = 10})
        AssertUnavailable(tooFew, "lambda-z", "too-few-terminal-points")
    End Sub

    <TestMethod>
    Public Sub EV_AllZeroAndZeroFallbackRemainDistinct()
        Dim options As New NcaOptions With {.Dose = 10, .Integration = NcaIntegration.LogLinear}
        Dim zero = NcaEngine.Run(Profile({0, 1, 2}, {0, 0, 0}), options)
        AssertMetric(zero, "cmax", 0, "mg/L")
        AssertMetric(zero, "tmax", 0, "h")
        AssertUnavailable(zero, "clast", "no-quantifiable-sample")

        Dim positive = NcaEngine.Run(Profile({1, 2, 3}, {1, 4, 2}), options)
        Assert.AreEqual("zero-dose-origin", positive.OriginStatus)
        Assert.AreEqual(0, positive.OriginPoint.Row)
        Assert.AreEqual(NcaIntegration.Linear, positive.Intervals(0).Method)
        Assert.AreEqual("zero-endpoint", positive.Intervals(0).Fallback)
        Assert.AreEqual(0.5, positive.Intervals(0).Auc.Value)
        Assert.AreEqual(0.5, positive.Intervals(0).Aumc.Value)
    End Sub

    <TestMethod>
    Public Sub Infusion_AnalyticQuadratureAfterEndAndResidenceCorrection()
        Dim points = Profile({0, 1, 2, 3, 4, 5}, {0, 8, 4, 2, 1, 0.5})
        Dim options As New NcaOptions With {
            .Dose = 80, .Route = NcaRoute.Infusion, .InfusionDuration = 1,
            .Integration = NcaIntegration.LinearUpLogDown
        }
        Dim result = NcaEngine.Run(points, options)
        Dim k = Math.Log(2)
        Dim areaInfinity = 4 + 8 / k, momentInfinity = 4 + 8 * (1 / k + 1 / (k * k))
        Dim adjustedMrt = momentInfinity / areaInfinity - 0.5

        Assert.AreEqual(1.0, result.InfusionEnd.Value)
        Assert.AreEqual(80.0, result.InfusionRate.Value)
        Assert.AreEqual("measured-infusion-end", result.InfusionEndStatus)
        Assert.AreEqual(3, result.PeakRow.Value)
        CollectionAssert.AreEqual({4, 5, 6, 7}, result.Terminal.Rows.ToArray())
        Assert.AreEqual(2, result.Terminal.CandidateCount)
        AssertMetric(result, "tmax", 1, "h")
        AssertMetric(result, "lambda-z", k, "1/h")
        AssertMetric(result, "auct", 4 + 7.5 / k, "mg*h/L")
        AssertMetric(result, "aumct", momentInfinity - 0.5 * (5 / k + 1 / (k * k)), "mg*h^2/L")
        For Each branch In {"observed", "fitted"}
            AssertMetric(result, "auc-inf-" & branch, areaInfinity, "mg*h/L")
            AssertMetric(result, "aumc-inf-" & branch, momentInfinity, "mg*h^2/L")
            AssertMetric(result, "mrt-raw-" & branch, momentInfinity / areaInfinity, "h")
            AssertMetric(result, "mrt-inf-" & branch, adjustedMrt, "h")
            AssertMetric(result, "cl-" & branch, 80 / areaInfinity, "L/h")
            AssertMetric(result, "vz-" & branch, 80 / (areaInfinity * k), "L")
            AssertMetric(result, "vss-" & branch, 80 * adjustedMrt / areaInfinity, "L")
        Next
        Assert.AreEqual(NcaIntegration.Linear, result.Intervals(0).Method)
        Assert.AreEqual(NcaIntegration.LogLinear, result.Intervals(1).Method)
    End Sub

    <TestMethod>
    Public Sub Infusion_UnsampledEndAndLatePeakRestrictTerminalWindow()
        Dim points = Profile({0, 1, 2, 3, 4, 5, 6, 7}, {0, 3, 6, 8, 4, 2, 1, 0.5})
        Dim options As New NcaOptions With {.Dose = 80, .Route = NcaRoute.Infusion, .InfusionDuration = 1.5}
        Dim result = NcaEngine.Run(points, options)

        Assert.AreEqual(1.5, result.InfusionEnd.Value)
        Assert.AreEqual("unsampled-infusion-end", result.InfusionEndStatus)
        AssertMetric(result, "cmax", 8, "mg/L")
        AssertMetric(result, "tmax", 3, "h")
        CollectionAssert.AreEqual({6, 7, 8, 9}, result.Terminal.Rows.ToArray())
        Assert.AreEqual(7, result.Intervals.Count)
        options.TerminalRows = {5, 6, 7}
        Dim refused = NcaEngine.Run(points, options)
        Assert.AreEqual("manual-terminal-row-ineligible", refused.Terminal.Status)
        AssertMetric(refused, "tmax", 3, "h")
        AssertUnavailable(refused, "vss-observed", "manual-terminal-row-ineligible")
    End Sub

    <TestMethod>
    Public Sub Infusion_NonpositiveResidencePreservesRawMrtAndVz()
        Dim points = Profile({0, 0.01, 0.02, 10, 11, 12, 13, 14}, {0, 100000000, 1, 0.5, 0.25, 0.125, 0.0625, 0.03125})
        Dim result = NcaEngine.Run(points, New NcaOptions With {.Dose = 80, .Route = NcaRoute.Infusion, .InfusionDuration = 10})
        Assert.AreEqual("available", Metric(result, "mrt-raw-observed").Status)
        Assert.IsTrue(Metric(result, "mrt-raw-observed").Value.Value < 5)
        Assert.AreEqual("available", Metric(result, "vz-observed").Status)
        AssertUnavailable(result, "mrt-inf-observed", "nonpositive-adjusted-mrt")
        AssertUnavailable(result, "vss-observed", "nonpositive-adjusted-mrt")
    End Sub

    <TestMethod>
    Public Sub PreparedProfile_RejectsMalformedOptionsAndCancels()
        Dim options As New NcaOptions With {.Dose = 10, .Route = NcaRoute.Infusion}
        Dim points = Profile({0, 1, 2}, {2, 1, 0.5})
        Assert.ThrowsException(Of ArgumentException)(Sub() NcaEngine.Run(points, options))

        options.InfusionDuration = 1
        Assert.ThrowsException(Of ArgumentException)(Sub() NcaEngine.Run(Profile({0, 1, 1}, {2, 1, 0.5}), options))
        Using cancellation As New CancellationTokenSource
            cancellation.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(Sub() NcaEngine.Run(points, options, cancellation.Token))
        End Using
    End Sub

    Private Shared Function Profile(times As Double(), concentrations As Double()) As NcaPoint()
        Return times.Select(Function(time, index) New NcaPoint(time, concentrations(index), index + 2)).ToArray()
    End Function

    Private Shared Function Metric(result As NcaResult, id As String) As NcaMetric
        Return result.Metrics.Single(Function(item) item.Id = id)
    End Function

    Private Shared Sub AssertMetric(result As NcaResult, id As String, expected As Double, unit As String)
        Dim row = Metric(result, id)
        Assert.AreEqual("available", row.Status, id)
        Assert.AreEqual(unit, row.Unit, id)
        Assert.IsTrue(row.Value.HasValue, id)
        If expected = 0 Then
            Assert.AreEqual(0.0, row.Value.Value, id)
        Else
            AssertClose(expected, row.Value.Value, id)
        End If
    End Sub

    Private Shared Sub AssertUnavailable(result As NcaResult, id As String, status As String)
        Dim row = Metric(result, id)
        Assert.AreEqual(status, row.Status, id)
        Assert.IsFalse(row.Value.HasValue, id)
    End Sub

    Private Shared Sub AssertClose(expected As Double, actual As Double, label As String)
        Dim tolerance = Math.Max(AbsoluteTolerance, Math.Abs(expected) * RelativeTolerance)
        Assert.AreEqual(expected, actual, tolerance, label)
    End Sub
End Class
