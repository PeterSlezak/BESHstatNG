Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Core.Nca
Imports BESHStatNG.Excel.Common.Nca
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class NcaTimeBoundaryTests
    Private Const Tolerance As Double = 0.000000000001

    <TestMethod>
    Public Sub InfusionEndAndTerminalEligibilitySurviveWorksheetTranslation()
        Dim shortRuns(2) As NcaResult, manualRuns(2) As NcaResult, extendedRuns(2) As NcaResult
        For index = 0 To 2
            Dim options As NcaWorksheetOptions = Nothing
            Dim source = Example(index, options, includeLateSample:=False)
            shortRuns(index) = Run(source, options)
            options.ManualTerminal = True
            For i = 2 To 4
                source.Rows(i).Terminal = True
            Next
            manualRuns(index) = Run(source, options)
            source = Example(index, options, includeLateSample:=True)
            extendedRuns(index) = Run(source, options)
            Console.WriteLine(FormattableString.Invariant($"translation={index} end={shortRuns(index).InfusionEndStatus} end-observation={Endpoint(shortRuns(index), 15).Time:R} observed-auc={Metric(shortRuns(index), "auct").Value:R} automatic={shortRuns(index).Terminal.Status} manual={manualRuns(index).Terminal.Status} extended-lambda={Metric(extendedRuns(index), "lambda-z").Value:R} extended-rows={String.Join(",", extendedRuns(index).Terminal.Rows)}"))
        Next
        For index = 0 To 2
            Dim result = shortRuns(index)
            Assert.AreEqual("measured-infusion-end", result.InfusionEndStatus)
            Assert.AreEqual(0.3, result.InfusionEnd.Value, Tolerance)
            Assert.AreEqual(15, result.InfusionEndPoint.Row)
            Assert.AreEqual(8.0, result.InfusionEndPoint.Concentration)
            Assert.AreEqual(Endpoint(result, 15).Time, result.InfusionEndPoint.Time)
            Assert.AreEqual(4.6, Metric(result, "auct").Value.Value, Tolerance)
            Assert.AreEqual("too-few-terminal-points", result.Terminal.Status)
            Assert.IsFalse(result.Terminal.LambdaZ.HasValue)
            Assert.AreEqual("manual-terminal-row-ineligible", manualRuns(index).Terminal.Status)
            Assert.IsFalse(manualRuns(index).Terminal.LambdaZ.HasValue)

            Dim extended = extendedRuns(index)
            CollectionAssert.AreEqual(New Integer() {16, 17, 18}, extended.Terminal.Rows.ToArray())
            Assert.AreEqual(Math.Log(2) / 0.3, extended.Terminal.LambdaZ.Value, Tolerance)
            For Each branch In {"observed", "fitted"}
                Dim raw = Metric(extended, "mrt-raw-" & branch).Value.Value
                Dim corrected = Metric(extended, "mrt-inf-" & branch).Value.Value
                Assert.AreEqual(raw - 0.15, corrected, Tolerance)
                Assert.AreEqual(Metric(extended, "cl-" & branch).Value.Value * corrected, Metric(extended, "vss-" & branch).Value.Value, Tolerance)
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub WorksheetCutoffAndPartialEndpointsUseCoincidentObservationRows()
        Dim cutoffRuns(2) As NcaResult, partialRuns(2) As NcaResult
        For index = 0 To 2
            Dim options As NcaWorksheetOptions = Nothing
            Dim source = Example(index, options, includeLateSample:=False)
            options.Cutoff = options.InfusionDuration
            cutoffRuns(index) = Run(source, options)
            options.Cutoff = Nothing
            options.PartialStart = options.InfusionDuration
            options.PartialEnd = If(index = 2, 54.0, 0.9)
            partialRuns(index) = Run(source, options)
            Dim cutoff = cutoffRuns(index)
            Dim partialResult = partialRuns(index)
            Console.WriteLine(FormattableString.Invariant($"translation={index} cutoff-row={cutoff.LastRow} clast={Metric(cutoff, "clast").Value:R} observed-auc={Metric(cutoff, "auct").Value:R} cutoff-auc={Metric(cutoff, "cutoff-auc").Value:R} cutoff-end={cutoff.InfusionEndStatus} partial-auc={Metric(partialResult, "partial-auc").Value:R} partial-status={Metric(partialResult, "partial-auc").Status}"))
        Next
        For index = 0 To 2
            Dim cutoff = cutoffRuns(index)
            Assert.AreEqual(15, cutoff.LastRow.Value)
            Assert.AreEqual(8.0, Metric(cutoff, "clast").Value.Value)
            Assert.AreEqual(1.9, Metric(cutoff, "auct").Value.Value, Tolerance)
            Assert.AreEqual(1.9, Metric(cutoff, "cutoff-auc").Value.Value, Tolerance)
            Assert.AreEqual("measured-infusion-end", cutoff.InfusionEndStatus)
            Assert.AreEqual(15, cutoff.Intervals.Last(Function(interval) interval.Purpose = "cutoff").End.Row)

            Dim partialResult = partialRuns(index)
            Assert.AreEqual("available", Metric(partialResult, "partial-auc").Status)
            Assert.AreEqual(2.7, Metric(partialResult, "partial-auc").Value.Value, Tolerance)
            Assert.AreEqual(15, partialResult.Intervals.First(Function(interval) interval.IsPartial).Start.Row)
            Assert.AreEqual(17, partialResult.Intervals.Last(Function(interval) interval.IsPartial).End.Row)
        Next
    End Sub

    <TestMethod>
    Public Sub UnmeasuredEndAndDistinctSamplesRetainTerminalAndInterpolationGuards()
        Dim options As NcaWorksheetOptions = Nothing
        Dim source = Example(1, options, includeLateSample:=True)
        source.Rows(2).Time = 8.2999999999
        source.Rows(3).Time = 8.3000000001
        options.ManualTerminal = True
        source.Rows(2).Terminal = True
        source.Rows(3).Terminal = True
        source.Rows(4).Terminal = True
        source.Rows(5).Terminal = True
        Dim beforeIncluded = Run(source, options)
        source.Rows(2).Terminal = False
        Dim correctTail = Run(source, options)
        Assert.AreEqual("unsampled-infusion-end", correctTail.InfusionEndStatus)
        Assert.IsNull(correctTail.InfusionEndPoint)
        Assert.AreEqual("manual-terminal-row-ineligible", beforeIncluded.Terminal.Status)
        CollectionAssert.AreEqual(New Integer() {16, 17, 18}, correctTail.Terminal.Rows.ToArray())

        options.PartialStart = 0.3
        options.PartialEnd = 1.2000000001
        Assert.AreEqual("outside-observed-support", Metric(Run(source, options), "partial-auc").Status)
        options.PartialEnd = 1.2
        Dim inside = Run(source, options)
        Assert.AreEqual("available", Metric(inside, "partial-auc").Status)
        Assert.AreEqual(0, inside.Intervals.First(Function(interval) interval.IsPartial).Start.Row)
        Assert.AreEqual(18, inside.Intervals.Last(Function(interval) interval.IsPartial).End.Row)

        source = Example(1, options, includeLateSample:=True)
        options.InfusionDuration = Nothing
        options.InfusionRate = 100
        Dim derived = Run(source, options)
        Assert.AreEqual("measured-infusion-end", derived.InfusionEndStatus)
        CollectionAssert.AreEqual(New Integer() {16, 17, 18}, derived.Terminal.Rows.ToArray())
        source.Rows(4).Concentration = 10.0
        Dim tiedPeak = Run(source, options)
        Assert.AreEqual(14, tiedPeak.PeakRow.Value)
        Assert.AreEqual("too-few-terminal-points", tiedPeak.Terminal.Status)
    End Sub

    <TestMethod>
    Public Sub BolusBackExtrapolationHonorsTranslatedSecondSampleAtCutoff()
        Dim source As New NcaCapture With {.Complete = True, .Rows = {
            Row(0, 8.2, 10.0), Row(1, 8.3, 5.0), Row(2, 8.6, 2.0)}}
        Dim options As New NcaWorksheetOptions With {
            .Route = NcaRoute.Bolus, .Integration = NcaIntegration.Linear, .Dose = 30,
            .DoseTime = 8, .Origin = NcaOrigin.BackExtrapolated, .Cutoff = 0.3}
        Dim result = Run(source, options)
        Console.WriteLine(FormattableString.Invariant($"origin={result.OriginStatus} last-row={result.LastRow} cutoff-auc={Metric(result, "cutoff-auc").Value:R}"))
        Assert.AreEqual("back-extrapolated-c0", result.OriginStatus)
        CollectionAssert.AreEqual(New Integer() {13, 14}, result.OriginBasisRows.ToArray())
        Assert.AreEqual(40.0, result.OriginPoint.Concentration, Tolerance)
        Assert.AreEqual(14, result.LastRow.Value)
        Assert.AreEqual(5.75, Metric(result, "cutoff-auc").Value.Value, Tolerance)
    End Sub

    Private Shared Function Example(translation As Integer, ByRef options As NcaWorksheetOptions,
                                    includeLateSample As Boolean) As NcaCapture
        Dim times As Double()() =
            {New Double() {0, 0.2, 0.3, 0.6, 0.9, 1.2},
             New Double() {8, 8.2, 8.3, 8.6, 8.9, 9.2},
             New Double() {480, 492, 498, 516, 534, 552}}
        Dim concentrations = {0.0, 10.0, 8.0, 4.0, 2.0, 1.0}
        options = New NcaWorksheetOptions With {
            .Route = NcaRoute.Infusion, .Integration = NcaIntegration.Linear, .Dose = 30,
            .TimeUnit = If(translation = 2, "min", "h"), .DoseTime = times(translation)(0),
            .InfusionDuration = If(translation = 2, 18.0, 0.3)}
        Dim rows(If(includeLateSample, 5, 4)) As NcaSourceRow
        For i = 0 To rows.Length - 1
            rows(i) = Row(i, times(translation)(i), concentrations(i))
        Next
        Return New NcaCapture With {.Complete = True, .Rows = rows, .Source = "Sheet1"}
    End Function

    Private Shared Function Row(index As Integer, time As Double, concentration As Double) As NcaSourceRow
        Dim physical = 13 + index
        Return New NcaSourceRow With {.Row = physical, .Address = $"A{physical}:B{physical}",
                                      .Time = time, .Concentration = concentration}
    End Function

    Private Shared Function Run(source As NcaCapture, options As NcaWorksheetOptions) As NcaResult
        Dim validation = NcaWorksheet.Validate(source, options)
        Assert.IsTrue(validation.CanRun, validation.Status)
        Return NcaWorksheet.Run(validation).Results.Single()
    End Function

    Private Shared Function Metric(result As NcaResult, id As String) As NcaMetric
        Return result.Metrics.Single(Function(item) item.Id = id)
    End Function

    Private Shared Function Endpoint(result As NcaResult, row As Integer) As NcaPoint
        Return result.Intervals.First(Function(interval) interval.Purpose = "observed" AndAlso interval.End.Row = row).End
    End Function
End Class
