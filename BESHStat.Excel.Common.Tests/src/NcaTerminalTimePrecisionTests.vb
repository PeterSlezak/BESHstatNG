Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core.Nca
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Excel.Common.Nca
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class NcaTerminalTimePrecisionTests
    Private Const Tolerance As Double = 0.000000000002
    Private Const Unresolved As String = "unresolved-terminal-decline"
    Private Shared ReadOnly Concentrations As Double() = {0, 8, 1, 3, 1}
    Private Shared ReadOnly ElapsedHours As Double() = {0, 0.1, 0.2, 0.3, 0.4}
    Private Shared ReadOnly ShiftedHours As Double() = {48, 48.1, 48.2, 48.3, 48.4}
    Private Shared ReadOnly ShiftedMinutes As Double() = {2880, 2886, 2892, 2898, 2904}

    <DataTestMethod>
    <DataRow("elapsed-hours", False)>
    <DataRow("elapsed-hours", True)>
    <DataRow("shifted-hours", False)>
    <DataRow("shifted-hours", True)>
    <DataRow("shifted-minutes", False)>
    <DataRow("shifted-minutes", True)>
    Public Sub SymmetricWorksheetTerminalIsUnresolvedAfterTranslation(schedule As String, manual As Boolean)
        Dim times = If(schedule = "elapsed-hours", ElapsedHours, If(schedule = "shifted-hours", ShiftedHours, ShiftedMinutes))
        Dim units = If(schedule = "shifted-minutes", "min", "h")
        Dim run = Evaluate(times, Concentrations, units, manual)
        Dim result = run.Results.Single()
        LogRun(schedule, manual, result)
        AssertObservedProfile(result)
        AssertUnresolved(result, NcaRoute.EV)

        Dim report = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(NcaWorksheet.AnalysisReport(run)))
        Dim samples = report.Artifacts.OfType(Of OutputTableArtifact)().Single(Function(item) item.Id = "nca-samples")
        Assert.AreEqual(0.0, samples.ValueAt(2, 6), "Dose-time zero stays numeric.")
        CollectionAssert.AreEqual(New Integer() {2, 3, 4, 5, 6},
            Enumerable.Range(2, 5).Select(Function(row) CInt(samples.ValueAt(row, 1))).ToArray())
        For index = 0 To 4
            Assert.AreEqual(times(index), samples.ValueAt(index + 2, 3))
            Assert.AreEqual(manual AndAlso index >= 2, samples.ValueAt(index + 2, 10))
        Next
        Dim metrics = report.Artifacts.OfType(Of OutputTableArtifact)().Single(Function(item) item.Id = "nca-metrics")
        Dim lambdaRow = Enumerable.Range(2, metrics.RowCount - 2).
            Single(Function(row) Object.Equals(metrics.ValueAt(row, 1), "lambda-z"))
        Assert.IsNull(metrics.ValueAt(lambdaRow, 3))
        Assert.AreEqual(Unresolved, metrics.ValueAt(lambdaRow, 5))
    End Sub

    <DataTestMethod>
    <DataRow("h", False)>
    <DataRow("h", True)>
    <DataRow("min", False)>
    <DataRow("min", True)>
    Public Sub TranslatedInfusionRetainsMeasuredEndWithoutUnresolvedTail(units As String, manual As Boolean)
        Dim times = If(units = "min", ShiftedMinutes, ShiftedHours)
        Dim result = Evaluate(times, Concentrations, units, manual,
                              route:=NcaRoute.Infusion, duration:=If(units = "min", 6.0, 0.1)).Results.Single()
        LogRun("infusion-" & units, manual, result)
        AssertObservedProfile(result)
        Assert.AreEqual("measured-infusion-end", result.InfusionEndStatus)
        Assert.AreEqual(3, result.InfusionEndPoint.Row)
        Assert.AreEqual(8.0, result.InfusionEndPoint.Concentration)
        Assert.AreEqual(4, result.Terminal.Candidates.Single().FirstRow)
        Assert.AreEqual(6, result.Terminal.Candidates.Single().LastRow)
        AssertUnresolved(result, NcaRoute.Infusion)
    End Sub

    <DataTestMethod>
    <DataRow(False, False)>
    <DataRow(False, True)>
    <DataRow(True, False)>
    <DataRow(True, True)>
    Public Sub UnequalWorksheetSpacingRetainsRealSlope(translated As Boolean, manual As Boolean)
        Dim declining = If(translated, {48, 48.1, 48.2, 48.29, 48.4}, {0, 0.1, 0.2, 0.29, 0.4})
        Dim rising = If(translated, {48, 48.1, 48.2, 48.31, 48.4}, {0, 0.1, 0.2, 0.31, 0.4})
        Dim fit = Evaluate(declining, Concentrations, "h", manual).Results.Single()
        LogRun(If(translated, "shifted-asymmetric", "elapsed-asymmetric"), manual, fit)
        Assert.AreEqual("available", fit.Terminal.Status)
        Assert.AreEqual(100 * Math.Log(3) / 301, fit.Terminal.LambdaZ.Value, Tolerance)
        CollectionAssert.AreEqual(New Integer() {4, 5, 6}, fit.Terminal.Rows.ToArray())
        Assert.IsTrue(Metric(fit, "auc-inf-observed").Value.HasValue)
        Dim rejected = Evaluate(rising, Concentrations, "h", manual).Results.Single()
        Assert.AreEqual("nondeclining-terminal", rejected.Terminal.Status)
        Assert.IsFalse(rejected.Terminal.LambdaZ.HasValue)
    End Sub

    <DataTestMethod>
    <DataRow(False)>
    <DataRow(True)>
    Public Sub SmallRealDeclineSurvivesTranslatedWorksheetRadii(manual As Boolean)
        Const rate As Double = 0.0000000001
        Dim values = {0.0, 8.0, 1.0, Math.Exp(-rate * 0.1), Math.Exp(-rate * 0.2)}
        Dim result = Evaluate(ShiftedHours, values, "h", manual).Results.Single()
        LogRun("shifted-shallow", manual, result)
        Assert.AreEqual("available", result.Terminal.Status)
        CollectionAssert.AreEqual(New Integer() {4, 5, 6}, result.Terminal.Rows.ToArray())
        Assert.AreEqual(rate, result.Terminal.LambdaZ.Value, 0.000000000000002)
        Assert.IsTrue(Metric(result, "auc-inf-observed").Value.HasValue)
    End Sub

    Private Shared Function Evaluate(times As Double(), values As Double(), unit As String, manual As Boolean,
                                     Optional route As NcaRoute = NcaRoute.EV, Optional duration As Double? = Nothing) As NcaWorksheetResult
        Dim rows = times.Select(Function(value, index) New NcaSourceRow With {
            .Row = index + 2, .Address = $"A{index + 2}:B{index + 2}", .Time = value,
            .Concentration = values(index), .Terminal = manual AndAlso index >= 2
        }).ToArray()
        Dim source As New NcaCapture With {.Complete = True, .HasHeader = True, .Source = "'NCA7'!A1:B6", .Rows = rows}
        Dim options As New NcaWorksheetOptions With {
            .Route = route, .Dose = 40, .DoseTime = times(0), .TimeUnit = unit, .ConcentrationUnit = "mg/L",
            .Integration = NcaIntegration.Linear, .ManualTerminal = manual, .InfusionDuration = duration
        }
        Dim validation = NcaWorksheet.Validate(source, options)
        Assert.IsTrue(validation.CanRun, validation.Status)
        Return NcaWorksheet.Run(validation)
    End Function

    Private Shared Sub AssertObservedProfile(result As NcaResult)
        Assert.AreEqual("measured-time-zero", result.OriginStatus)
        Assert.AreEqual(2, result.OriginPoint.Row)
        Assert.AreEqual(0.0, result.OriginPoint.Concentration)
        Assert.AreEqual(3, result.PeakRow.Value)
        Assert.AreEqual(6, result.LastRow.Value)
        Assert.AreEqual(8.0, Metric(result, "cmax").Value.Value)
        Assert.AreEqual(0.1, Metric(result, "tmax").Value.Value, Tolerance)
        Assert.AreEqual(1.0, Metric(result, "clast").Value.Value)
        Assert.AreEqual(0.4, Metric(result, "tlast").Value.Value, Tolerance)
        Assert.AreEqual(1.25, Metric(result, "auct").Value.Value, Tolerance)
        Assert.AreEqual(0.21, Metric(result, "aumct").Value.Value, Tolerance)
    End Sub

    Private Shared Sub AssertUnresolved(result As NcaResult, route As NcaRoute)
        Assert.AreEqual(Unresolved, result.Terminal.Status)
        Assert.AreEqual(0, result.Terminal.Rows.Count)
        Assert.AreEqual(Unresolved, result.Terminal.Candidates.Single().Status)
        For Each id In {"lambda-z", "half-life", "clast-fitted"}
            AssertUnavailable(result, id, Unresolved)
        Next
        For Each branch In {"observed", "fitted"}
            For Each prefix In {"auc-extrap-fraction-", "aumc-extrap-fraction-", "auc-inf-", "aumc-inf-", "mrt-raw-", "mrt-inf-", "cl-", "vz-"}
                AssertUnavailable(result, prefix & branch, Unresolved)
            Next
            AssertUnavailable(result, "vss-" & branch, If(route = NcaRoute.EV, "route-not-applicable", Unresolved))
        Next
    End Sub

    Private Shared Sub AssertUnavailable(result As NcaResult, id As String, status As String)
        Assert.IsFalse(Metric(result, id).Value.HasValue, id)
        Assert.AreEqual(status, Metric(result, id).Status, id)
    End Sub

    Private Shared Sub LogRun(schedule As String, manual As Boolean, result As NcaResult)
        Dim points = result.Intervals.Where(Function(segment) segment.Purpose = "observed").Select(Function(segment) segment.End)
        Dim coordinates = String.Join(" ", points.Prepend(result.OriginPoint).Select(
            Function(point) FormattableString.Invariant($"{point.Row}:[{point.Time:R},{point.TimeUncertainty:R}]")))
        Dim window = result.Terminal.Candidates.Single()
        Console.WriteLine(FormattableString.Invariant($"{schedule} manual={manual} requested={If(manual, "4,5,6", "auto")} selected={String.Join(",", result.Terminal.Rows)} observations(row:[h,radius h])={coordinates}"))
        Console.WriteLine(FormattableString.Invariant($"candidate={window.FirstRow}:{window.LastRow} status={window.Status} slope={window.Slope:R} terminal={result.Terminal.Status} lambda={Metric(result, "lambda-z").Value:R} AUCt={Metric(result, "auct").Value:R} AUMCt={Metric(result, "aumct").Value:R} AUCinf-observed={Metric(result, "auc-inf-observed").Value:R} AUCinf-fitted={Metric(result, "auc-inf-fitted").Value:R} AUMCinf-observed={Metric(result, "aumc-inf-observed").Value:R} AUMCinf-fitted={Metric(result, "aumc-inf-fitted").Value:R}"))
    End Sub

    Private Shared Function Metric(result As NcaResult, id As String) As NcaMetric
        Return result.Metrics.Single(Function(item) item.Id = id)
    End Function
End Class
