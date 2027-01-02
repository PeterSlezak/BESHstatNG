Option Strict On

Imports System
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Nca
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Excel.Common.Nca
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class NcaWorksheetTests
    <TestMethod>
    Public Sub BolusZeroOriginRemainsAnAuditRowInBothReports()
        Const refusal As String = "nonpositive-bolus-time-zero"
        Dim source = Capture(Sample(2, 0.0, 0.0), Sample(3, 1.0, 8.0), Sample(4, 2.0, 4.0),
                             Sample(5, 3.0, 2.0), Sample(6, 4.0, 1.0))
        Dim options As New NcaWorksheetOptions With {
            .Dose = 160.0, .Route = NcaRoute.Bolus, .Integration = NcaIntegration.Linear,
            .Cutoff = 4.0, .PartialStart = 1.0, .PartialEnd = 2.0
        }
        Dim result = NcaWorksheet.Run(NcaWorksheet.Validate(source, options))
        For Each slovak In {False, True}
            Dim report = NcaWorksheet.AnalysisReport(result, slovak)
            Dim samples = Table(report, "nca-samples")
            Assert.AreEqual(2, samples.ValueAt(2, 1))
            Assert.AreEqual(0.0, samples.ValueAt(2, 4))
            Assert.AreEqual(0.0, samples.ValueAt(2, 6))
            Assert.AreEqual("zero", samples.ValueAt(2, 16))
            Dim terminal = Table(report, "nca-terminal")
            Assert.AreEqual(refusal, terminal.ValueAt(2, 1))
            Assert.AreEqual("2", terminal.ValueAt(2, 15))

            Dim metrics = Table(report, "nca-metrics")
            Dim rows = Enumerable.Range(2, metrics.RowCount - 2).
                ToDictionary(Function(row) DirectCast(metrics.ValueAt(row, 1), String))
            Assert.AreEqual(8.0, metrics.ValueAt(rows("cmax"), 3))
            Assert.AreEqual(6.0, metrics.ValueAt(rows("partial-auc"), 3))
            For Each metric In {"auct", "aumct", "cutoff-auc", "auc-extrap-fraction-observed",
                                "auc-inf-fitted", "vss-observed", "vss-fitted"}
                Assert.AreEqual(refusal, metrics.ValueAt(rows(metric), 5), metric)
                Assert.IsNull(metrics.ValueAt(rows(metric), 3), metric)
            Next
            Dim intervals = Table(report, "nca-intervals")
            Assert.AreEqual(refusal, intervals.ValueAt(2, 14))
            Assert.IsNull(intervals.ValueAt(2, 10))
            Assert.AreEqual(6.0, intervals.ValueAt(3, 10))
            Assert.IsNull(intervals.ValueAt(3, 12))
        Next
    End Sub

    <TestMethod>
    Public Sub ValidationRefusesIncompleteCaptureAndUnresolvedProfileKeys()
        Dim source = Capture(Sample(2, 0.0, 0.0, "A"), Sample(3, 1.0, 3.0))
        Dim options As New NcaWorksheetOptions With {.Dose = 4, .Keyed = True}
        source.Complete = False
        Dim truncated = NcaWorksheet.Validate(source, options)
        Assert.AreEqual("incomplete-capture", truncated.Status)
        Assert.IsFalse(truncated.CanRun)
        Assert.IsFalse(NcaWorksheet.ValidationReport(truncated).Artifacts.Any(Function(item) item.Id = "nca-terminal"))
        source.Complete = True
        Dim ungroupable = NcaWorksheet.Validate(source, options)
        Assert.AreEqual("ambiguous-profile-key", ungroupable.Status)
        Assert.IsFalse(ungroupable.CanRun)
        Assert.ThrowsException(Of InvalidOperationException)(Sub() NcaWorksheet.Run(ungroupable))
    End Sub

    <TestMethod>
    Public Sub ValidationRetainsPhysicalRowsAndDistinguishesExclusions()
        Dim source = Capture(Sample(12, 4.0, 4.0), Sample(13, -1.0, 8.0), Sample(14, 0.0, 0.0),
                             Sample(15, 1.0, Nothing), Sample(16, 2.0, "2"), Sample(17, 3.0, Double.PositiveInfinity),
                             Sample(18, 5.0, -1.0), Sample(19, 6.0, 0.25),
                             Sample(20, 7.0, SpreadsheetCellValue.ErrorCell("#N/A", "mock-n-a")), Sample(21, 8.0, 1.0))
        Dim options As New NcaWorksheetOptions With {.Dose = 4, .Lloq = 0.5}
        Dim validation = NcaWorksheet.Validate(source, options)
        Assert.IsTrue(validation.CanRun)
        Dim report = NcaWorksheet.ValidationReport(validation)
        Dim samples = Table(report, "nca-samples")
        CollectionAssert.AreEqual(New String() {"available", "predose", "zero", "missing", "nonnumeric",
                                                  "nonfinite", "negative", "below-quantification", "cell-error", "available"},
                                  Enumerable.Range(2, 10).Select(Function(row) DirectCast(samples.ValueAt(row, 7), String)).ToArray())
        Assert.AreEqual(12, samples.ValueAt(2, 1))
        Assert.AreEqual("A12:B12", samples.ValueAt(2, 2))
        Assert.AreEqual("mock-n-a", samples.ValueAt(10, 9))
        Assert.AreEqual(True, Table(report, "nca-summary").ValueAt(2, 11))
        Dim run = NcaWorksheet.Run(validation).Results(0)
        Assert.AreEqual(4.0, run.Metrics.Single(Function(metric) metric.Id = "cmax").Value.Value)
        Assert.IsFalse(run.Metrics.Single(Function(metric) metric.Id = "auct").Value.HasValue)
    End Sub

    <TestMethod>
    Public Sub MixedTypedProfilesRoundTripZeroAndUnavailableEndpoints()
        Dim distinct = Sample(3, 0.0, 0.0, "1")
        distinct.DoseEvent = "E1"
        Dim repeat = Sample(5, 1.0, 2.0, "1")
        repeat.DoseEvent = "E2"
        Dim input = Capture(Sample(2, 0.0, 0.0, 1.0), distinct, Sample(4, 1.0, 0.0, 1.0), repeat)
        Dim options As New NcaWorksheetOptions With {.Dose = 10, .Keyed = True}
        Dim validation = NcaWorksheet.Validate(input, options)
        Assert.IsTrue(validation.CanRun)
        input.Rows(0).Concentration = 999.0
        options.Dose = 999
        Dim result = NcaWorksheet.Run(validation)
        Dim raw = NcaWorksheet.AnalysisReport(result, slovak:=True)
        Dim report = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(raw))
        Dim summary = Table(report, "nca-summary")
        Assert.AreEqual("Súhrn profilov", summary.Caption)
        Assert.AreEqual(1.0, summary.ValueAt(2, 1))
        Assert.AreEqual("1", summary.ValueAt(3, 1))
        Assert.AreEqual(0.0, summary.ValueAt(2, 12))
        Assert.IsNull(summary.ValueAt(3, 12))
        Assert.AreEqual("ambiguous-dose-event", summary.ValueAt(3, 13))
        Assert.AreEqual(10.0, Table(report, "nca-regimen").ValueAt(2, 4))
        Assert.IsTrue(Table(report, "nca-metrics").RowCount > result.Results(0).Metrics.Count + 2)
    End Sub

    <TestMethod>
    Public Sub InfusionNormalizesDoseTimeAndRateAndRejectsDisagreement()
        Dim source = Capture(Sample(2, 60.0, 0.0), Sample(3, 120.0, 8000.0), Sample(4, 180.0, 4000.0),
                             Sample(5, 240.0, 2000.0), Sample(6, 300.0, 1000.0), Sample(7, 360.0, 500.0))
        source.Rows(0).DoseTime = 60.0
        source.Rows(0).Dose = 0.08
        Dim options As New NcaWorksheetOptions With {
            .Route = NcaRoute.Infusion, .TimeUnit = "min", .ConcentrationUnit = "ng/mL",
            .DoseUnit = "g", .InfusionRate = 0.08 / 60, .InfusionDuration = 60
        }
        Dim valid = NcaWorksheet.Validate(source, options)
        Assert.IsTrue(valid.CanRun)
        Dim result = NcaWorksheet.Run(valid).Results(0)
        Assert.AreEqual(1.0, result.InfusionEnd.Value, 1.0E-12)
        Assert.AreEqual(80.0, result.InfusionRate.Value, 1.0E-12)
        Assert.AreEqual(4 + 8 / Math.Log(2), result.Metrics.Single(Function(metric) metric.Id = "auc-inf-observed").Value.Value, 1.0E-12)
        CollectionAssert.AreEqual(New Integer() {4, 5, 6, 7}, result.Terminal.Rows.ToArray())

        options.InfusionRate = 0.08
        Dim mismatch = NcaWorksheet.Validate(source, options)
        Assert.IsFalse(mismatch.CanRun)
        Assert.AreEqual("infusion-rate-disagrees", Table(NcaWorksheet.ValidationReport(mismatch), "nca-summary").ValueAt(2, 7))
        Using cancelled As New CancellationTokenSource
            cancelled.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(Sub() NcaWorksheet.Validate(source, options, cancelled.Token))
            Assert.ThrowsException(Of OperationCanceledException)(Sub() NcaWorksheet.Run(valid, cancelled.Token))
        End Using
    End Sub

    Private Shared Function Capture(ParamArray rows As NcaSourceRow()) As NcaCapture
        Return New NcaCapture With {.Rows = rows, .Complete = True, .HasHeader = True, .Source = "Sheet1"}
    End Function

    Private Shared Function Sample(row As Integer, time As Object, concentration As Object,
                                   Optional subject As Object = Nothing) As NcaSourceRow
        Return New NcaSourceRow With {
            .Row = row, .Address = $"A{row}:B{row}", .Time = time, .Concentration = concentration, .Subject = subject
        }
    End Function

    Private Shared Function Table(report As OutputDocument, id As String) As OutputTableArtifact
        Return report.Artifacts.OfType(Of OutputTableArtifact).Single(Function(item) item.Id = id)
    End Function
End Class
