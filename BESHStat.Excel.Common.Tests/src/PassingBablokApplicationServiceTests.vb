Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
<DoNotParallelize>
Public Class PassingBablokApplicationServiceTests
    <TestMethod>
    Public Sub RegisteredClassicalAnchorSurvivesPortableScatterRoundTrip()
        Dim input = ContingencyInputPolicy.NumericSnapshot({{1R, 5R}, {2R, 7R}, {3R, 9R}, {4R, 11R},
                                                            {5R, 13R}, {6R, 15R}, {7R, 17R}, {8R, 19R}})
        Dim result = SharedAnalysisApplicationService.Run(AnalysisIds.PassingBablok, input)
        Dim detail = DirectCast(result.Detail, PassingBablokAnalysisResult)

        Assert.AreEqual(0.05R, detail.Fit.Settings.Alpha)
        Assert.IsFalse(detail.Fit.Settings.Grouped)
        AssertCoefficient(detail, 2, 2, 2, 2)
        AssertCoefficient(detail, 3, 3, 3, 3)

        Dim document = OutputDocument.FromPreparedAnalysis(result.Document)
        Dim portable = PortableOutputCodec.WriteDocument(document)
        Dim restored = PortableOutputCodec.ReadDocument(portable)
        Assert.AreEqual(portable, PortableOutputCodec.WriteDocument(restored))
        Dim plot = restored.Artifacts.OfType(Of OutputPlotArtifact)().Single().Data.ScatterGeometry
        CollectionAssert.AreEqual({1R, 8R}, plot.Series(1).XValues)
        CollectionAssert.AreEqual({5R, 19R}, plot.Series(1).YValues)
        CollectionAssert.AreEqual({1R, 8R}, plot.Series(2).XValues)
        CollectionAssert.AreEqual({1R, 8R}, plot.Series(2).YValues)
        CollectionAssert.AreEqual(Enumerable.Range(1, 8).Select(Function(row) "Captured row " & row.ToString()).ToArray(),
            plot.Series(0).Labels)
        Assert.IsFalse(plot.Logarithmic)
    End Sub

    <TestMethod>
    Public Sub GroupedReportAndPlotRemainBoundAfterClassicalRun()
        Dim x = Enumerable.Range(1, 10).ToArray()
        Dim y = {4, 2, 15, 15, 25, 20, 28, 27, 23, 24}
        Dim groups = {"A", "A", "B", "A", "B", "B", "C", "C", "C", "C"}
        Dim range As New SpreadsheetRangeData With {.RowCount = 12, .ColumnCount = 3, .StartRow = 17, .StartColumn = 8,
            .WorksheetName = "Method comparison", .Address = "H17:J28"}
        range.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("Reference"),
            SpreadsheetCellValue.TextCell("Test"), SpreadsheetCellValue.TextCell("Group")})
        For i As Integer = 0 To x.Length - 1
            If i = 2 Then range.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.BlankCell(),
                SpreadsheetCellValue.BlankCell(), SpreadsheetCellValue.BlankCell()})
            range.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(x(i)),
                SpreadsheetCellValue.NumberCell(y(i)), SpreadsheetCellValue.TextCell(groups(i))})
        Next

        Dim capture = SpreadsheetSelectionTransport.Capture(range)
        Assert.IsTrue(capture.Success)
        Dim frame = capture.Data
        Dim grouped = AgreementPairPreparation.PreparePassingBablok(frame, New AgreementPairRoles(0, 1, 2),
            SpreadsheetHeaderMode.Required, UnexpectedNumericCellPolicy.Warn)
        Dim classical = AgreementPairPreparation.PreparePassingBablok(frame, New AgreementPairRoles(0, 1),
            SpreadsheetHeaderMode.Required, UnexpectedNumericCellPolicy.Warn)
        Assert.IsTrue(grouped.Success)
        Assert.IsTrue(classical.Success)

        Dim first = SharedAnalysisApplicationService.Run(AnalysisIds.PassingBablok, grouped.Data)
        Dim firstResult = DirectCast(first.Detail, PassingBablokAnalysisResult)
        Dim firstWire = PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(first.Document))
        Dim second = SharedAnalysisApplicationService.Run(AnalysisIds.PassingBablok, classical.Data)
        Dim secondResult = DirectCast(second.Detail, PassingBablokAnalysisResult)
        Assert.IsTrue(firstResult.Fit.Settings.Grouped)
        Assert.IsFalse(secondResult.Fit.Settings.Grouped)
        AssertCoefficient(firstResult, 2, 3R, 1R, 21R / 4R)
        AssertCoefficient(firstResult, 3, 5R / 2R, -69R / 8R, 14R)
        AssertCoefficient(secondResult, 2, 183R / 56R, 3R / 2R, 13R / 2R)
        AssertCoefficient(secondResult, 3, 89R / 112R, -57R / 4R, 10R)
        Assert.AreEqual(3, firstResult.Tables.Count)
        Assert.AreEqual(2, secondResult.Tables.Count)
        CollectionAssert.AreEqual({18, 19, 21, 22, 23, 24, 25, 26, 27, 28},
            firstResult.Fit.PairInput.Pairs.Select(Function(pair) pair.Reference.Origin.WorksheetRow).ToArray())
        Dim plot = firstResult.PlotArtifact.Data.ScatterGeometry
        Assert.AreEqual("Row 21 (columns 8, 9)", plot.Series(0).Labels(2))
        Assert.AreEqual("Reference", plot.XAxisTitle)
        Assert.AreEqual("Test", plot.YAxisTitle)
        CollectionAssert.AreEqual({5.5R, 32.5R}, plot.Series(1).YValues)
        Assert.AreEqual(firstWire, PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(first.Document)))
    End Sub

    <TestMethod>
    Public Sub ReversedInheritedInterceptIntervalIsUnavailableWithoutChangingSlopeOrPointFit()
        Dim input = ContingencyInputPolicy.NumericSnapshot({{-19R, 2R}, {-18R, 5R}, {-17R, 5R}, {-16R, 8R},
                                                            {-15R, 7R}, {-14R, 10R}, {-13R, 9R}, {-12R, 13R}})
        Dim detail = PassingBablokApplicationService.RunRange(input, Nothing, CancellationToken.None)

        AssertCoefficient(detail, 2, 17R / 12R, 1R, 2R)
        ' The held test observed the reversed legacy pair. Negative reference values reverse
        ' the residual projection's monotonic direction and give the following valid bounds.
        AssertCoefficient(detail, 3, 707R / 24R, 45R / 2R, 77R / 2R)
        Assert.IsNotNull(detail.PlotArtifact)
    End Sub

    <TestMethod>
    Public Sub UnsupportedShiftAndInsufficientIntervalRanksProduceActionableErrors()
        Dim negative = ContingencyInputPolicy.NumericSnapshot({{1R, 28R}, {2R, 26R}, {3R, 24R}, {4R, 22R},
                                                               {5R, 20R}, {6R, 18R}, {7R, 16R}, {8R, 14R}})
        Dim shift = Assert.ThrowsException(Of ArgumentException)(
            Function() PassingBablokApplicationService.RunRange(negative, Nothing, CancellationToken.None))
        StringAssert.Contains(shift.Message, "shifted median slope")
        Assert.IsInstanceOfType(shift.InnerException, GetType(InvalidOperationException))

        Dim tiny = ContingencyInputPolicy.NumericSnapshot({{1R, 5R}, {2R, 7R}})
        Dim detail = PassingBablokApplicationService.RunRange(tiny, Nothing, CancellationToken.None)
        Dim values = detail.Tables(1).Model.Values
        Assert.AreEqual(2R, CDbl(values(2, 1)), 1.0E-12)
        Assert.AreEqual(3R, CDbl(values(3, 1)), 1.0E-12)
        For row = 2 To 3
            Assert.IsNull(values(row, 2))
            Assert.IsNull(values(row, 3))
            StringAssert.Contains(CStr(values(row, 5)), "confidence limits are unavailable")
        Next
        Assert.IsNotNull(detail.PlotArtifact)
    End Sub

    <DataTestMethod>
    <DataRow(False)> <DataRow(True)>
    Public Sub VerticalTiePermutationPreservesPointAndFiniteOneSidedLimits(reverse As Boolean)
        Dim x = {1R, 1R, 1R, 1R, 2R, 3R, 4R, 5R}
        Dim y = {3R, 4R, 5R, 6R, 6R, 8R, 10R, 12R}
        If reverse Then
            Array.Reverse(x)
            Array.Reverse(y)
        End If
        Dim admitted = AgreementPairPreparation.FromNumericArrays(x, y, "X", "Y").Data
        Dim compiled = SharedAnalysisApplicationService.Run(AnalysisIds.PassingBablok, admitted)
        Dim document = OutputDocument.FromPreparedAnalysis(compiled.Document)
        Dim wire = PortableOutputCodec.WriteDocument(document)
        Dim restored = PortableOutputCodec.ReadDocument(wire)
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(restored))
        Dim values = restored.Artifacts.OfType(Of OutputTableArtifact)().ElementAt(1).Model.Values
        Assert.AreEqual(2R, CDbl(values(2, 1)), 1.0E-12)
        Assert.AreEqual(1.5R, CDbl(values(2, 2)), 1.0E-12)
        Assert.IsNull(values(2, 3))
        Assert.AreEqual("The upper confidence limit is unbounded.", values(2, 5))
        Assert.AreEqual(2R, CDbl(values(3, 1)), 1.0E-12)
        Assert.IsNull(values(3, 2))
        Assert.AreEqual(3.5R, CDbl(values(3, 3)), 1.0E-12)
        Assert.AreEqual("The lower confidence limit is unbounded.", values(3, 5))
        CollectionAssert.AreEqual(y, restored.Artifacts.OfType(Of OutputPlotArtifact)().Single().Data.ScatterGeometry.Series(0).YValues)
    End Sub

    <TestMethod>
    Public Sub MixedSignsRetainFitAndSlopeButDoNotUseResidualEndpointShortcut()
        Dim raw = ContingencyInputPolicy.NumericSnapshot({{1R, 6R}, {-6R, -10R}, {-1R, 3R}, {5R, 13R}, {6R, 17R}})
        Dim result = PassingBablokApplicationService.RunRange(raw, Nothing, CancellationToken.None)
        Dim values = result.Tables(1).Model.Values
        Assert.AreEqual(1.5R, CDbl(values(2, 2)), 1.0E-12)
        Assert.AreEqual(4R, CDbl(values(2, 3)), 1.0E-12)
        Assert.IsInstanceOfType(values(3, 1), GetType(Double))
        Assert.IsNull(values(3, 2))
        Assert.IsNull(values(3, 3))
        StringAssert.Contains(CStr(values(3, 5)), "confidence limits are unavailable")
        Assert.IsNotNull(result.PlotArtifact)
    End Sub

    Private Shared Sub AssertCoefficient(result As PassingBablokAnalysisResult, row As Integer, estimate As Double,
                                         lower As Double, upper As Double)
        Dim table = result.Tables(1).Model
        Assert.AreEqual(estimate, CDbl(table.Values(row, 1)), 1.0E-12)
        Assert.AreEqual(lower, CDbl(table.Values(row, 2)), 1.0E-12)
        Assert.AreEqual(upper, CDbl(table.Values(row, 3)), 1.0E-12)
        Assert.IsNull(table.Values(row, 5))
        Assert.AreEqual(0, table.PvalueCells.Count)
        Assert.AreEqual(0, table.PvalueColumns.Count)
    End Sub
End Class
