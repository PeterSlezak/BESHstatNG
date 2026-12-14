Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Text
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class UnivariateOutliersTests
    <DataTestMethod>
    <DataRow(0, 1)> <DataRow(2, 1)> <DataRow(5, 1)> <DataRow(0, -1)>
    Public Sub GrubbsReturnsStoredOriginalIdentity(index As Integer, sign As Integer)
        Dim data As New List(Of Double) From {2, 2, 2, 3, 4}
        data.Insert(index, sign * 100.0R)
        If sign < 0 Then
            For i = 1 To data.Count - 1
                data(i) = -data(i)
            Next
        End If
        Dim result = UnivariateOutliersApplicationService.Run(Numeric(data.ToArray()),
            New UnivariateOutliersOptions(includeDescriptive:=False, includeBoxPlot:=False))
        Dim stored = result.Report.GrubbsResults.Single().Result
        Assert.AreEqual(2.040828456291166R, stored.ObservedStatistic, 0.00000000000002R)
        Assert.AreEqual(1.887145117783934R, stored.CriticalStatistic, 0.00000000000002R)
        Assert.AreEqual(index, stored.SelectedIndex.Value)
        Dim candidate = result.Groups.Single().Observations.Single(Function(row) row.Status = OutlierObservationStatus.Confirmed)
        Assert.AreEqual(index, candidate.ObservationIndex)
        Assert.AreEqual(data(index), candidate.Value)
        Assert.IsNull(candidate.Source)
        Assert.AreEqual(stored.ObservedStatistic, candidate.Statistic.Value)
        Assert.AreEqual(stored.CriticalStatistic, candidate.Critical.Value)
    End Sub

    <TestMethod>
    Public Sub EqualCandidatesAndUnavailableGroupsDoNotInventFlags()
        Dim tied = {100.0R, 100.0R}.Concat(Enumerable.Repeat(0.0R, 18)).ToArray()
        Dim input As New GroupedNumericData({"ambiguous", "nonreject", "constant", "singleton"},
           {tied, New Double() {2, 3, 4, 5, 6, 7}, New Double() {0, 0, 0, 0, 0, 0}, New Double() {4}})
        Dim result = UnivariateOutliersApplicationService.Run(input)
        Assert.AreEqual(OutlierGroupDecision.Rejected, result.Groups(0).Decision)
        Assert.AreEqual(2, result.Groups(0).CandidateCount)
        Assert.AreEqual(1, result.Groups(0).ReportedRejections)
        Assert.AreEqual(OutlierObservationStatus.AmbiguousCandidate, result.Groups(0).Observations(0).Status)
        Assert.AreEqual(OutlierObservationStatus.AmbiguousCandidate, result.Groups(0).Observations(1).Status)
        Assert.AreEqual(OutlierGroupDecision.NoRejection, result.Groups(1).Decision)
        Assert.AreEqual(2, result.Groups(1).CandidateCount)
        Assert.AreEqual(OutlierObservationStatus.CandidateNotFlagged, result.Groups(1).Observations(0).Status)
        Assert.AreEqual(OutlierObservationStatus.CandidateNotFlagged, result.Groups(1).Observations(5).Status)
        Assert.AreEqual(OutlierGroupDecision.Unavailable, result.Groups(2).Decision)
        Assert.AreEqual(OutlierGroupDecision.Unavailable, result.Groups(3).Decision)
        Assert.IsTrue(result.Groups.All(Function(group) group.ConfirmedCount = 0))
        Assert.AreEqual(4, result.Tables.Count)
    End Sub

    <TestMethod>
    Public Sub AlphaCellAndCalculationPreserveTheSubmittedBinary64Value()
        Dim alpha = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(0.1R) + 1)
        Dim result = UnivariateOutliersApplicationService.Run(Numeric({100, 2, 2, 2, 3, 4}),
            New UnivariateOutliersOptions(alpha:=alpha))
        Dim cell = result.Tables(0).Model.Values(1, 1)
        Assert.IsInstanceOfType(cell, GetType(Double))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(alpha), BitConverter.DoubleToInt64Bits(CDbl(cell)))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(alpha),
                        BitConverter.DoubleToInt64Bits(result.Report.GrubbsResults.Single().Result.Alpha))
    End Sub

    <DataTestMethod>
    <DataRow(False, False)> <DataRow(True, False)> <DataRow(False, True)> <DataRow(True, True)>
    Public Sub NoneDoesNotUseInactiveAlphaOrConvertBoxOutliersIntoFlags(descriptive As Boolean, box As Boolean)
        Dim input = Numeric({100, 2, 2, 2, 3, 4})
        Dim options As New UnivariateOutliersOptions(AssumptionOutlierMethod.None, Double.NaN, descriptive, box)
        Dim result = UnivariateOutliersApplicationService.Run(input, options)
        Assert.AreEqual(1 + If(descriptive, 1, 0) + If(box, 1, 0), result.Tables.Count)
        Assert.AreEqual(If(box, 1, 0), result.PlotArtifacts.Count)
        Assert.AreEqual(OutlierGroupDecision.NotTested, result.Groups.Single().Decision)
        Assert.IsTrue(result.Groups.Single().Observations.All(Function(row) row.Status = OutlierObservationStatus.NotTested))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(
            Sub()
                Dim invalid As New UnivariateOutliersOptions(alpha:=Double.NaN)
            End Sub)
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(
            Sub()
                Dim invalid As New UnivariateOutliersOptions(alpha:=0.0009R)
            End Sub)
    End Sub

    <TestMethod>
    Public Sub GappedWideRetainsCellsAndRoundTripsTypedReportAndGraph()
        Dim input As New SpreadsheetRangeData With {.StartRow = 8, .StartColumn = 1, .WorkbookId = "book", .WorksheetId = "sheet",
            .WorksheetName = "Input", .Address = "A8:A15", .RowCount = 8, .ColumnCount = 1,
            .Rows = New List(Of List(Of SpreadsheetCellValue)) From {
                Row(SpreadsheetCellValue.TextCell("A")), Row(SpreadsheetCellValue.NumberCell(100)),
                Row(SpreadsheetCellValue.NumberCell(2)), Row(SpreadsheetCellValue.BlankCell()),
                Row(SpreadsheetCellValue.NumberCell(2)), Row(SpreadsheetCellValue.NumberCell(2)),
                Row(SpreadsheetCellValue.NumberCell(3)), Row(SpreadsheetCellValue.NumberCell(4))}}
        Dim options As New UnivariateOutliersOptions()
        Dim dispatched = SharedAnalysisApplicationService.Run(AnalysisIds.UnivariateOutliers, input, options)
        Dim result = DirectCast(dispatched.Detail, UnivariateOutliersResult)
        CollectionAssert.AreEqual(New Integer() {9, 10, 12, 13, 14, 15},
                                  result.Groups.Single().Observations.Select(Function(row) row.Source.WorksheetRow).ToArray())
        Dim confirmed = result.Groups.Single().Observations(0)
        Assert.AreEqual(OutlierObservationStatus.Confirmed, confirmed.Status)
        Assert.AreEqual("book", confirmed.Source.WorkbookId)
        Assert.AreEqual("sheet", confirmed.Source.WorksheetId)
        Assert.AreEqual(1, confirmed.Source.WorksheetColumn)
        Dim document = OutputDocument.FromPreparedAnalysis(dispatched.Document)
        Dim wire = PortableOutputCodec.WriteDocument(document)
        Dim restored = PortableOutputCodec.ReadDocument(wire)
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(restored))
        Dim annotation = restored.Artifacts.OfType(Of OutputTableArtifact)().Last().Model
        Dim index = Enumerable.Range(0, annotation.RowCount).Single(Function(r) Object.Equals(annotation.Values(r, 15), "A9"))
        Assert.AreEqual(100.0R, CDbl(annotation.Values(index, 8)))
        Assert.IsInstanceOfType(annotation.Values(index, 7), GetType(Integer))
        Assert.AreEqual("Confirmed outlier", CStr(annotation.Values(index, 9)))
        Dim gr = restored.Artifacts.OfType(Of OutputPlotArtifact)().Single(Function(p) p.Id = "plot-grubbs-group-1").Data.GrubbsPlot
        Assert.AreEqual(0, gr.Result.SelectedIndex.Value)
        Assert.AreEqual(9, gr.Sources.Single(Function(source) source.ObservationIndex = 0).WorksheetRow)
        Assert.IsTrue(gr.Plot.Series.Any(Function(series) series.Name.Contains("Flagged observation")))
        Assert.ThrowsException(Of FormatException)(
            Sub() PortableOutputCodec.ReadDocument(wire.Replace(B64("plot-grubbs-group-1"), B64("plot-grubbs-group-2"))))
        Console.WriteLine("OUTLIER_WIDE_DOCUMENT=" & wire)
    End Sub

    <TestMethod>
    Public Sub LongNumericAndTextCategoriesKeepDifferentGroupIdsAndResponseColumns()
        Dim rows As New List(Of List(Of SpreadsheetCellValue))
        For i = 0 To 5
            rows.Add(Row(SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.NumberCell(If(i = 0, 100.0R, i + 1.0R))))
            rows.Add(Row(SpreadsheetCellValue.TextCell("1"), SpreadsheetCellValue.NumberCell(i + 1.0R)))
        Next
        Dim source As New SpreadsheetRangeData With {.StartRow = 8, .StartColumn = 10, .Address = "J8:K19", .RowCount = rows.Count,
            .ColumnCount = 2, .Rows = rows, .WorksheetName = "Data", .WorksheetId = "sid", .WorkbookId = "wid"}
        Dim result = UnivariateOutliersApplicationService.Run(source, New UnivariateOutliersOptions(header:=SpreadsheetHeaderMode.None,
            orientation:=SpreadsheetGroupedOrientation.LongFormat, includeDescriptive:=False, includeBoxPlot:=False))
        CollectionAssert.AreEqual(New String() {"1", "1"}, result.Groups.Select(Function(g) g.Label).ToArray())
        CollectionAssert.AreEqual(New String() {"group-1", "group-2"}, result.Groups.Select(Function(g) g.GroupId).ToArray())
        Assert.AreEqual(1, result.Groups(0).ConfirmedCount)
        Assert.AreEqual(0, result.Groups(1).ConfirmedCount)
        Assert.AreEqual(8, result.Groups(0).Observations(0).Source.WorksheetRow)
        Assert.AreEqual(11, result.Groups(0).Observations(0).Source.WorksheetColumn)
        Assert.AreEqual(9, result.Groups(1).Observations(0).Source.WorksheetRow)
    End Sub

    <TestMethod>
    Public Sub DirectSourcesRefuseDuplicatesButRetainPartialProvenance()
        Dim values = {100.0R, 2, 2, 2, 3, 4}
        Dim location As New UnivariateObservationSource(0, 0, 0, 0, 12, 0, "", "", "", "")
        Dim prepared = UnivariateOutliersApplicationService.Run(
            New SourcedGroupedNumericData({"A"}, {values}, {location}))
        Assert.AreEqual(12, prepared.Groups(0).Observations(0).Source.WorksheetRow)
        Assert.AreEqual(0, prepared.Groups(0).Observations(0).Source.WorksheetColumn)
        Assert.IsNull(prepared.Groups(0).Observations(1).Source)
        Assert.ThrowsException(Of ArgumentException)(Sub() UnivariateOutliersApplicationService.Run(
            New SourcedGroupedNumericData({"A"}, {values}, {location, location})))
        Dim forged As New UnivariateObservationSource(0, values.Length, 0, 0, 12, 0, "", "", "", "")
        Assert.ThrowsException(Of ArgumentException)(Sub() UnivariateOutliersApplicationService.Run(
            New SourcedGroupedNumericData({"A"}, {values}, {forged})))
        Using stopped As New CancellationTokenSource()
            stopped.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(Sub() UnivariateOutliersApplicationService.Run(Numeric(values), cancellation:=stopped.Token))
        End Using
    End Sub

    <DataTestMethod>
    <DataRow(False)> <DataRow(True)>
    Public Sub RosnerRetainsDuplicateIdentitiesAndPartialOrUnknownSource(hasPartialSource As Boolean)
        Dim sample = {100.0R, 100.0R}.Concat(Enumerable.Repeat(0.0R, 18)).ToArray()
        Dim source = New UnivariateObservationSource(0, 0, 0, 0, 12, 0, "", "", "", "")
        Dim input As GroupedNumericData = If(hasPartialSource,
            New SourcedGroupedNumericData({"A"}, {sample}, {source}), Numeric(sample))
        Dim dispatched = SharedAnalysisApplicationService.Run(AnalysisIds.UnivariateOutliers, input,
            New UnivariateOutliersOptions(AssumptionOutlierMethod.Rosner, includeDescriptive:=False, includeBoxPlot:=False))
        Dim result = DirectCast(dispatched.Detail, UnivariateOutliersResult)
        Dim stored = result.Report.RosnerResults.Single().Result
        Assert.AreEqual(RosnerTermination.ExhaustedVariance, stored.Termination)
        CollectionAssert.AreEqual(New Integer() {0, 1}, stored.Steps(0).CandidateIndices.ToArray())
        CollectionAssert.AreEqual(New Integer() {0, 1}, stored.Steps.Select(Function(stepResult) stepResult.ObservationIndex).ToArray())
        Dim group = result.Groups.Single()
        Assert.AreEqual(2, group.ReportedRejections)
        Assert.AreEqual(2, group.ConfirmedCount)
        Assert.AreEqual(2, group.CandidateCount)
        Dim confirmed = group.Observations.Where(Function(observation) observation.Status = OutlierObservationStatus.Confirmed).ToArray()
        CollectionAssert.AreEqual(New Integer() {0, 1}, confirmed.Select(Function(observation) observation.ObservationIndex).ToArray())
        CollectionAssert.AreEqual(New Integer() {1, 2}, confirmed.Select(Function(observation) observation.StepIndex.Value).ToArray())
        Assert.AreEqual(hasPartialSource, confirmed(0).Source IsNot Nothing)
        Assert.IsNull(confirmed(1).Source)
        Dim wire = PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(dispatched.Document))
        Dim restored = PortableOutputCodec.ReadDocument(wire)
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(restored))
        Assert.AreEqual(0, restored.Artifacts.OfType(Of OutputPlotArtifact)().Count())
        Dim table = restored.Artifacts.OfType(Of OutputTableArtifact)().Last().Model
        Dim row = Enumerable.Range(0, table.RowCount).Single(Function(index) Object.Equals(table.Values(index, 7), 1))
        If hasPartialSource Then
            Assert.AreEqual(12, table.Values(row, 13))
        Else
            Assert.IsNull(table.Values(row, 13))
        End If
        Assert.IsNull(table.Values(row, 14))
        Assert.IsNull(table.Values(row, 15))
    End Sub

    Private Shared Function Numeric(values As Double()) As GroupedNumericData
        Return New GroupedNumericData({"A"}, {values})
    End Function

    Private Shared Function Row(ParamArray values As SpreadsheetCellValue()) As List(Of SpreadsheetCellValue)
        Return New List(Of SpreadsheetCellValue)(values)
    End Function

    Private Shared Function B64(value As String) As String
        Return Convert.ToBase64String(Encoding.Unicode.GetBytes(value))
    End Function
End Class
