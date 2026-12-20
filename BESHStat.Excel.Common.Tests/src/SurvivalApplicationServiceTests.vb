Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Partial Public Class SurvivalApplicationServiceTests
    <TestMethod>
    Public Sub HandDataMatchesPooledAndStratifiedReferenceWithoutChangingCurves()
        Dim data = MakeRange(7, 11, {
            Row(1, 1, "A", "S1"), Row(2, 1, "A", "S2"), Row(2, 0, "A", "S1"), Row(4, 0, "A", "S2"),
            Row(1, 0, "B", "S2"), Row(2, 1, "B", "S1"), Row(3, 1, "B", "S2"), Row(4, 1, "B", "S1")})
        Dim pooled = SurvivalApplicationService.RunRange(data, MakeOptions(SurvivalAnalysisMode.KaplanMeier, True, False))
        Dim stratified = SurvivalApplicationService.RunRange(data, MakeOptions(SurvivalAnalysisMode.LogRank, True, True))
        Dim pooledTest = Table(pooled, "Log-rank test")
        Dim strataTest = Table(stratified, "Stratified log-rank test")
        Assert.AreEqual(10.0R / 101.0R, Value(pooledTest, 1, 1), 0.000000000001R)
        Assert.AreEqual(0.753021042177324R, Value(pooledTest, 3, 1), 0.000000000001R)
        Assert.AreEqual(0.0R, Value(strataTest, 1, 1), 0.000000000001R)
        Assert.AreEqual(1.0R, Value(strataTest, 3, 1), 0.000000000001R)
        Assert.AreEqual(1, CInt(Cell(strataTest, 2, 1)))
        Assert.AreEqual(4, strataTest.PvalueCells.Single().BodyRow)
        Assert.AreEqual("A", stratified.Geometry(0).Group)
        CollectionAssert.AreEqual(pooled.Geometry(0).Probabilities.ToArray(), stratified.Geometry(0).Probabilities.ToArray())
        Dim curves = Table(stratified, "Survival curve table")
        Assert.AreEqual(3, CInt(Cell(curves, 1, 2)))
        Assert.AreEqual(1, CInt(Cell(curves, 1, 3)))
        Assert.AreEqual(1, CInt(Cell(curves, 1, 4)))
        Assert.AreEqual(0.5R, Value(curves, 1, 5), 0.000000000001R)
        Assert.IsNull(Cell(Table(pooled, "Median survival time"), 0, 3))
        CollectionAssert.AreEqual(Enumerable.Range(7, 8).ToArray(), stratified.Input.Input.Time.RowIds)
        Assert.AreEqual(14, stratified.Input.Input.SourceAt(8, SurvivalRole.Stratum).WorksheetColumn)
    End Sub

    <TestMethod>
    Public Sub PhysicalIntersectionAndWholeRowOmissionRetainOriginalRanges()
        Dim joined As New SpreadsheetRangeSetData With {.Ranges = New List(Of SpreadsheetRangeData) From {
            MakeRange(7, 2, {Row(0), Row(1), Row(2), Row(3), Row(4)}),
            MakeRange(8, 6, {Row(1), New Object() {Nothing}, Row(0), Row(1)}),
            MakeRange(7, 12, {Row("A"), Row("A"), Row("A"), Row("B"), Row("B"), Row("C")})
        }}
        Dim options = MakeOptions(SurvivalAnalysisMode.KaplanMeier, True, False)
        Dim parsed = SurvivalApplicationService.Prepare(joined, options)
        Assert.IsTrue(parsed.Success)
        CollectionAssert.AreEqual({8, 10, 11}, parsed.Data.Input.Time.RowIds)
        CollectionAssert.AreEqual({7, 9, 12}, parsed.Data.ExcludedRowIds.ToArray())
        Dim origin = parsed.Data.Input.SourceAt(10, SurvivalRole.Status)
        Assert.AreEqual(3, origin.SelectedRow)
        Assert.AreEqual(6, origin.WorksheetColumn)
        Assert.AreEqual("R8C6", origin.Address)
        Dim result = SurvivalApplicationService.Run(parsed.Data, options)
        Assert.AreEqual(1.0R, result.Geometry(0).Times.Last())
        Dim withHeader = New SurvivalAnalysisOptions(options.Mode, options.Roles, SpreadsheetHeaderMode.Required, options.Missing, options.Options)
        Assert.IsFalse(SurvivalApplicationService.Prepare(joined, withHeader).Success)
    End Sub

    <TestMethod>
    Public Sub InvalidStatusIsRefusedEvenWhenAnotherRoleIsBlank()
        Dim range = MakeRange(31, 8, {
            Row(Nothing, 1.25R), Row(0, SpreadsheetCellValue.ErrorCell("#N/A", "native-na")), Row(-1, 1), Row(2, "1")})
        Dim parsed = SurvivalApplicationService.Prepare(range, MakeOptions(SurvivalAnalysisMode.KaplanMeier, False, False))
        Assert.IsFalse(parsed.Success)
        Assert.IsNull(parsed.Data)
        CollectionAssert.AreEqual({31, 32, 33, 34}, parsed.Validation.Issues.Select(Function(issue) issue.WorksheetRow).ToArray())
        Assert.AreEqual("survival.status", parsed.Validation.Issues(0).Code)
        Assert.AreEqual(9, parsed.Validation.Issues(0).WorksheetColumn)
        StringAssert.Contains(parsed.Validation.Issues(1).Message, "#N/A")
    End Sub

    <TestMethod>
    Public Sub MixedGroupLabelsStaySeparateAndSourceLabelsUnmodified()
        Dim range = MakeRange(7, 3, {
            Row(1, 1, "1"), Row(2, 0, 1), Row(3, 0, "1 [text]"), Row(4, 1, "1")})
        Dim options = MakeOptions(SurvivalAnalysisMode.KaplanMeier, True, False)
        Dim parsed = SurvivalApplicationService.Prepare(range, options)
        Assert.IsTrue(parsed.Success)
        CollectionAssert.AreEqual({"1 [text] 2", "1 [number]", "1 [text]"}, parsed.Data.Input.GroupLabels)
        Assert.AreEqual("1", parsed.Data.Input.Provenance.Data.Rows(0)(2).TextValue)
    End Sub

    <TestMethod>
    Public Sub EventlessStratumRetainsOriginalRowsAndProducesTheSupportedComparison()
        Dim range = MakeRange(7, 2, {
            Row(0, 1, "A", "S1"), Row(2, 1, "A", "S1"),
            Row(1, 1, "B", "S1"), Row(3, 1, "B", "S1"), Row(0, 0, "A", "S2")})
        Dim result = SurvivalApplicationService.RunRange(range, MakeOptions(SurvivalAnalysisMode.LogRank, True, True))
        Assert.AreEqual(8.0R / 13.0R, Value(Table(result, "Stratified log-rank test"), 1, 1), 0.000000000001R)
        Assert.AreEqual(0.432767580667785R, Value(Table(result, "Stratified log-rank test"), 3, 1), 0.000000000001R)
        CollectionAssert.AreEqual({"S1", "S2"}, result.Input.Input.StratumLabels)
        Assert.AreEqual(1, CInt(Cell(Table(result, "Survival summary"), 0, 3)))
        Assert.AreEqual(2.0R / 3.0R, result.Geometry.Single(Function(series) series.Role = KaplanMeierSeriesRole.Censor).
            Probabilities.Single().Value, 0.000000000001R)
    End Sub

    <TestMethod>
    Public Sub TiedCompleteFailuresAndAllCensoredGroupsKeepDescriptiveOutput()
        Dim full = MakeRange(7, 2, {Row(2, 1, "A"), Row(2, 1, "B")})
        Dim options = MakeOptions(SurvivalAnalysisMode.LogRank, True, False)
        Dim result = SurvivalApplicationService.RunRange(full, options)
        Assert.IsNull(Cell(Table(result, "Log-rank test"), 1, 1))
        Assert.IsNull(Cell(Table(result, "Log-rank test"), 3, 1))
        Assert.AreEqual(2.0R, Value(Table(result, "Median survival time"), 0, 1))
        Assert.IsNull(Cell(Table(result, "Median survival time"), 0, 2))
        Assert.IsNull(Cell(Table(result, "Median survival time"), 0, 3))
        Assert.AreEqual(0.0R, result.Geometry(0).Probabilities.Last().Value)
        full.Rows(1)(1) = SpreadsheetCellValue.NumberCell(0)
        result = SurvivalApplicationService.RunRange(full, options)
        Assert.IsNull(Cell(Table(result, "Median survival time"), 1, 1))
        Assert.AreEqual(1.0R, result.Geometry(1).Probabilities.Last().Value)
    End Sub

    <TestMethod>
    Public Sub CurveArtifactRoundTripsTimeZeroTiesCensorsAndPlotOptions()
        Dim source = MakeRange(2, 4, {
            Row(0, 0, "A"), Row(0, 1, "A"), Row(0, 1, "A"), Row(4, 0, "A"), Row(5, 0, "A"), Row(6, 1, "A")})
        Dim options = New SurvivalAnalysisOptions(SurvivalAnalysisMode.KaplanMeier, New SurvivalRoleColumns(0, 1, 2),
            SpreadsheetHeaderMode.None, SpreadsheetIncompleteObservationPolicy.Skip,
            New SurvivalOptions With {.DisplayTitle = True, .Title = "Prežitie", .XUnits = "weeks", .ShowLegend = False})
        Dim result = SurvivalApplicationService.RunRange(source, options)
        Dim envelope As New OutputDocument({result.PlotArtifact})
        Dim serialized = PortableOutputCodec.WriteDocument(envelope)
        Dim restored = DirectCast(PortableOutputCodec.ReadDocument(serialized).Artifacts.Single(), OutputPlotArtifact).Data.KaplanMeier
        Assert.AreEqual("Prežitie", restored.Options.Title)
        Assert.AreEqual("weeks", restored.Options.XUnits)
        Assert.IsFalse(restored.Options.ShowLegend)
        Assert.IsFalse(restored.Stratified)
        Dim curve = restored.Geometry(0)
        Assert.AreEqual(6.0R, curve.Times.Last())
        Assert.AreEqual(0.0R, curve.Probabilities.Last().Value)
        Dim censor = restored.Geometry.Single(Function(series) series.Role = KaplanMeierSeriesRole.Censor)
        CollectionAssert.AreEqual({0.0R, 4.0R, 5.0R}, censor.Times.ToArray())
        Assert.AreEqual(2.0R / 3.0R, censor.Probabilities.First().Value, 0.000000000001R)
        Dim upper = restored.Geometry.Single(Function(series) series.Role = KaplanMeierSeriesRole.UpperConfidence)
        Assert.IsFalse(upper.Probabilities.First().HasValue)
        Assert.IsFalse(upper.Probabilities.Last().HasValue)
        Assert.IsTrue(upper.Probabilities.Any(Function(value) value.HasValue))
    End Sub

    <TestMethod>
    Public Sub MedianUsesFirstCrossingAndSupportedBoundsAtTwoAlphaLevels()
        Dim source = MakeRange(2, 4, Enumerable.Range(1, 20).Select(Function(time) New Object() {time, 1}).ToArray())
        For Each alpha In {0.05R, 0.10R}
            Dim options As New SurvivalAnalysisOptions(SurvivalAnalysisMode.KaplanMeier, New SurvivalRoleColumns(0, 1),
                SpreadsheetHeaderMode.None, SpreadsheetIncompleteObservationPolicy.Skip, New SurvivalOptions With {.Alpha = alpha})
            Dim result = SurvivalApplicationService.RunRange(source, options)
            Dim medians = Table(result, "Median survival time")
            Assert.AreEqual(10.0R, Value(medians, 0, 1))
            Assert.AreEqual(If(alpha = 0.05R, 6.0R, 7.0R), Value(medians, 0, 2))
            Assert.AreEqual(If(alpha = 0.05R, 15.0R, 14.0R), Value(medians, 0, 3))
        Next
    End Sub

    <TestMethod>
    Public Sub WithholdsNearHalfMedianWhenRoundingCanMoveTheCrossing()
        Dim source = MakeRange(2, 4, Enumerable.Range(1, 24).Select(Function(time) New Object() {time, 1}).ToArray())
        Dim result = SurvivalApplicationService.RunRange(source, MakeOptions(SurvivalAnalysisMode.KaplanMeier, False, False))
        Dim medians = Table(result, "Median survival time")
        Assert.IsNull(Cell(medians, 0, 1))
        Assert.IsNotNull(Cell(medians, 0, 2))
        Assert.IsNotNull(Cell(medians, 0, 3))
        Assert.IsTrue(result.Document.Warnings.Any(Function(warning) warning.Code = "survival.median.crossing.unavailable"))
        Assert.AreEqual(0.5R, Value(Table(result, "Survival curve table"), 11, 5), 1.0E-15R)

        Dim grouped = MakeRange(2, 4, Enumerable.Range(1, 24).
            Select(Function(time) Row(time, 1, If(time <= 8, "A", "B"))).ToArray())
        result = SurvivalApplicationService.RunRange(grouped, MakeOptions(SurvivalAnalysisMode.KaplanMeier, True, False))
        Assert.IsNull(Cell(Table(result, "Test for equality of median survival times"), 0, 1))
    End Sub

    <TestMethod>
    Public Sub FixedTimeKeepsSupportedDifferenceWhenNativeTailLosesPrecision()
        Dim source = MakeRange(2, 4, Enumerable.Range(0, 128).
            Select(Function(i) If(i < 64, Row(If(i < 63, 1, 2), If(i < 63, 1, 0), "A"),
                Row(If(i < 73, 1, 2), If(i < 73, 1, 0), "B"))).ToArray())
        Dim result = SurvivalApplicationService.RunRange(source, MakeOptions(SurvivalAnalysisMode.KaplanMeier, True, False))
        Dim comparison = Table(result, "Comparison of curves at fixed time points")
        Assert.AreEqual(1.0R, Value(comparison, 0, 0))
        Assert.AreEqual(-0.84375R, Value(comparison, 0, 1), 1.0E-14R)
        Assert.IsNull(Cell(comparison, 0, 2))
    End Sub

    <TestMethod>
    Public Sub WithholdsFalseZeroTailAndMisalignedMedianTestWithoutLosingStatistic()
        Dim source = MakeRange(2, 4, Enumerable.Range(0, 80).
            Select(Function(index) If(index < 40, New Object() {1, 1, "A"}, New Object() {2, 1, "B"})).ToArray())
        Dim options = MakeOptions(SurvivalAnalysisMode.KaplanMeier, True, False)
        Dim result = SurvivalApplicationService.RunRange(source, options)
        Assert.AreEqual(79.0R, Value(Table(result, "Log-rank test"), 1, 1), 0.000000000001R)
        Assert.IsNull(Cell(Table(result, "Log-rank test"), 3, 1))
        Assert.IsTrue(result.Document.Warnings.Any(Function(warning) warning.Code = "survival.comparison.unavailable"))
        Dim smallTail = MakeRange(2, 4, Enumerable.Range(0, 68).
            Select(Function(index) If(index < 34, New Object() {1, 1, "A"}, New Object() {2, 1, "B"})).ToArray())
        result = SurvivalApplicationService.RunRange(smallTail, options)
        Assert.AreEqual(67.0R, Value(Table(result, "Log-rank test"), 1, 1), 0.000000000001R)
        Assert.IsNull(Cell(Table(result, "Log-rank test"), 3, 1))
        Dim wrongOrder = MakeRange(2, 4, {Row(2, 1, "A"), Row(3, 1, "A"), Row(1, 1, "B")})
        result = SurvivalApplicationService.RunRange(wrongOrder, options)
        Assert.IsNull(Cell(Table(result, "Test for equality of median survival times"), 0, 1))
    End Sub

    Private Shared Function MakeOptions(mode As SurvivalAnalysisMode, grouped As Boolean, stratified As Boolean) As SurvivalAnalysisOptions
        Return New SurvivalAnalysisOptions(mode, New SurvivalRoleColumns(0, 1, If(grouped, 2, -1), If(stratified, 3, -1)),
            SpreadsheetHeaderMode.None, SpreadsheetIncompleteObservationPolicy.Skip, New SurvivalOptions())
    End Function

    Private Shared Function Row(ParamArray values As Object()) As Object()
        Return values
    End Function

    Private Shared Function MakeRange(startRow As Integer, startColumn As Integer, rows As Object()()) As SpreadsheetRangeData
        Dim range As New SpreadsheetRangeData With {.StartRow = startRow, .StartColumn = startColumn, .WorksheetName = "Data",
            .WorksheetId = "data", .WorkbookId = "workbook", .Address = $"R{startRow}C{startColumn}",
            .AddressDialect = SpreadsheetAddressDialect.HostNative, .RowCount = rows.Length, .ColumnCount = rows(0).Length}
        For Each cells In rows
            range.Rows.Add(cells.Select(Function(entry)
                                          If entry Is Nothing Then Return SpreadsheetCellValue.BlankCell()
                                          If TypeOf entry Is SpreadsheetCellValue Then Return DirectCast(entry, SpreadsheetCellValue)
                                          If TypeOf entry Is String Then Return SpreadsheetCellValue.TextCell(CStr(entry))
                                          Return SpreadsheetCellValue.NumberCell(CDbl(entry))
                                      End Function).ToList())
        Next
        Return range
    End Function

    Private Shared Function Table(result As SurvivalAnalysisResult, title As String) As ResultTableOutputModel
        Return result.Document.Tables.Select(Function(artifact) artifact.Model).Single(Function(model) Object.Equals(model.Values(0, 0), title))
    End Function

    Private Shared Function Cell(model As ResultTableOutputModel, row As Integer, column As Integer) As Object
        Return model.Values(model.TitleRows + model.HeaderTopRows + row, column)
    End Function

    Private Shared Function Value(model As ResultTableOutputModel, row As Integer, column As Integer) As Double
        Dim entry = Cell(model, row, column)
        Assert.IsNotNull(entry)
        Return CDbl(entry)
    End Function
End Class
