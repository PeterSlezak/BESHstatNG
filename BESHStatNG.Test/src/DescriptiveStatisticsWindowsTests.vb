Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass> <DoNotParallelize>
Public Class DescriptiveStatisticsWindowsTests
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualNativeAdapterAndTypedRouteShareEverySelectedTableCell(box As Boolean)
        Dim data As New MultiGroupsUnpairedData With {.X = {New Double() {5, 1, 4, 2, 3}, New Double() {2, 9, 2, 5}}, .varNames = {"Žltý", "同"}}
        Dim original As New AssumptionReportInput(data.X, data.varNames, {New UnivariateObservationSource(0, 0, 2, 1, 102, 7, "book", "sheet", "Žltý", "G101:H106")})
        WindowsUnivariateInputAdapter.AttachOriginalSelection(data, original)
        Dim options As New DescriptiveStatisticsAnalysisOptions(includeBoxPlot:=box)
        Dim portable = DescriptiveStatisticsApplicationService.Run(New SourcedGroupedNumericData(original.Names, original.Groups, original.Sources), options)
        Dim native = WindowsAssumptionReportAdapter.Prepare(data, New AssumptionReportOptions(AssumptionReportKind.Descriptive, statistics:=options.Summary.StorageKeys, boxSummary:=box))
        Assert.AreEqual(portable.Tables.Count, native.Tables.Count)
        For i = 0 To native.Tables.Count - 1
            SameModel(portable.Tables(i).Model, native.Tables(i).ToOutputModel())
        Next
        'Original physical coordinates survive independently of legacy sorted scratch.
        Assert.AreEqual(102, original.Sources(0).WorksheetRow)
        CollectionAssert.AreEqual(New Double() {1, 2, 3, 4, 5}, data.X(0))
        If box Then
            Assert.AreSame(native.Computation.BoxPlot, GetType(graphics.BoxPlot).GetField("pPrepared", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).GetValue(native.Box))
            Dim shape As New StandardBoxPlotCommandTests.RecordedBoxShape
            native.Box.RenderAllocatedBox(shape, Nothing, portable.BoxPlot.Axis)
            CollectionAssert.AreEqual(original.Names, DirectCast(shape.Chart.SeriesCollection(1).XValues, String()))
            CollectionAssert.AreEqual(portable.BoxPlot.Groups.Select(Function(g) g.Aggregate.Mean).ToArray(), DirectCast(shape.Chart.SeriesCollection(8).Values, Double()))
            CollectionAssert.AreEqual(portable.BoxPlot.Groups.Select(Function(g) g.LowerWhiskerLength).ToArray(), DirectCast(shape.Chart.SeriesCollection(7).Errors(0)(4), Double()))
            StringAssert.Contains(shape.AlternativeText, "Whiskers describe spread, not confidence intervals")
        Else
            Assert.IsNull(native.Box)
        End If
        Assert.ThrowsException(Of OperationCanceledException)(Function() WindowsAssumptionReportAdapter.Prepare(data,
            New AssumptionReportOptions(AssumptionReportKind.Descriptive), New CancellationToken(True)))
    End Sub
    Private Shared Sub SameModel(expected As ResultTableOutputModel, actual As ResultTableOutputModel)
        Assert.AreEqual(expected.RowCount, actual.RowCount) : Assert.AreEqual(expected.ColumnCount, actual.ColumnCount)
        Assert.AreEqual(expected.TitleRows, actual.TitleRows) : Assert.AreEqual(expected.HeaderTopRows, actual.HeaderTopRows)
        Assert.AreEqual(expected.HeaderLeftColumns, actual.HeaderLeftColumns) : Assert.AreEqual(expected.FooterRows, actual.FooterRows)
        For row = 0 To expected.RowCount - 1
            For col = 0 To expected.ColumnCount - 1
                Dim a = expected.Values(row, col), b = actual.Values(row, col)
                Assert.AreEqual(a, b, row & "," & col)
                If a IsNot Nothing Then Assert.AreEqual(a.GetType(), b.GetType())
                If TypeOf a Is Double Then Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(a)), BitConverter.DoubleToInt64Bits(CDbl(b)))
            Next
        Next
        CollectionAssert.AreEqual(expected.PvalueCells.Select(Function(c) c.BodyRow & "," & c.BodyColumn).ToArray(), actual.PvalueCells.Select(Function(c) c.BodyRow & "," & c.BodyColumn).ToArray())
    End Sub
    <TestMethod>
    Public Sub ActualFormDefaultsMatchStandaloneTypedDefaults()
        Using form As New UibyID(HelpTopic.DescriptiveStatistics)
            For Each checkbox In {form.ckN, form.ckMean, form.ckMedian, form.ckCV, form.ckVariance, form.ckSD, form.ckSEM,
                form.ckSkewness, form.ckKurtosis, form.ckQ1, form.ckQ3, form.ckIQR, form.ckMin, form.ckMax, form.ckRange, form.ckShapiroWilk, form.ckBoxPlot_Descriptive}
                Assert.IsTrue(checkbox.Checked, checkbox.Name)
            Next
            Assert.IsTrue(form.optByID.Checked)
            Dim defaults As New DescriptiveStatisticsAnalysisOptions()
            Assert.AreEqual(16, defaults.Summary.Statistics.Count) : Assert.IsTrue(defaults.IncludeBoxPlot)
        End Using
    End Sub
    <TestMethod>
    Public Sub ExplicitLegacyEmptySelectionRemainsAHeaderOnlyCompatibilityTable()
        Dim data As New MultiGroupsUnpairedData With {.X = {New Double() {1, 2, 3, 4}}, .varNames = {"one"}}
        Dim native = WindowsAssumptionReportAdapter.Prepare(data, New AssumptionReportOptions(AssumptionReportKind.Descriptive, statistics:=Array.Empty(Of String)()))
        Assert.AreEqual(1, native.Tables.Count)
        Assert.AreEqual(2, native.Tables(0).ToOutputModel().RowCount)
        Assert.IsNull(native.Box)
    End Sub
End Class
