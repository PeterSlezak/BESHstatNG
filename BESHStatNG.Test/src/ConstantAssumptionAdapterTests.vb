Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports ExcelDna.Integration
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports Udfs = BESHStatNG.WorksheetFunctions

<TestClass><DoNotParallelize>
Public Class ConstantAssumptionAdapterTests
    Private NotInheritable Class WriterRecorder
        Inherits ExcelDnaResultWriter
        Friend ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Friend Sub New()
            MyBase.New(3, 4)
        End Sub
        Friend Overrides Sub EnsureOutputWorksheet()
            Assert.IsNull(Global.BESHStatNG.AppInfrastructure.AppGlobals.app)
        End Sub
        Friend Overrides Sub WriteNativeOutputBlock(block As ResultTableOutputBlock, presentation As ResultTablePresentationIntent,
                                                    numberFormat As String, alpha As Double?, autoFit As Boolean,
                                                    Optional bounds As OutputRectangle = Nothing)
            Blocks.Add(block)
        End Sub
    End Class

    <TestMethod>
    Public Sub OriginalFixedKsFullDescriptiveBoxAndActualWriterRetainOtherGroups()
        Dim data As New MultiGroupsUnpairedData With {.X = {New Double() {1, 1, 2, 3, 4}, New Double() {7, 7, 7, 7, 7}, New Double() {1, 2, 3, 4, 5}}, .varNames = {"tied", "constant", "untied"}}
        Dim result = WindowsAssumptionReportAdapter.Prepare(data, New AssumptionReportOptions(AssumptionReportKind.Normality,
            New KolmogorovSmirnovNormalityOptions(KolmogorovSmirnovNormalityMode.FixedNormal, 2, 2, 1999, 2731263UI), True, True, 0.05R))
        Assert.AreEqual(6, result.Tables.Count) : Assert.IsNotNull(result.Box)
        Assert.IsTrue(result.Computation.KolmogorovSmirnov.All(Function(g) g.PValue.HasValue))
        Dim writer As New WriterRecorder
        Dim processor As New ProcessListofResultTables(result.Tables)
        processor.writeToSheet(writer, True)
        Assert.IsTrue(writer.Blocks.Count >= result.Tables.Count)
        Assert.IsInstanceOfType(writer.Blocks(0).Model.Values(3, 2), GetType(String))
        Assert.IsInstanceOfType(writer.Blocks(0).Model.Values(3, 3), GetType(Double))
        Dim summary = writer.Blocks(4).Model
        Assert.AreEqual(7.0R, CDbl(summary.Values(3, 2)))
        Assert.IsTrue(Double.IsNaN(CDbl(result.Tables(4).ToOutputModel().Values(18, 2))))
        Assert.AreEqual("#N/A", CStr(summary.Values(18, 2)), "Existing Windows writer materializes typed NaN as unavailable display text.")
        For row = 0 To summary.RowCount - 1
            Console.WriteLine("CONSTANT_WRITER_CELL row={0} label={1} type={2} value={3}", row, summary.Values(row, 0), If(summary.Values(row, 2)?.GetType().FullName, "Nothing"), summary.Values(row, 2))
        Next
        'The GUI SW-off selection uses this actual adapter with selected fields.
        Dim selected = WindowsAssumptionReportAdapter.Descriptive(data, {"n", "mean", "sd"}).ToOutputModel()
        Assert.AreEqual(5, selected.RowCount)
        Assert.AreEqual(7.0R, CDbl(selected.Values(3, 2)))
    End Sub
    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ShippingImportAndReportRetainAdmittedConstantsAndOtherGroups(byId As Boolean)
        Dim data As MultiGroupsUnpairedData, errorText As String = ""
        If byId Then
            Dim imported As New DataObj
            imported.DataImportRawMatrix(New Object(,) {{"C", 7.0R}, {"C", Nothing}, {"C", 7.0R}, {"C", 7.0R}, {"C", 7.0R},
                {"V", 1.0R}, {"V", 2.0R}, {"V", 3.0R}, {"V", 4.0R}, {"V", 5.0R}}, {"id", "value"}, CharCols:=0, firstSourceRow:=101)
            Assert.AreEqual(10, imported.RawData.GetLength(0) - 101, "RawData remains indexed by source row, including its prefix.")
            data = WindowsUnivariateInputAdapter.SelectById(imported, errorText)
        Else
            Dim constant As New DataObj, ordinary As New DataObj
            constant.DataImportRawMatrix(New Object(,) {{7.0R}, {Nothing}, {7.0R}, {7.0R}, {7.0R}}, {"C"}, firstSourceRow:=101)
            ordinary.DataImportRawMatrix(New Object(,) {{1.0R}, {2.0R}, {3.0R}, {4.0R}, {5.0R}}, {"V"}, firstSourceRow:=101)
            Assert.AreEqual(5, constant.RawData.GetLength(0) - 101)
            data = WindowsUnivariateInputAdapter.SelectColumns({constant, ordinary}, errorText)
        End If
        Assert.AreEqual("", errorText)
        CollectionAssert.AreEqual(New Double() {7, 7, 7, 7}, data.X(0))
        Assert.AreEqual(9, data.X.Sum(Function(g) g.Length))
        Dim original = WindowsUnivariateInputAdapter.GetOriginalSelection(data)
        CollectionAssert.AreEqual(New Integer() {101, 103, 104, 105}, original.Sources.Where(Function(s) s.GroupIndex = 0).Select(Function(s) s.WorksheetRow).ToArray())
        For mode = 0 To 2
            For Each descriptive In {False, True}
                Dim options = If(mode = 0, New AssumptionReportOptions(AssumptionReportKind.Normality, descriptive:=descriptive),
                    New AssumptionReportOptions(AssumptionReportKind.Normality,
                        New KolmogorovSmirnovNormalityOptions(If(mode = 1, KolmogorovSmirnovNormalityMode.FixedNormal, KolmogorovSmirnovNormalityMode.FittedNormalMonteCarlo), 2, 2, 1999, 2731263UI), descriptive, False, 0.05R))
                Dim prepared = WindowsAssumptionReportAdapter.Prepare(data, options)
                Assert.IsTrue(prepared.Computation.Success)
                Dim model = prepared.Tables(0).ToOutputModel()
                Assert.IsInstanceOfType(model.Values(3, 1), GetType(String))
                Assert.IsInstanceOfType(model.Values(3, 2), GetType(Double))
                Assert.IsTrue(prepared.Computation.Validation.Issues.Any(Function(i) i.Code = "NORMALITY_SW_UNAVAILABLE"))
            Next
        Next
        Dim summary = WindowsAssumptionReportAdapter.Descriptive(data).ToOutputModel()
        Assert.AreEqual(7.0R, CDbl(summary.Values(3, 1)))
        Assert.AreEqual(0.0R, CDbl(summary.Values(5, 1)))
        Assert.IsTrue(Double.IsNaN(CDbl(summary.Values(18, 1))))
    End Sub

    <DataTestMethod><DataRow(0)><DataRow(1)><DataRow(2)>
    Public Sub MixedNormalPlotGroupsPreserveValidOwnedChartsAndDescriptives(position As Integer)
        For Each count In {1, 4}
        For Each score In {"Blom", "Rankit", "Van Der Waerden"}
            For Each line In {"SPSS", "OLS", "R"}
                Dim groups As Double()() = {ConstantAssumptionReportTests.Ordinary(), ConstantAssumptionReportTests.Ordinary(), ConstantAssumptionReportTests.Ordinary()}
                groups(position) = Enumerable.Repeat(7.0R, count).ToArray()
                Dim names = {"first", "middle", "last"}
                Dim plots = groups.Select(Function(values, i)
                                              Dim plot As New graphics.NormalPlot(values, names(i))
                                              plot.compute(score) : plot.computeRefLIne(line)
                                              Return plot
                                          End Function).ToList()
                Dim plans = graphics.DetrendedNormalPlotChart.BuildPlansOnce(plots, names, True)
                Assert.IsFalse(plans(position).Available)
                Dim created As New List(Of Object), deleted As New List(Of Object), writes = 0
                Dim callbacks As New graphics.NormalPlotChartRun.Callbacks(
                    Function(i, left, top)
                        If plots(i).IsConstant Then plots(i).addChartAt(Nothing, left, top) 'must refuse before COM
                        Dim handle As New Object : created.Add(handle) : Return handle
                    End Function,
                    Function(i, left, top)
                        Assert.AreNotEqual(position, i)
                        Dim handle As New Object : created.Add(handle) : Return handle
                    End Function,
                    Sub()
                        Dim data As New MultiGroupsUnpairedData With {.X = groups, .varNames = names}
                        Dim writer As New WriterRecorder
                        Dim processor As New ProcessListofResultTables(New List(Of ResultTable) From {WindowsAssumptionReportAdapter.Descriptive(data)})
                        processor.writeToSheet(writer, True) : writes += 1
                        Assert.AreEqual(7.0R, CDbl(writer.Blocks(0).Model.Values(3, position + 1)))
                    End Sub,
                    Function() True, Function(after) New Double() {1, 2}, Function(handle) New Double() {480, 300},
                    Sub(handle, left, top, width, height)
                        Assert.IsTrue(created.Contains(handle))
                    End Sub,
                    Sub(handle) deleted.Add(handle))
                Dim run = graphics.NormalPlotChartRun.Execute(New graphics.NormalPlotChartSelection(True, True, True), names, plans, callbacks)
                Assert.AreEqual(4, run.Created.Count) : Assert.AreEqual(4, run.Placed.Count)
                Assert.IsTrue(run.Created.All(Function(entry) entry.VariableIndex <> position))
                Assert.AreEqual(0, deleted.Count) : Assert.AreEqual(1, writes)
                Assert.AreEqual(2, run.Notices.Count)
            Next
        Next
        Next
    End Sub

    <TestMethod>
    Public Sub DescriptiveOnlyNormalPlotAndOutlierRoutesKeepUnavailableGeometry()
        Dim values As Double() = {7, 7, 7, 7}, data As New MultiGroupsUnpairedData With {.X = {values}, .varNames = {"constant"}}
        Dim selection As New graphics.NormalPlotChartSelection(False, False, True)
        Assert.AreEqual(graphics.NormalPlotRoute.DescriptiveOnly, selection.Route)
        Dim summary = WindowsAssumptionReportAdapter.Descriptive(data)
        Assert.AreEqual(7.0R, CDbl(summary.ToOutputModel().Values(3, 1)))
        For Each line In {"SPSS", "OLS", "R"}
            Dim plot As New graphics.NormalPlot(DirectCast(values.Clone(), Double()), "constant")
            plot.compute("Blom")
            plot.computeRefLIne(line)
            Assert.IsFalse(plot.DetrendedSpec().Available)
            Assert.IsTrue(plot.IsConstant)
            Assert.ThrowsException(Of InvalidOperationException)(Sub() plot.addChart(Nothing))
            Assert.ThrowsException(Of InvalidOperationException)(Sub() plot.addChartAt(Nothing, 0, 0))
        Next
        For Each descriptive In {False, True}
            Dim prepared = WindowsAssumptionReportAdapter.Prepare(data, New AssumptionReportOptions(AssumptionReportKind.Outliers,
                outlierMethod:=AssumptionOutlierMethod.Grubbs, descriptive:=descriptive))
            Assert.IsFalse(prepared.Computation.GrubbsResults(0).PreparePlot().Available)
            Assert.AreEqual(If(descriptive, 2, 1), prepared.Tables.Count)
        Next
        Dim cells As Object(,) = {{7.0R}, {7.0R}, {7.0R}, {7.0R}}
        Assert.AreEqual(ExcelError.ExcelErrorNum, DirectCast(Udfs.AssumptionsUDFs.SHAPIRO_WILK(cells), ExcelError))
    End Sub
End Class
