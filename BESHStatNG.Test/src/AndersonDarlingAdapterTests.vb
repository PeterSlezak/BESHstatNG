Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.WorksheetFunctions
Imports ExcelDna.Integration
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass><DoNotParallelize>
Public Class AndersonDarlingAdapterTests
    Private NotInheritable Class NativeRecorder
        Inherits ExcelDnaResultWriter
        Friend ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Friend ReadOnly Presentations As New List(Of ResultTablePresentationIntent)
        Friend ReadOnly Formats As New List(Of String)
        Friend ReadOnly Alphas As New List(Of Double?)
        Friend Sub New()
            MyBase.New(3, 4)
        End Sub
        Friend Overrides Sub EnsureOutputWorksheet()
            Assert.IsNull(AppGlobals.app, "Managed writer seam must not acquire Excel.")
        End Sub
        Friend Overrides Sub WriteNativeOutputBlock(block As ResultTableOutputBlock, presentation As ResultTablePresentationIntent,
                                                    numberFormat As String, alpha As Double?, autoFit As Boolean,
                                                    Optional bounds As OutputRectangle = Nothing)
            Blocks.Add(block) : Presentations.Add(presentation)
            Formats.Add(numberFormat) : Alphas.Add(alpha)
        End Sub
    End Class

    <DataTestMethod><DataRow(False, "")><DataRow(True, "")><DataRow(False, "sk-SK")><DataRow(True, "sk-SK")>
    Public Sub ActualExportAndMaterializerKeepNumericProbabilityAndTiedLabel(tied As Boolean, cultureName As String)
        Assert.IsNull(AppGlobals.app)
        Dim old = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = If(cultureName = "", CultureInfo.InvariantCulture, CultureInfo.GetCultureInfo(cultureName))
            Dim sample = If(tied, AndersonDarlingReportTests.Tied(), AndersonDarlingReportTests.Ordinary())
            Dim input(sample.Length + 1, 0) As Object
            input(0, 0) = "Header"
            For row = 0 To sample.Length - 1 : input(row + 1, 0) = sample(row) : Next
            input(sample.Length + 1, 0) = "ignored nonnumeric cell"
            Dim before = sample.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray()
            Dim result = DirectCast(AssumptionsUDFs.ANDERSON_DARLING(input), Object(,))
            Assert.AreEqual(3, result.GetLength(0)) : Assert.AreEqual(2, result.GetLength(1))
            Assert.AreEqual("Adjusted AD statistic", result(1, 0))
            Assert.IsInstanceOfType(result(1, 1), GetType(Double))
            Assert.IsInstanceOfType(result(2, 1), GetType(Double), "The actual AD materializer must not replace a calibrated probability by display text.")
            Assert.AreEqual(If(tied, 0.3777598505628037R, 0.9809940431783810R), CDbl(result(2, 1)), 2.0E-12R)
            StringAssert.StartsWith(CStr(result(2, 0)), "Approximate upper-tail p-value")
            Assert.AreEqual(tied, CStr(result(2, 0)).Length > "Approximate upper-tail p-value".Length)
            For row = 0 To sample.Length - 1
                Assert.AreEqual(before(row), BitConverter.DoubleToInt64Bits(CDbl(input(row + 1, 0))))
            Next
        Finally
            CultureInfo.CurrentCulture = old
        End Try
    End Sub

    <TestMethod>
    Public Sub ActualExportKeepsPartialUnavailableAndEstablishedScalarFaults()
        Dim sample = AndersonDarlingReportTests.OutsideCalibration()
        Dim input(sample.Length - 1, 0) As Object
        For row = 0 To sample.Length - 1 : input(row, 0) = sample(row) : Next
        Dim result = DirectCast(AssumptionsUDFs.ANDERSON_DARLING(input), Object(,))
        Assert.AreEqual(2.71219767015809R, CDbl(result(1, 1)), 1.0E-12R)
        Assert.IsInstanceOfType(result(2, 1), GetType(String))
        Assert.IsFalse(ExcelDnaResultWriter.LegacyPValueIsHighlighted(result(2, 1), 0.05, CultureInfo.InvariantCulture))
        For Each values In {New Double() {4, 4, 4, 4, 4, 4, 4, 4}, New Double() {1, 2, 3, 4, 5, 6, 7}}
            Dim raw(values.Length - 1, 0) As Object
            For row = 0 To values.Length - 1 : raw(row, 0) = values(row) : Next
            Assert.AreEqual(ExcelError.ExcelErrorNum, AssumptionsUDFs.ANDERSON_DARLING(raw))
        Next
        Assert.AreEqual(ExcelError.ExcelErrorValue, AssumptionsUDFs.ANDERSON_DARLING(New Object(,) {{1, 2}, {3, 4}}))
        Assert.IsNull(AppGlobals.app)
    End Sub

    <DataTestMethod><DataRow(False, False)><DataRow(True, False)><DataRow(False, True)><DataRow(True, True)>
    Public Sub ActualGroupedFormAdmissionWholeAndBoundedReachSameAdReport(wide As Boolean, ks As Boolean)
        Dim captures As New List(Of Object(,))
        For Each bounded In {False, True}
            Using form As New UibyID(HelpTopic.NormalityTests)
                Assert.IsNull(AppGlobals.app)
                form.ckKolmogorovSmirnov.Checked = ks : form.cmbKsNullMode.SelectedIndex = 1
                form.txtKsMean.Text = "0" : form.txtKsStandardDeviation.Text = "1"
                form.ckDescriptiveStatistics.Checked = False : form.ckBoxPlot.Checked = False
                form.optByColumn.Checked = wide : form.optByID.Checked = Not wide
                form.OptionalChartLifecycle = Function() New WindowsDocumentLifecycle()
                Dim reader As New MannWhitneyChartAdapterTests.BoundedReader
                Dim samples As Double()() = {AndersonDarlingReportTests.Ordinary(), AndersonDarlingReportTests.Tied()}
                If wide Then
                    For group = 0 To 1
                        reader.Put(1, group + 1, If(group = 0, "ordinary", "tied"))
                        For row = 0 To samples(group).Length - 1 : reader.Put(row + 2, group + 1, samples(group)(row)) : Next
                    Next
                Else
                    reader.Put(1, 1, "Group") : reader.Put(1, 2, "Value")
                    Dim physicalRow = 2
                    For group = 0 To 1
                        For row = 0 To samples(group).Length - 1
                            reader.Put(physicalRow, 1, If(group = 0, "ordinary", "tied"))
                            reader.Put(physicalRow, 2, samples(group)(row))
                            physicalRow += 1
                        Next
                    Next
                End If
                form.GroupedRangeReader = reader
                form.RefEdit1.txtAddress.Text = "'Sheet7'!" & If(bounded, "A1:A29", "$A:$A")
                form.RefEdit2.txtAddress.Text = "'Sheet7'!" & If(wide, If(bounded, "A1:B21", "$A:$B"), If(bounded, "B1:B29", "$B:$B"))
                Using guard = form.BeginOptionalChartRun()
                    Dim message = "", data = form.getDataMultipleGroups(message)
                    Assert.AreEqual("", message)
                    CollectionAssert.AreEqual(samples(0), data.X(0)) : CollectionAssert.AreEqual(samples(1), data.X(1))
                    Dim prepared = If(ks, form.PrepareNormalityKolmogorovSmirnovNormality(data),
                        WindowsAssumptionReportAdapter.Prepare(data, New AssumptionReportOptions(AssumptionReportKind.Normality)))
                    Dim model = prepared.Tables(0).ToOutputModel()
                    Assert.AreEqual(0.9809940431783810R, CDbl(model.Values(9, 1)), 5.0E-15R)
                    Assert.AreEqual(0.3777598505628037R, CDbl(model.Values(9, 2)), 2.0E-12R)
                    Assert.IsFalse(String.IsNullOrWhiteSpace(CStr(model.Values(7, 2))))
                    If ks Then
                        For group = 0 To 1
                            Dim stored = prepared.Computation.KolmogorovSmirnov(group)
                            CollectionAssert.AreEqual(samples(group), stored.Statistic.OriginalValues)
                            Dim start = If(wide OrElse group = 0, 2, 22)
                            CollectionAssert.AreEqual(Enumerable.Range(start, samples(group).Length).ToArray(), stored.Sources.Select(Function(source) source.WorksheetRow).ToArray())
                        Next
                    End If
                    captures.Add(model.Values)
                    Dim writer As New NativeRecorder
                    Dim processor As New ProcessListofResultTables(prepared.Tables)
                    processor.writeToSheet(writer, True)
                    Assert.IsTrue(writer.Blocks.Count >= prepared.Tables.Count)
                    Assert.IsInstanceOfType(writer.Blocks(0).Model.Values(9, 2), GetType(Double))
                    Assert.AreEqual(model.Values(7, 2), writer.Blocks(0).Model.Values(7, 2), "Actual writer projection must carry the visible tie warning.")
                    Assert.IsTrue(writer.Presentations(0).PvalueCells.Any(Function(cell) cell.BodyRow = 9 AndAlso cell.BodyColumn = 3))
                    Assert.IsTrue(reader.MaxReadRows <= 29)
                End Using
            End Using
        Next
        CollectionAssert.AreEqual(captures(0).Cast(Of Object)().ToArray(), captures(1).Cast(Of Object)().ToArray())
    End Sub

    <DataTestMethod><DataRow(False, False)><DataRow(True, False)><DataRow(False, True)><DataRow(True, True)>
    Public Sub ActualWindowsTableWriterRetainsAdAddressesWarningsAndSupplements(descriptive As Boolean, box As Boolean)
        Dim prepared = WindowsAssumptionReportAdapter.Prepare(New MultiGroupsUnpairedData With {
            .X = {AndersonDarlingReportTests.Ordinary(), AndersonDarlingReportTests.Tied()}, .varNames = {"ordinary", "tied"}},
            New AssumptionReportOptions(AssumptionReportKind.Normality, descriptive:=descriptive, boxSummary:=box))
        Assert.AreEqual(1 + If(descriptive, 1, 0) + If(box, 1, 0), prepared.Tables.Count)
        Assert.AreEqual(box, prepared.Box IsNot Nothing)
        Dim writer As New NativeRecorder
        Dim processor As New ProcessListofResultTables(prepared.Tables)
        processor.writeToSheet(writer, True)
        Dim presentation = writer.Presentations(0), model = writer.Blocks(0).Model
        Assert.AreEqual(12, presentation.SheetRow(presentation.PvalueRow(9)))
        Assert.AreEqual(6, presentation.SheetColumn(presentation.PvalueColumn(3)))
        Assert.IsInstanceOfType(model.Values(9, 2), GetType(Double))
        Assert.IsFalse(String.IsNullOrWhiteSpace(CStr(model.Values(7, 2))))
        Dim p = CDbl(model.Values(9, 2)), below = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(p) - 1)
        Assert.IsTrue(ExcelDnaResultWriter.LegacyPValueIsHighlighted(p, p, CultureInfo.InvariantCulture), "Existing equality convention remains nominal p<=alpha.")
        Assert.IsFalse(ExcelDnaResultWriter.LegacyPValueIsHighlighted(p, below, CultureInfo.InvariantCulture))
        Dim settings As New PValuePresentationSettings With {.DecimalPlaces = 5}
        Dim request = ResultTableWriteRequestFactory.Create(model, settings, 0.05, New SpreadsheetOutputTarget())
        Dim sharedWriter As New NativeRecorder : sharedWriter.WriteSharedRequest(request)
        Assert.AreEqual(PValuePresentation.BuildExcelNumberFormat(settings), sharedWriter.Formats(0))
        Assert.AreEqual(0.05, sharedWriter.Alphas(0).Value)
        Assert.IsInstanceOfType(sharedWriter.Blocks(0).Model.Values(9, 2), GetType(Double))
    End Sub
    'Frozen Decimal120/base-R reference datasets: first 19 binary64 quantiles are
    'shared; only the last observation changes. No production statistic was used
    'to choose these datasets. See numeric/decision-fixture-reference.json.
    <DataTestMethod>
    <DataRow(5.494394423978914R, 0.01R, 1.0317599915568083R, 0.010287583891123156R, False)>
    <DataRow(5.5194851926493147R, 0.01R, 1.0417599915568083R, 0.009720464402368636R, True)>
    <DataRow(4.7722231223621723R, 0.05R, 0.7481939172509881R, 0.05144063253225773R, False)>
    <DataRow(4.7982658377837613R, 0.05R, 0.7581939172509881R, 0.04859975863308892R, True)>
    <DataRow(4.448683439006448R, 0.10R, 0.6262307417818068R, 0.10288359896798258R, False)>
    <DataRow(4.475694121447841R, 0.10R, 0.6362307417818068R, 0.09719731230549637R, True)>
    Public Sub IndependentDecisionDatasetsReachReportUdfAndAlphaPresentation(last As Double, alpha As Double,
                                                                          expectedZ As Double, expectedP As Double,
                                                                          reject As Boolean)
        Dim sample As Double() = {-1.9599639845400538R, -1.4395314709384557R, -1.1503493803760079R,
            -0.93458929107348021R, -0.75541502636046931R, -0.59776012604247841R,
            -0.45376219016987929R, -0.31863936396437514R, -0.18911842627279249R,
            -0.062706777943213832R, 0.062706777943213832R, 0.18911842627279238R,
            0.31863936396437514R, 0.45376219016987962R, 0.59776012604247841R,
            0.75541502636046931R, 0.93458929107347977R, 1.1503493803760079R, 1.4395314709384559R, last}
        Dim bits = sample.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray()
        Dim prepared = WindowsAssumptionReportAdapter.Prepare(New MultiGroupsUnpairedData With {
            .X = {sample}, .varNames = {"independent decision sample"}},
            New AssumptionReportOptions(AssumptionReportKind.Normality))
        Dim model = prepared.Tables(0).ToOutputModel()
        'Propagate the existing certified z uncertainty through the last branch.
        'The derivative bound is fixed over the accepted z<=1.159 domain.
        Dim statisticBudget = (1 + expectedZ) / 1.0E10R
        Dim probabilityBudget = statisticBudget * expectedP * (5.709R + 0.0372R * 1.159R) + 5.0E-15R
        Assert.AreEqual(expectedZ, CDbl(model.Values(8, 1)), statisticBudget)
        Assert.AreEqual(expectedP, CDbl(model.Values(9, 1)), probabilityBudget)
        Assert.AreEqual(reject, ExcelDnaResultWriter.LegacyPValueIsHighlighted(model.Values(9, 1), alpha, CultureInfo.InvariantCulture))
        Dim input(sample.Length - 1, 0) As Object
        For row = 0 To sample.Length - 1 : input(row, 0) = sample(row) : Next
        Dim udf = DirectCast(AssumptionsUDFs.ANDERSON_DARLING(input), Object(,))
        Assert.IsInstanceOfType(udf(2, 1), GetType(Double))
        Assert.AreEqual(expectedP, CDbl(udf(2, 1)), probabilityBudget)
        Assert.AreEqual(reject, ExcelDnaResultWriter.LegacyPValueIsHighlighted(udf(2, 1), alpha, CultureInfo.InvariantCulture))
        For row = 0 To sample.Length - 1
            Assert.AreEqual(bits(row), BitConverter.DoubleToInt64Bits(CDbl(input(row, 0))))
        Next
        Assert.IsNull(AppGlobals.app)
    End Sub


    <DataTestMethod><DataRow(True)><DataRow(False)>
    Public Sub ActualOutOfDomainExportAndWriterCarryCriticalStatusWithoutNumericDecision(tied As Boolean)
        Assert.IsNull(AppGlobals.app)
        Dim sample = If(tied, AndersonDarlingReportTests.OutsideCalibration(), AndersonDarlingReportTests.DistinctBeyondCalibration())
        Dim before = sample.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray(), raw(sample.Length - 1, 0) As Object
        For row = 0 To sample.Length - 1 : raw(row, 0) = sample(row) : Next
        Dim udf = DirectCast(AssumptionsUDFs.ANDERSON_DARLING(raw), Object(,))
        Assert.AreEqual(3, udf.GetLength(0)) : Assert.AreEqual(2, udf.GetLength(1))
        Assert.AreEqual(If(tied, 4613289745008356959L, 4610595180572905008L), BitConverter.DoubleToInt64Bits(CDbl(udf(1, 1))))
        Assert.IsInstanceOfType(udf(2, 1), GetType(String))
        StringAssert.StartsWith(CStr(udf(2, 1)), "Beyond the approximate 0.005 critical value")
        StringAssert.Contains(CStr(udf(2, 1)), "no p-value or decision is inferred")
        Assert.AreEqual(tied, CStr(udf(2, 1)).Contains("Ties retained"))
        Dim prepared = WindowsAssumptionReportAdapter.Prepare(New MultiGroupsUnpairedData With {.X = {sample}, .varNames = {"tail"}}, New AssumptionReportOptions(AssumptionReportKind.Normality))
        Dim writer As New NativeRecorder
        Dim processor As New ProcessListofResultTables(prepared.Tables)
        processor.writeToSheet(writer, True)
        Dim model = writer.Blocks(0).Model
        Assert.AreEqual(udf(2, 1), model.Values(9, 1))
        Assert.AreEqual(model.Values(7, 1), model.Values(9, 1))
        Assert.AreEqual(udf(1, 1), model.Values(8, 1))
        Assert.IsTrue(writer.Presentations(0).PvalueCells.Any(Function(cell) cell.BodyRow = 9 AndAlso cell.BodyColumn = 2))
        For Each alpha In {0.005R, 0.01R, 0.05R, 0.1R}
            Assert.IsFalse(ExcelDnaResultWriter.LegacyPValueIsHighlighted(udf(2, 1), alpha, CultureInfo.InvariantCulture))
            Assert.IsFalse(ExcelDnaResultWriter.LegacyPValueIsHighlighted(model.Values(9, 1), alpha, CultureInfo.InvariantCulture))
        Next
        For row = 0 To sample.Length - 1
            Assert.AreEqual(before(row), BitConverter.DoubleToInt64Bits(CDbl(raw(row, 0))))
        Next
        Assert.IsNull(AppGlobals.app)
    End Sub

    <TestMethod>
    Public Sub BoundaryProbabilityKeepsExistingNominalHighlightConvention()
        Dim p = Global.BESHStatNG.Core.assumptions.AndersonDarlingNormalCalibration.Probability(1.159R)
        Assert.AreEqual(0.005001357149892444R, p, 5.0E-15R)
        Assert.IsFalse(ExcelDnaResultWriter.LegacyPValueIsHighlighted(p, 0.005R, CultureInfo.InvariantCulture), "The fit at the rounded tabulated point is slightly greater than .005.")
        For Each alpha In {0.01R, 0.05R, 0.1R}
            Assert.IsTrue(ExcelDnaResultWriter.LegacyPValueIsHighlighted(p, alpha, CultureInfo.InvariantCulture))
        Next
    End Sub
End Class
