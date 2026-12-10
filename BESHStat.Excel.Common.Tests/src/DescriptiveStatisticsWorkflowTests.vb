Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass> <DoNotParallelize>
Public Class DescriptiveStatisticsWorkflowTests
    Public Property TestContext As TestContext
    Private Shared Function Data() As GroupedNumericData
        Return New GroupedNumericData({"Žltý", "同"}, {New Double() {5, 1, 4, 2, 3}, New Double() {2, 9, 2, 5}})
    End Function
    Private Shared Function Run(Optional choices As IEnumerable(Of DescriptiveStatistic) = Nothing, Optional box As Boolean = False) As SpreadsheetAnalysisResult
        Return SharedAnalysisApplicationService.Run(AnalysisIds.DescriptiveStatistics, Data(), New DescriptiveStatisticsAnalysisOptions(choices, box))
    End Function
    Private Shared Sub SameBits(left As ResultTableOutputModel, right As ResultTableOutputModel)
        Assert.AreEqual(left.RowCount, right.RowCount) : Assert.AreEqual(left.ColumnCount, right.ColumnCount)
        Assert.AreEqual(left.HeaderTopRows, right.HeaderTopRows) : Assert.AreEqual(left.HeaderLeftColumns, right.HeaderLeftColumns)
        Assert.AreEqual(left.FooterRows, right.FooterRows) : Assert.AreEqual(left.TitleRows, right.TitleRows)
        For row = 0 To left.RowCount - 1
            For col = 0 To left.ColumnCount - 1
                Dim a = left.Values(row, col), b = right.Values(row, col)
                If TypeOf a Is Double Then
                    Assert.IsInstanceOfType(b, GetType(Double))
                    Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(a)), BitConverter.DoubleToInt64Bits(CDbl(b)), row & "," & col)
                Else
                    Assert.AreEqual(a, b, row & "," & col)
                    If a IsNot Nothing Then Assert.AreEqual(a.GetType(), b.GetType())
                End If
            Next
        Next
        CollectionAssert.AreEqual(left.PvalueCells.Select(Function(c) c.BodyRow & "," & c.BodyColumn).ToArray(), right.PvalueCells.Select(Function(c) c.BodyRow & "," & c.BodyColumn).ToArray())
    End Sub
    <DataTestMethod>
    <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(5)> <DataRow(6)> <DataRow(7)>
    <DataRow(8)> <DataRow(9)> <DataRow(10)> <DataRow(11)> <DataRow(12)> <DataRow(13)> <DataRow(14)> <DataRow(15)>
    Public Sub IndividualSelectionUsesTheSameOwnerAndPreservesTypedWireBits(identity As Integer)
        Dim selected = New DescriptiveSummaryOptions({CType(identity, DescriptiveStatistic)})
        Dim actual = Run(selected.Statistics), detail = DirectCast(actual.Detail, DescriptiveStatisticsApplicationResult)
        Dim owner = AssumptionReportPolicy.Build(New AssumptionReportInput(Data().Groups, Data().GroupNames),
            New AssumptionReportOptions(AssumptionReportKind.Descriptive, statistics:=selected.StorageKeys))
        Assert.AreEqual(1, actual.Tables.Count) : Assert.AreEqual(selected.StorageKeys.Count + 2, actual.Tables(0).RowCount)
        Assert.AreEqual(If(identity = 15, 2, 0), actual.Tables(0).PvalueCells.Count)
        SameBits(owner.Tables(0).ToArtifact(0).Model, actual.Tables(0))
        Dim document = OutputDocument.FromPreparedAnalysis(actual.Document), wire = PortableOutputCodec.WriteDocument(document)
        Dim replay = PortableOutputCodec.ReadDocument(wire)
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(replay))
        SameBits(actual.Tables(0), replay.Artifacts.OfType(Of OutputTableArtifact)().Single().Model)
        Assert.IsNull(detail.Source) : Assert.AreEqual(0, detail.Input.Sources.Count)
    End Sub
    <TestMethod>
    Public Sub DefaultsEmptyBoxOnlyAndCanonicalSelectionRemainDistinct()
        Dim defaults = SharedAnalysisApplicationService.Run(AnalysisIds.DescriptiveStatistics, Data())
        Assert.AreEqual(2, defaults.Tables.Count) : Assert.AreEqual(19, defaults.Tables(0).RowCount)
        Assert.AreEqual(1, OutputDocument.FromPreparedAnalysis(defaults.Document).Artifacts.OfType(Of OutputPlotArtifact)().Count())
        CollectionAssert.AreEqual(New String() {"Valid Data", "Mean", "Median", "Coefficient of Variation", "Variance", "SD", "SEM", "Skewness", "Kurtosis", "Q1", "Q3", "IQR", "Minimum", "Maximum", "Range", "Shapiro-Wilk W", "Two-sided p-value"},
            Enumerable.Range(2, 17).Select(Function(r) CStr(defaults.Tables(0).Values(r, 0))).ToArray())
        Dim empty = SharedAnalysisApplicationService.RunDocument(AnalysisIds.DescriptiveStatistics, Data(), New DescriptiveStatisticsAnalysisOptions(Array.Empty(Of DescriptiveStatistic)(), False))
        Assert.AreEqual(AnalysisDocumentStatus.Failed, empty.Status) : Assert.AreEqual(0, empty.Tables.Count)
        Dim boxOnly = Run(Array.Empty(Of DescriptiveStatistic)(), True)
        Assert.AreEqual(0, boxOnly.Tables.Count)
        Assert.AreEqual(1, OutputDocument.FromPreparedAnalysis(boxOnly.Document).Artifacts.OfType(Of OutputPlotArtifact)().Count())
        Dim mixed = New DescriptiveSummaryOptions({DescriptiveStatistic.Maximum, DescriptiveStatistic.Count, DescriptiveStatistic.Median})
        CollectionAssert.AreEqual(New String() {"n", "median", "maximum"}, mixed.StorageKeys.ToArray())
        Assert.ThrowsException(Of ArgumentException)(Function() New DescriptiveSummaryOptions({DescriptiveStatistic.Mean, DescriptiveStatistic.Mean}))
        Assert.ThrowsException(Of ArgumentException)(Function() New DescriptiveSummaryOptions({CType(99, DescriptiveStatistic)}))
    End Sub
    <TestMethod>
    Public Sub SnapshotsCannotChangePreparedInputLabelsOptionsTablesOrBox()
        Dim input = Data(), selected = New List(Of DescriptiveStatistic) From {DescriptiveStatistic.Mean, DescriptiveStatistic.ShapiroWilk}
        Dim options As New DescriptiveStatisticsAnalysisOptions(selected, True) With {.Alpha = 0.1}
        Dim result = DescriptiveStatisticsApplicationService.Run(input, options)
        selected.Clear() : input.Groups(0)(0) = -900 : input.GroupNames(0) = "changed" : options.Alpha = 0.4
        Assert.AreEqual(5.0, result.Input.Groups(0)(0)) : Assert.AreEqual("Žltý", result.Input.Names(0))
        Assert.AreEqual(2, result.Options.Summary.Statistics.Count) : Assert.AreEqual(0.1, result.Options.Alpha)
        result.Options.Alpha = 0.9
        Assert.AreEqual(0.1, result.Options.Alpha)
        Dim raw = result.Input.Groups : raw(0)(0) = -8
        Assert.AreEqual(5.0, result.Input.Groups(0)(0))
        Dim model = result.Tables(0).Model : model.Values(2, 1) = -99.0
        Assert.AreEqual(3.0, result.Tables(0).Model.Values(2, 1))
        Dim box = result.BoxPlot.Groups(0).Aggregate.RawValues : box(0) = -99
        Assert.AreEqual(5.0, result.BoxPlot.Groups(0).Aggregate.RawValues(0))
        Assert.ThrowsException(Of OperationCanceledException)(Function() DescriptiveStatisticsApplicationService.Run(Data(), cancellation:=New CancellationToken(True)))
        Assert.AreEqual(3.0, Run({DescriptiveStatistic.Mean}).Tables(0).Values(2, 1))
    End Sub
    Private Shared Function Wide() As SpreadsheetRangeData
        Dim data As New SpreadsheetRangeData With {.RowCount = 6, .ColumnCount = 2, .StartRow = 101, .StartColumn = 7,
            .Address = "G101:H106", .WorkbookId = "synthetic-book", .WorksheetId = "synthetic-sheet", .WorksheetName = "Žltý", .SelectionId = "selection", .SelectionRevision = "revision"}
        For Each values In New Object()() {New Object() {"同", "同"}, New Object() {5.0, 9.0}, New Object() {Nothing, 2.0},
            New Object() {1.0, Nothing}, New Object() {4.0, 5.0}, New Object() {2.0, Nothing}}
            data.Rows.Add(values.Select(Function(v) If(v Is Nothing, SpreadsheetCellValue.BlankCell(), If(TypeOf v Is String, SpreadsheetCellValue.TextCell(CStr(v)), SpreadsheetCellValue.NumberCell(CDbl(v))))).ToList())
        Next
        Return data
    End Function
    <TestMethod>
    Public Sub WideMissingnessDuplicateUnicodeLabelsAndPhysicalRowsStayIndependent()
        Dim input = Wide(), result = DescriptiveStatisticsApplicationService.Run(input), sources = result.Input.Sources
        CollectionAssert.AreEqual(New Integer() {4, 3}, result.Input.Groups.Select(Function(g) g.Length).ToArray())
        CollectionAssert.AreEqual(New Integer() {102, 104, 105, 106, 102, 103, 105}, sources.Select(Function(s) s.WorksheetRow).ToArray())
        CollectionAssert.AreEqual(New Integer() {7, 7, 7, 7, 8, 8, 8}, sources.Select(Function(s) s.WorksheetColumn).ToArray())
        Assert.AreEqual(3.0, result.Tables(0).Model.Values(3, 1)) : Assert.AreEqual(16.0 / 3.0, CDbl(result.Tables(0).Model.Values(3, 2)), 2.0E-12)
        Assert.AreEqual("synthetic-book", result.Source.WorkbookId) : Assert.AreEqual("revision", result.Source.SelectionRevision)
        input.WorkbookId = "changed" : input.Rows(1)(0).NumberValue = -100
        Assert.AreEqual("synthetic-book", result.Source.WorkbookId) : Assert.AreEqual(5.0, result.Input.Groups(0)(0))
        Dim boxed = result.PlotArtifacts.Single().Data
        CollectionAssert.AreEqual(New Double() {5, 1, 4, 2}, boxed.BoxPlot.Groups(0).Aggregate.RawValues)
        Assert.AreEqual(7, boxed.Sources.Count)
    End Sub
    <TestMethod>
    Public Sub LongFormatPairsCategoryWithValueAtTheSamePhysicalRow()
        Dim data As New SpreadsheetRangeData With {.RowCount = 7, .ColumnCount = 2, .StartRow = 20, .StartColumn = 3, .Address = "C20:D26"}
        For Each values In New Object()() {New Object() {"group", "value"}, New Object() {"B", 2.0}, New Object() {"A", 1.0},
            New Object() {"B", Nothing}, New Object() {"A", 3.0}, New Object() {"B", 9.0}, New Object() {"B", 5.0}}
            data.Rows.Add(values.Select(Function(v) If(v Is Nothing, SpreadsheetCellValue.BlankCell(), If(TypeOf v Is String, SpreadsheetCellValue.TextCell(CStr(v)), SpreadsheetCellValue.NumberCell(CDbl(v))))).ToList())
        Next
        Dim options As New DescriptiveStatisticsAnalysisOptions({DescriptiveStatistic.Mean}, False, orientation:=SpreadsheetGroupedOrientation.LongFormat)
        Dim actual = DescriptiveStatisticsApplicationService.Run(data, options)
        CollectionAssert.AreEqual(New String() {"B", "A"}, actual.Input.Names)
        CollectionAssert.AreEqual(New Double() {2, 9, 5}, actual.Input.Groups(0))
        CollectionAssert.AreEqual(New Double() {1, 3}, actual.Input.Groups(1))
        Dim wide = DescriptiveStatisticsApplicationService.Run(New GroupedNumericData({"B", "A"}, {New Double() {2, 9, 5}, New Double() {1, 3}}), New DescriptiveStatisticsAnalysisOptions({DescriptiveStatistic.Mean}, False))
        SameBits(wide.Tables(0).Model, actual.Tables(0).Model)
        Assert.AreEqual(25, actual.Input.Sources.Single(Function(s) s.GroupIndex = 0 AndAlso s.ObservationIndex = 1).WorksheetRow)
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)>
    Public Sub InvalidCellsNeverBecomeMissingZerosOrOtherGroups(kind As Integer)
        Dim input = Wide()
        input.Rows(1)(0) = If(kind = 0, SpreadsheetCellValue.TextCell("1"), If(kind = 1, SpreadsheetCellValue.ErrorCell("#NUM!", "native"),
            If(kind = 2, SpreadsheetCellValue.NumberCell(Double.NaN), If(kind = 3, SpreadsheetCellValue.NumberCell(Double.PositiveInfinity), SpreadsheetCellValue.TextCell("")))))
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() DescriptiveStatisticsApplicationService.Run(input))
    End Sub
    <DataTestMethod> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(4999)> <DataRow(5000)>
    Public Sub ShapiroEligibilityAndUnavailableFieldsAreExplicit(n As Integer)
        Dim data As New GroupedNumericData({"one"}, {Enumerable.Range(1, n).Select(Function(i) CDbl(i)).ToArray()})
        Dim result = DescriptiveStatisticsApplicationService.Run(data, New DescriptiveStatisticsAnalysisOptions({DescriptiveStatistic.ShapiroWilk}, False))
        Dim model = result.Tables(0).Model
        If n <= 3 OrElse n >= 5000 Then
            Assert.IsTrue(Double.IsNaN(CDbl(model.Values(2, 1)))) : Assert.IsTrue(Double.IsNaN(CDbl(model.Values(3, 1))))
            Assert.IsTrue(result.Warnings.Any(Function(w) w.Code = "DESCRIPTIVE_SW_UNAVAILABLE"))
        Else
            Assert.IsTrue(CDbl(model.Values(2, 1)) > 0) : Assert.IsTrue(CDbl(model.Values(3, 1)) > 0)
        End If
        Assert.AreEqual(1, model.PvalueCells.Count)
    End Sub
    <TestMethod>
    Public Sub UndefinedAndSignedZeroValuesSurviveDocumentAndPortableWritePlan()
        Dim minusZero = BitConverter.Int64BitsToDouble(Long.MinValue)
        Dim result = SharedAnalysisApplicationService.Run(AnalysisIds.DescriptiveStatistics, New GroupedNumericData({"zero"}, {New Double() {minusZero, minusZero, minusZero, minusZero}}))
        Dim doc = OutputDocument.FromPreparedAnalysis(result.Document), json = PortableOutputCodec.WriteDocument(doc)
        StringAssert.Contains(json, """version"":2")
        Dim decoded = PortableOutputCodec.ReadDocument(json)
        SameBits(result.Tables(0), decoded.Artifacts.OfType(Of OutputTableArtifact)().First().Model)
        Assert.AreEqual(Long.MinValue, BitConverter.DoubleToInt64Bits(CDbl(result.Tables(0).Values(3, 1))))
        Dim semantic = OutputSemanticPlanner.Create(doc, Nothing, 0.05, "")
        Dim layout = OutputLayoutPlanner.Create(doc, New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.CurrentWorksheet, .StartRow = 6, .StartColumn = 3}, semanticPlan:=semantic)
        Assert.ThrowsException(Of ArgumentException)(Function() OfficeOutputPlanAdapter.Prepare(doc, semantic, layout))
        Dim plan = OfficeOutputPlanAdapter.PrepareWithPortableErrors(doc, semantic, layout)
        Assert.AreEqual(2, plan.SchemaVersion)
        Assert.IsTrue(plan.Tables(0).Cells.Any(Function(c) c.Value.Kind = "portable-error" AndAlso c.Value.TextValue.Contains("number.nan")))
        If TestContext IsNot Nothing Then
            Dim path = System.IO.Path.Combine(TestContext.TestRunDirectory, "descriptive-document.json")
            File.WriteAllText(path, json, New UTF8Encoding(False)) : TestContext.AddResultFile(path)
        End If
    End Sub
    <TestMethod>
    Public Sub HeaderlessSingleColumnWorksAndEmptyOrNonfiniteGroupsFail()
        Dim input As New SpreadsheetRangeData With {.RowCount = 3, .ColumnCount = 1, .Address = "A1:A3"}
        For Each v In New Double() {1, 2, 3} : input.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(v)}) : Next
        Dim actual = DescriptiveStatisticsApplicationService.Run(input, New DescriptiveStatisticsAnalysisOptions({DescriptiveStatistic.Count, DescriptiveStatistic.Mean}, False, header:=SpreadsheetHeaderMode.None))
        Assert.AreEqual(3, actual.Tables(0).Model.Values(2, 1)) : Assert.AreEqual(2.0, actual.Tables(0).Model.Values(3, 1))
        For Each groups In New Double()()() {New Double()() {}, New Double()() {New Double() {}}, New Double()() {New Double() {Double.NaN}}}
            Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() DescriptiveStatisticsApplicationService.Run(New GroupedNumericData(If(groups.Length = 0, New String() {}, New String() {"bad"}), groups)))
        Next
    End Sub
    <TestMethod>
    Public Sub RetainedTinyShapiroProbabilityRemainsPositiveRawAndDisplayOnly()
        Dim input = File.ReadAllLines(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "ShapiroWilk", "retained-4999.csv")).Skip(1).
            Select(Function(line) line.Split(","c)(2)).Select(Function(hex)
                Dim bytes(7) As Byte
                For i = 0 To 7 : bytes(i) = Byte.Parse(hex.Substring(i * 2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture) : Next
                If Not BitConverter.IsLittleEndian Then Array.Reverse(bytes)
                Return BitConverter.ToDouble(bytes, 0)
            End Function).ToArray()
        Dim result = RunTiny(input), table = result.Tables(0), w = CDbl(table.Values(2, 1)), p = CDbl(table.Values(3, 1))
        'Independent SciPy1.18.1 frozen reference; inherited established tail budgets.
        Assert.AreEqual(0.9549290574748811R, w, 5.0E-14)
        Assert.IsTrue(p > 0) : Assert.AreEqual(Math.Log(9.64067706380514E-37), Math.Log(p), 2.0E-10)
        Dim doc = OutputDocument.FromPreparedAnalysis(result.Document), json = PortableOutputCodec.WriteDocument(doc)
        SameBits(table, PortableOutputCodec.ReadDocument(json).Artifacts.OfType(Of OutputTableArtifact)().Single().Model)
        Dim semantic = OutputSemanticPlanner.Create(doc, Nothing, 0.05, "")
        Dim layout = OutputLayoutPlanner.Create(doc, New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.CurrentWorksheet, .StartRow = 6, .StartColumn = 3}, semanticPlan:=semantic)
        Dim plan = OfficeOutputPlanAdapter.Prepare(doc, semantic, layout)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(p), BitConverter.DoubleToInt64Bits(plan.Tables(0).Cells.Single(Function(c) c.Row = 3 AndAlso c.Column = 1).Value.NumberValue.Value))
        Assert.AreEqual(1, semantic.Artifacts.First().Cells.Where(Function(c) c.IsPValue).Count())
    End Sub
    Private Shared Function RunTiny(input As Double()) As SpreadsheetAnalysisResult
        Return SharedAnalysisApplicationService.Run(AnalysisIds.DescriptiveStatistics, New GroupedNumericData({"retained synthetic tail"}, {input}), New DescriptiveStatisticsAnalysisOptions({DescriptiveStatistic.ShapiroWilk}, False))
    End Function
    <TestMethod>
    Public Sub LargeOptionalBoxTransportFailureRetainsTheCompleteSummaryAndOwningData()
        Dim input = New GroupedNumericData({"large"}, {Enumerable.Range(0, 100001).Select(Function(i) CDbl(i Mod 19) + 0.125).ToArray()})
        Dim result = SharedAnalysisApplicationService.Run(AnalysisIds.DescriptiveStatistics, input,
            New DescriptiveStatisticsAnalysisOptions({DescriptiveStatistic.Count, DescriptiveStatistic.Mean}, True))
        Dim detail = DirectCast(result.Detail, DescriptiveStatisticsApplicationResult)
        Assert.AreEqual(100001, detail.BoxPlot.Groups(0).Aggregate.N)
        Assert.IsFalse(detail.PlotArtifacts.Single().Data.TransportAvailable)
        Assert.IsTrue(detail.PlotArtifacts.Single().Data.Available)
        Assert.AreEqual(100001, detail.PlotArtifacts.Single().Data.BoxPlot.Groups(0).Aggregate.RawValues.Length)
        Assert.AreEqual(100001, result.Tables(0).Values(2, 1))
        Dim doc = OutputDocument.FromPreparedAnalysis(result.Document)
        Assert.AreEqual(2, doc.Artifacts.OfType(Of OutputTableArtifact)().Count())
        Assert.IsNull(doc.Artifacts.OfType(Of OutputPlotArtifact)().Single().Data)
        Assert.IsTrue(doc.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(d) d.Code = "plot.transport-unavailable"))
        Dim replay = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(doc))
        SameBits(result.Tables(0), replay.Artifacts.OfType(Of OutputTableArtifact)().First().Model)
    End Sub
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub MixedSignedZeroTiesRetainExactOriginalBitsAndBoxCoordinateSlots(shapiro As Boolean)
        Dim negativeZero = BitConverter.Int64BitsToDouble(Long.MinValue)
        Dim input = Enumerable.Range(0, 40).Select(Function(i) If(i Mod 2 = 0, negativeZero, 0.0R)).Concat(New Double() {-1, 1, 2, -2}).ToArray()
        Dim choices = If(shapiro, New DescriptiveStatistic() {DescriptiveStatistic.Count, DescriptiveStatistic.ShapiroWilk}, New DescriptiveStatistic() {DescriptiveStatistic.Count})
        Dim result = DescriptiveStatisticsApplicationService.Run(New GroupedNumericData({"signed ties"}, {input}), New DescriptiveStatisticsAnalysisOptions(choices, True))
        Dim aggregate = result.BoxPlot.Groups(0).Aggregate, map = aggregate.SortedToInput, sorted = aggregate.SortedValues
        For i = 0 To sorted.Length - 1
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(sorted(i)), BitConverter.DoubleToInt64Bits(input(map(i))))
        Next
        Assert.AreEqual(PortableOutputCodec.WriteBox(BoxPlotDataCore.Compute({input}, {"signed ties"})), PortableOutputCodec.WriteBox(result.BoxPlot))
    End Sub
    <TestMethod>
    Public Sub ConstantMixedSignedZerosKeepCoindexedBitsWithoutInventingGeometry()
        Dim input = Enumerable.Range(0, 40).Select(Function(i) If(i Mod 2 = 0, BitConverter.Int64BitsToDouble(Long.MinValue), 0.0R)).ToArray()
        Dim result = DescriptiveStatisticsApplicationService.Run(New GroupedNumericData({"constant zero ties"}, {input}))
        Dim aggregate = result.BoxPlot.Groups(0).Aggregate, sorted = aggregate.SortedValues, order = aggregate.SortedToInput
        For i = 0 To input.Length - 1
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(sorted(i)), BitConverter.DoubleToInt64Bits(input(order(i))))
        Next
        Dim wire = PortableOutputCodec.WriteBox(result.BoxPlot)
        Assert.AreEqual(wire, PortableOutputCodec.WriteBox(PortableOutputCodec.ReadBox(wire)))
        'The unchanged standalone Core constructor independently sorts its mapping
        'for this exact constant; its mixed-zero mapping cannot be transported.
        'The prepared path binds the captured scratch bits without that extra sort.
        Assert.ThrowsException(Of ArgumentException)(Function() PortableOutputCodec.WriteBox(BoxPlotDataCore.Compute({input}, {"constant zero ties"})))
        Assert.IsTrue(Double.IsNaN(CDbl(result.Tables(0).Model.Values(17, 1))))
    End Sub
    <DataTestMethod> <DataRow(False, False)> <DataRow(True, False)> <DataRow(False, True)> <DataRow(True, True)>
    Public Sub ExistingSupplementConsumersReuseThePreparedBoxWithOriginalSignedCoordinates(kruskal As Boolean, signedTies As Boolean)
        Dim input = If(signedTies, Enumerable.Range(0, 40).Select(Function(i) If(i Mod 2 = 0, BitConverter.Int64BitsToDouble(Long.MinValue), 0.0R)).Concat(New Double() {-1, 1, 2, -2}).ToArray(), New Double() {5, 1, 4, 2, 3})
        Dim groups = {input, New Double() {2, 3, 7, 5}}, names = {"signed ties", "B"}
        Dim options As SpreadsheetAnalysisOptions = If(kruskal,
            DirectCast(New KruskalWallisAnalysisOptions With {.IncludeDescriptive = True, .IncludeBoxPlot = True, .Homogeneity = HomogeneityMethods.All}, SpreadsheetAnalysisOptions),
            New OneWayAnovaAnalysisOptions With {.IncludeDescriptive = True, .IncludeBoxPlot = True, .Homogeneity = HomogeneityMethods.All})
        Dim result = SharedAnalysisApplicationService.Run(If(kruskal, AnalysisIds.KruskalWallis, AnalysisIds.OneWayAnova), New GroupedNumericData(names, groups), options)
        Dim supplement = If(kruskal, DirectCast(result.Detail, KruskalWallisApplicationResult).Supplements, DirectCast(result.Detail, OneWayAnovaApplicationResult).Supplements)
        If kruskal OrElse Not signedTies Then
            Assert.AreSame(supplement.Report.BoxPlot, supplement.BoxPlot)
            Assert.IsNotNull(supplement.Report.BoxPlot)
        Else
            'ANOVA's earlier homogeneity stage reorders these IEEE-distinct ties.
            'The existing independent box path preserves the accepted original bits.
            Assert.IsNull(supplement.Report.BoxPlot)
        End If
        Assert.AreEqual(PortableOutputCodec.WriteBox(BoxPlotDataCore.Compute(groups, names)), PortableOutputCodec.WriteBox(supplement.BoxPlot))
    End Sub
    <TestMethod>
    Public Sub DescriptiveRegistrationRejectsWrongTypedOptionsInputsAndFutureMethods()
        Assert.ThrowsException(Of ArgumentException)(Function() SharedAnalysisApplicationService.Run(AnalysisIds.DescriptiveStatistics, Data(), New OneWayAnovaAnalysisOptions()))
        Assert.ThrowsException(Of ArgumentException)(Function() SharedAnalysisApplicationService.Run(AnalysisIds.OneWayAnova, Data(), New DescriptiveStatisticsAnalysisOptions()))
        Assert.ThrowsException(Of ArgumentException)(Function() SharedAnalysisApplicationService.Run(AnalysisIds.DescriptiveStatistics,
            New SpreadsheetVectorNumericInput("wrong registered type", Array.Empty(Of SpreadsheetNumericObservation)())))
        For Each id In New String() {"correlation.pearson", "normality.shapiro-wilk", "unknown"}
            Dim rejected = SharedAnalysisApplicationService.RunDocument(id, Data())
            Assert.AreEqual(AnalysisDocumentStatus.Failed, rejected.Status)
            Assert.AreEqual(0, rejected.Tables.Count)
        Next
        Assert.AreEqual(SpreadsheetAnalysisKind.DescriptiveStatistics, SharedAnalysisApplicationService.Run(
            New SpreadsheetAnalysisRequest(SpreadsheetAnalysisKind.DescriptiveStatistics, Data(), New DescriptiveStatisticsAnalysisOptions({DescriptiveStatistic.Count}, False))).AnalysisKind)
    End Sub

    'Frozen independent rational plan SHA256 9b1ed24d8c19ab398f5985f48910c0d955886695bbc4ca4fd9ca107841490dfb.
    'Expectations below were generated from exact Fraction arithmetic, never candidate outputs.
    <DataTestMethod>
    <DataRow("ordinary-A")>
    <DataRow("tied-B")>
    <DataRow("asymmetric")>
    <DataRow("negative-mean")>
    <DataRow("zero-mean")>
    <DataRow("constant")>
    <DataRow("zero-constant")>
    <DataRow("singleton")>
    <DataRow("n2")>
    <DataRow("n3")>
    <DataRow("n4")>
    <DataRow("high-offset")>
    <DataRow("bounded-large")>
    Public Sub AllDescriptiveFieldsMatchFrozenIndependentFormulaReferences(fixture As String)
        Dim input As Double() = Nothing, expected As Double() = Nothing
        Select Case fixture
        Case "ordinary-A"
            input = New Double() {1.0R, 2.0R, 3.0R, 4.0R, 5.0R}
            expected = New Double() {5R, 3R, 3R, 0.52704627669472992R, 2.5R, 1.5811388300841898R, 0.70710678118654757R, 0R, 1.7R, 2R, 4R, 2R, 1R, 5R, 4R}
        Case "tied-B"
            input = New Double() {2.0R, 2.0R, 5.0R, 9.0R}
            expected = New Double() {4R, 4.5R, 3.5R, 0.7370277311900888R, 11R, 3.3166247903553998R, 1.6583123951776999R, 0.6330096580207194R, 1.7933884297520661R, 2R, 7R, 5R, 2R, 9R, 7R}
        Case "asymmetric"
            input = New Double() {0.0R, 1.0R, 1.0R, 2.0R, 12.0R}
            expected = New Double() {5R, 3.2000000000000002R, 1R, 1.553096704973647R, 24.699999999999999R, 4.9699094559156709R, 2.2226110770892866R, 1.4246292542014547R, 3.1505269714304447R, 1R, 2R, 1R, 0R, 12R, 12R}
        Case "negative-mean"
            input = New Double() {-5.0R, -4.0R, -3.0R, -2.0R, -1.0R}
            expected = New Double() {5R, -3R, -3R, -0.52704627669472992R, 2.5R, 1.5811388300841898R, 0.70710678118654757R, 0R, 1.7R, -4R, -2R, 2R, -5R, -1R, 4R}
        Case "zero-mean"
            input = New Double() {-2.0R, -1.0R, 0.0R, 1.0R, 2.0R}
            expected = New Double() {5R, 0R, 0R, 0R, 2.5R, 1.5811388300841898R, 0.70710678118654757R, 0R, 1.7R, -1R, 1R, 2R, -2R, 2R, 4R}
        Case "constant"
            input = New Double() {7.0R, 7.0R, 7.0R, 7.0R}
            expected = New Double() {4R, 7R, 7R, 0R, 0R, 0R, 0R, Double.NaN, Double.NaN, 7R, 7R, 0R, 7R, 7R, 0R}
        Case "zero-constant"
            input = New Double() {0.0R, 0.0R, 0.0R, 0.0R}
            expected = New Double() {4R, 0R, 0R, Double.NaN, 0R, 0R, 0R, Double.NaN, Double.NaN, 0R, 0R, 0R, 0R, 0R, 0R}
        Case "singleton"
            input = New Double() {7.0R}
            expected = New Double() {1R, 7R, 7R, Double.NaN, Double.NaN, Double.NaN, Double.NaN, Double.NaN, Double.NaN, 7R, 7R, 0R, 7R, 7R, 0R}
        Case "n2"
            input = New Double() {1.0R, 4.0R}
            expected = New Double() {2R, 2.5R, 2.5R, 0.84852813742385691R, 4.5R, 2.1213203435596424R, 1.4999999999999998R, 0R, 1R, 1R, 4R, 3R, 1R, 4R, 3R}
        Case "n3"
            input = New Double() {1.0R, 2.0R, 8.0R}
            expected = New Double() {3R, 3.6666666666666665R, 2R, 1.0325287901455042R, 14.333333333333334R, 3.7859388972001824R, 2.1858128414340001R, 0.65201211704404627R, 1.5R, 1R, 8R, 7R, 1R, 8R, 7R}
        Case "n4"
            input = New Double() {1.0R, 2.0R, 3.0R, 9.0R}
            expected = New Double() {4R, 3.75R, 2.5R, 0.9583937179043478R, 12.916666666666666R, 3.5939764421413041R, 1.796988221070652R, 0.97940937524240179R, 2.2019146722164411R, 1.5R, 6R, 4.5R, 1R, 9R, 8R}
        Case "high-offset"
            input = New Double() {1000000001.0R, 1000000002.0R, 1000000003.0R, 1000000004.0R, 1000000005.0R}
            expected = New Double() {5R, 1000000003R, 1000000003R, 1.5811388253407732E-09R, 2.5R, 1.5811388300841898R, 0.70710678118654757R, 0R, 1.7R, 1000000002R, 1000000004R, 2R, 1000000001R, 1000000005R, 4R}
        Case "bounded-large"
            input = Enumerable.Range(0, 4096).Select(Function(i) CDbl(i Mod 101 - 50)).ToArray()
            expected = New Double() {4096R, -0.3076171875R, -1R, -94.719487200880664R, 848.98471363705744R, 29.137342254177156R, 0.45527097272151806R, 0.015629932367812335R, 1.8025209942945497R, -26R, 25R, 51R, -50R, 50R, 100R}
        Case Else : Assert.Fail("Unknown independent fixture")
        End Select
        Dim choices = [Enum].GetValues(GetType(DescriptiveStatistic)).Cast(Of DescriptiveStatistic)().Where(Function(s) s <> DescriptiveStatistic.ShapiroWilk)
        Dim result = DescriptiveStatisticsApplicationService.Run(New GroupedNumericData({fixture}, {input}), New DescriptiveStatisticsAnalysisOptions(choices, True))
        Assert.AreSame(result.Report.BoxPlot, result.BoxPlot)
        Assert.AreEqual(PortableOutputCodec.WriteBox(BoxPlotDataCore.Compute({input}, {fixture})), PortableOutputCodec.WriteBox(result.BoxPlot))
        Dim table = result.Tables(0).Model, budget = If(fixture = "bounded-large", 2.0E-10, 2.0E-12)
        For i = 0 To expected.Length - 1
            Dim actual = Convert.ToDouble(table.Values(i + 2, 1), CultureInfo.InvariantCulture)
            If Double.IsNaN(expected(i)) Then
                Assert.IsTrue(Double.IsNaN(actual), fixture & " field " & i)
            Else
                Assert.AreEqual(expected(i), actual, budget, fixture & " field " & i)
            End If
        Next
        Assert.IsInstanceOfType(table.Values(2, 1), GetType(Integer))
        Assert.AreEqual(0, table.PvalueCells.Count)
    End Sub
    <DataTestMethod>
    <DataRow("ordinary-A")>
    <DataRow("tied-B")>
    <DataRow("asymmetric")>
    <DataRow("negative-mean")>
    <DataRow("zero-mean")>
    <DataRow("n4")>
    <DataRow("high-offset")>
    Public Sub SelectedShapiroMatchesIndependentScipyAndPreservesRawProbability(fixture As String)
        Dim input As Double() = Nothing, w As Double, p As Double
        Select Case fixture
        Case "ordinary-A"
            input = New Double() {1.0R, 2.0R, 3.0R, 4.0R, 5.0R}
            w = 0.9867621554477195R : p = 0.96717393596804024R
        Case "tied-B"
            input = New Double() {2.0R, 2.0R, 5.0R, 9.0R}
            w = 0.85438197148658168R : p = 0.24066991302825502R
        Case "asymmetric"
            input = New Double() {0.0R, 1.0R, 1.0R, 2.0R, 12.0R}
            w = 0.68339676761544677R : p = 0.0063683581911265792R
        Case "negative-mean"
            input = New Double() {-5.0R, -4.0R, -3.0R, -2.0R, -1.0R}
            w = 0.9867621554477195R : p = 0.96717393596804024R
        Case "zero-mean"
            input = New Double() {-2.0R, -1.0R, 0.0R, 1.0R, 2.0R}
            w = 0.9867621554477195R : p = 0.96717393596804024R
        Case "n4"
            input = New Double() {1.0R, 2.0R, 3.0R, 9.0R}
            w = 0.8280258503886867R : p = 0.16271248930088567R
        Case "high-offset"
            input = New Double() {1000000001.0R, 1000000002.0R, 1000000003.0R, 1000000004.0R, 1000000005.0R}
            w = 0.9867621554477195R : p = 0.96717393596804024R
        Case Else : Assert.Fail("Unknown independent SW fixture")
        End Select
        Dim result = SharedAnalysisApplicationService.Run(AnalysisIds.DescriptiveStatistics, New GroupedNumericData({fixture}, {input}), New DescriptiveStatisticsAnalysisOptions({DescriptiveStatistic.ShapiroWilk}, False))
        Assert.AreEqual(w, CDbl(result.Tables(0).Values(2, 1)), 2.0E-12)
        Assert.AreEqual(p, CDbl(result.Tables(0).Values(3, 1)), 2.0E-12)
        Dim document = OutputDocument.FromPreparedAnalysis(result.Document), wire = PortableOutputCodec.WriteDocument(document)
        SameBits(result.Tables(0), PortableOutputCodec.ReadDocument(wire).Artifacts.OfType(Of OutputTableArtifact)().Single().Model)
        Dim semantic = OutputSemanticPlanner.Create(document, Nothing, 0.05, "")
        Assert.AreEqual(1, semantic.Artifacts.First().Cells.Where(Function(c) c.IsPValue).Count())
    End Sub

    <DataTestMethod>
    <DataRow(AssumptionReportKind.Normality)> <DataRow(AssumptionReportKind.Homogeneity)>
    <DataRow(AssumptionReportKind.Symmetry)> <DataRow(AssumptionReportKind.Outliers)>
    Public Sub OtherAssumptionRoutesRetainLegacyBoxOwnershipWithoutUnusedPreparedBox(kind As AssumptionReportKind)
        Dim input = Data()
        Dim report = AssumptionReportPolicy.Build(New AssumptionReportInput(input.Groups, input.GroupNames),
            New AssumptionReportOptions(kind, outlierMethod:=AssumptionOutlierMethod.Grubbs, descriptive:=True, boxSummary:=True))
        Assert.IsTrue(report.Success)
        Assert.IsNull(report.BoxPlot)
        Assert.IsTrue(report.Stages.Contains(AssumptionOutputStage.WindowsBoxSummaryAndChart))
        Dim table = report.Tables.Last().ToArtifact(report.Tables.Count - 1).Model
        Assert.AreEqual("Descriptive Statistics", table.Values(0, 0))
        Assert.AreEqual(5, table.Values(2, 1)) : Assert.AreEqual(3.0, table.Values(3, 1))
        Assert.AreEqual(4, table.Values(2, 2)) : Assert.AreEqual(4.5, table.Values(3, 2))
    End Sub
End Class
