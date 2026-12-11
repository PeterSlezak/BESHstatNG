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
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Core.equivalencetests
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class IndependentMeanWorkflowTests
    Public Property TestContext As TestContext
    Private Shared Function Data(Optional name As String = "anchor") As GroupedNumericData
        Dim a As Double() = {1, 2, 3, 4, 5}, b As Double() = {2, 2, 5, 9}
        Select Case name
            Case "reverse" : Dim tmp = a : a = b : b = tmp
            Case "identical" : a = {1, 2, 2, 3} : b = {1, 2, 2, 3}
            Case "small" : a = {1, 3} : b = {2, 8}
            Case "oneconstant" : a = {3, 3, 3, 3} : b = {1, 2, 4, 7}
            Case "offset" : a = a.Select(Function(v) v + 100000000.0).ToArray() : b = b.Select(Function(v) v + 100000000.0).ToArray()
            Case "tiny" : a = {1, 2, 3, 4, 5} : b = a.Select(Function(v) v + 10000.0).ToArray()
        End Select
        Return New GroupedNumericData({"control 同", "experimental Ž"}, {a, b})
    End Function
    Private Shared Function MakeOptions(mode As Integer, pooled As Boolean, Optional alpha As Double = 0.05, Optional margin As Double = 6,
                                    Optional descriptive As Boolean = False, Optional box As Boolean = False) As UnpairedTTestAnalysisOptions
        Return New UnpairedTTestAnalysisOptions(CType(mode, IndependentMeanHypothesis), If(pooled, IndependentVariance.Pooled, IndependentVariance.Welch), alpha,
            If(mode = 0, CType(Nothing, Nullable(Of Double)), margin), descriptive, box, explicitInputOrder:=mode <> 0)
    End Function
    Private Shared Function FindReference(name As String, pooled As Boolean, alpha As Double, margin As Double) As Dictionary(Of String, String)
        Dim lines = File.ReadAllLines(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData/IndependentMeanReferences/reference.tsv")), keys = lines(0).Split(ChrW(9))
        Return lines.Skip(1).Select(Function(l) l.Split(ChrW(9))).Select(Function(v) keys.Select(Function(k, i) New KeyValuePair(Of String, String)(k, v(i))).ToDictionary(Function(p) p.Key, Function(p) p.Value)).
            Single(Function(row) row("design") = name AndAlso row("pooled") = If(pooled, "TRUE", "FALSE") AndAlso Double.Parse(row("alpha"), CultureInfo.InvariantCulture) = alpha AndAlso Double.Parse(row("margin"), CultureInfo.InvariantCulture) = margin)
    End Function
    Private Shared Sub Near(row As Dictionary(Of String, String), key As String, actual As Double)
        Dim expected = Double.Parse(row(key), CultureInfo.InvariantCulture)
        Dim tolerance = If(key = "p" OrElse key.EndsWith("P", StringComparison.Ordinal), 2.0E-12, 2.0E-11 + Math.Abs(expected) * 2.0E-12)
        Assert.AreEqual(expected, actual, tolerance, key)
        If key = "p" AndAlso expected < 0.00000001 AndAlso expected > 0 Then Assert.AreEqual(1.0, actual / expected, 2.0E-8, "Tiny-tail relative budget")
    End Sub
    Public Shared Sub SameBits(expected As ResultTableOutputModel, actual As ResultTableOutputModel)
        Assert.AreEqual(expected.RowCount, actual.RowCount) : Assert.AreEqual(expected.ColumnCount, actual.ColumnCount)
        Assert.AreEqual(expected.TitleRows, actual.TitleRows) : Assert.AreEqual(expected.HeaderTopRows, actual.HeaderTopRows)
        Assert.AreEqual(expected.HeaderLeftColumns, actual.HeaderLeftColumns) : Assert.AreEqual(expected.FooterRows, actual.FooterRows)
        CollectionAssert.AreEqual(expected.PvalueColumns.ToArray(), actual.PvalueColumns.ToArray())
        CollectionAssert.AreEqual(expected.PvalueCells.Select(Function(c) c.BodyRow.ToString() & ":" & c.BodyColumn.ToString()).ToArray(), actual.PvalueCells.Select(Function(c) c.BodyRow.ToString() & ":" & c.BodyColumn.ToString()).ToArray())
        For r = 0 To expected.RowCount - 1
            For c = 0 To expected.ColumnCount - 1
                Dim a = expected.Values(r, c), b = actual.Values(r, c)
                If TypeOf a Is Double Then
                    Assert.IsInstanceOfType(b, GetType(Double))
                    Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(a)), BitConverter.DoubleToInt64Bits(CDbl(b)), r.ToString() & "," & c.ToString())
                Else
                    Assert.AreEqual(If(a Is Nothing, Nothing, a.GetType()), If(b Is Nothing, Nothing, b.GetType()))
                    Assert.AreEqual(a, b)
                End If
            Next
        Next
    End Sub
    <DataTestMethod>
    <DataRow("anchor", False, 0.05)>
    <DataRow("anchor", False, 0.1)>
    <DataRow("anchor", True, 0.05)>
    <DataRow("anchor", True, 0.1)>
    <DataRow("reverse", False, 0.05)>
    <DataRow("reverse", False, 0.1)>
    <DataRow("reverse", True, 0.05)>
    <DataRow("reverse", True, 0.1)>
    <DataRow("identical", False, 0.05)>
    <DataRow("identical", False, 0.1)>
    <DataRow("identical", True, 0.05)>
    <DataRow("identical", True, 0.1)>
    <DataRow("small", False, 0.05)>
    <DataRow("small", False, 0.1)>
    <DataRow("small", True, 0.05)>
    <DataRow("small", True, 0.1)>
    <DataRow("oneconstant", False, 0.05)>
    <DataRow("oneconstant", False, 0.1)>
    <DataRow("oneconstant", True, 0.05)>
    <DataRow("oneconstant", True, 0.1)>
    <DataRow("offset", False, 0.05)>
    <DataRow("offset", False, 0.1)>
    <DataRow("offset", True, 0.05)>
    <DataRow("offset", True, 0.1)>
    <DataRow("tiny", False, 0.05)>
    <DataRow("tiny", False, 0.1)>
    <DataRow("tiny", True, 0.05)>
    <DataRow("tiny", True, 0.1)>
    Public Sub OrdinaryPooledAndWelchMatchIndependentRIncludingNumericIntervals(name As String, pooled As Boolean, alpha As Double)
        Dim input = Data(name), result = UnpairedTTestApplicationService.Run(input, MakeOptions(0, pooled, alpha)), m = result.Metrics, reference = FindReference(name, pooled, alpha, 6)
        For Each pair In New String()() {New String() {"difference", "MeanDifference"}, New String() {"se", "StandardError"}, New String() {"df", "DegreesOfFreedom"}, New String() {"t", "TStatistic"}, New String() {"p", "PValue"}, New String() {"lower", "ConfidenceLower"}, New String() {"upper", "ConfidenceUpper"}}
            Near(reference, pair(0), m(pair(1)))
        Next
        Assert.AreEqual(alpha, m("IntervalAlpha"), 0.0)
        Dim old As New UnpairedTtest(input.Groups, input.GroupNames) : old.compute(alpha)
        SameBits(old.wrapResults()(If(pooled, 0, 1)).ToOutputModel(), result.Tables(0).Artifact.Model)
        Assert.AreEqual(If(pooled, 1, 2), result.Tables(0).Artifact.Model.PvalueCells.Count)
    End Sub
    <DataTestMethod>
    <DataRow(1, False, 0.05, 1)>
    <DataRow(1, False, 0.05, 4)>
    <DataRow(1, False, 0.05, 6)>
    <DataRow(1, False, 0.025, 1)>
    <DataRow(1, False, 0.025, 4)>
    <DataRow(1, False, 0.025, 6)>
    <DataRow(1, True, 0.05, 1)>
    <DataRow(1, True, 0.05, 4)>
    <DataRow(1, True, 0.05, 6)>
    <DataRow(1, True, 0.025, 1)>
    <DataRow(1, True, 0.025, 4)>
    <DataRow(1, True, 0.025, 6)>
    <DataRow(2, False, 0.05, 1)>
    <DataRow(2, False, 0.05, 4)>
    <DataRow(2, False, 0.05, 6)>
    <DataRow(2, False, 0.025, 1)>
    <DataRow(2, False, 0.025, 4)>
    <DataRow(2, False, 0.025, 6)>
    <DataRow(2, True, 0.05, 1)>
    <DataRow(2, True, 0.05, 4)>
    <DataRow(2, True, 0.05, 6)>
    <DataRow(2, True, 0.025, 1)>
    <DataRow(2, True, 0.025, 4)>
    <DataRow(2, True, 0.025, 6)>
    Public Sub DirectionalModesMatchEveryRFieldAndPreserveExistingMarginRefusal(mode As Integer, pooled As Boolean, alpha As Double, margin As Double)
        If mode = 2 AndAlso margin <= 1.5 Then
            Assert.ThrowsException(Of ArgumentOutOfRangeException)(Function() UnpairedTTestApplicationService.Run(Data(), MakeOptions(mode, pooled, alpha, margin)))
            Return
        End If
        Dim result = UnpairedTTestApplicationService.Run(Data(), MakeOptions(mode, pooled, alpha, margin)), m = result.Metrics, row = FindReference("anchor", pooled, alpha, margin)
        Near(row, "directionalDifference", m("MeanDifference")) : Near(row, "se", m("StandardError")) : Near(row, "df", m("DegreesOfFreedom"))
        Near(row, "oneSidedLower", m("ConfidenceLower")) : Near(row, "directionalUpper", m("ConfidenceUpper"))
        Assert.AreEqual(2 * alpha, m("IntervalAlpha"), 0.0)
        Assert.IsNotNull(result.MarginAssessment)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(m("ConfidenceLower")), BitConverter.DoubleToInt64Bits(result.MarginAssessment.LowerLimit))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(m("ConfidenceUpper")), BitConverter.DoubleToInt64Bits(result.MarginAssessment.UpperLimit))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(m("MeanDifference")), BitConverter.DoubleToInt64Bits(result.MarginAssessment.Estimate))
        Assert.IsFalse(GetType(PreparedMarginAssessment).GetProperties().Any(Function(p) p.CanWrite))
        If mode = 1 Then
            Near(row, "lowerT", m("TStatistic")) : Near(row, "lowerP", m("PValue")) : Near(row, "oneSidedLower", m("LowerOneSidedLimit"))
            Assert.AreEqual(-margin, m("NonInferiorityLimit"), 0.0)
            Assert.AreEqual(m("PValue") <= alpha, result.SupportsHypothesis.Value)
            Assert.AreEqual(1, result.Tables(0).Artifact.Model.PvalueCells.Count)
        Else
            Near(row, "lowerT", m("LowerComponentStatistic")) : Near(row, "upperT", m("UpperComponentStatistic"))
            Near(row, "lowerP", m("LowerComponentPValue")) : Near(row, "upperP", m("UpperComponentPValue")) : Near(row, "tostP", m("PValue"))
            Assert.AreEqual(m("LowerComponentPValue") <= alpha AndAlso m("UpperComponentPValue") <= alpha, result.SupportsHypothesis.Value)
            Assert.AreEqual(3, result.Tables(0).Artifact.Model.PvalueCells.Count)
        End If
    End Sub
    <DataTestMethod>
    <DataRow(0, False, False, False)>
    <DataRow(0, False, False, True)>
    <DataRow(0, False, True, False)>
    <DataRow(0, False, True, True)>
    <DataRow(0, True, False, False)>
    <DataRow(0, True, False, True)>
    <DataRow(0, True, True, False)>
    <DataRow(0, True, True, True)>
    <DataRow(1, False, False, False)>
    <DataRow(1, False, False, True)>
    <DataRow(1, False, True, False)>
    <DataRow(1, False, True, True)>
    <DataRow(1, True, False, False)>
    <DataRow(1, True, False, True)>
    <DataRow(1, True, True, False)>
    <DataRow(1, True, True, True)>
    <DataRow(2, False, False, False)>
    <DataRow(2, False, False, True)>
    <DataRow(2, False, True, False)>
    <DataRow(2, False, True, True)>
    <DataRow(2, True, False, False)>
    <DataRow(2, True, False, True)>
    <DataRow(2, True, True, False)>
    <DataRow(2, True, True, True)>
    Public Sub AllModesAndIndependentSupplementsKeepExactDocumentWirePlanAndPValueRoles(mode As Integer, pooled As Boolean, descriptive As Boolean, box As Boolean)
        Dim options = IndependentMeanWorkflowTests.MakeOptions(mode, pooled, descriptive:=descriptive, box:=box)
        Dim actual = SharedAnalysisApplicationService.Run(AnalysisIds.UnpairedTTest, Data(), options), detail = DirectCast(actual.Detail, UnpairedTTestApplicationResult)
        Assert.AreEqual(1 + If(descriptive, 1, 0) + If(box, 1, 0), actual.Tables.Count)
        If Not descriptive Then Assert.IsNull(detail.SupplementaryReport)
        If descriptive Then Assert.AreEqual(19, actual.Tables(1).RowCount)
        Assert.AreEqual(box, detail.BoxPlot IsNot Nothing)
        Dim document = OutputDocument.FromPreparedAnalysis(actual.Document), wire = PortableOutputCodec.WriteDocument(document), decoded = PortableOutputCodec.ReadDocument(wire)
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(decoded))
        Assert.AreEqual(If(box, 1, 0), document.Artifacts.OfType(Of OutputPlotArtifact)().Count())
        Dim semantic = OutputSemanticPlanner.Create(document, Nothing, options.Alpha, "")
        Dim layout = OutputLayoutPlanner.Create(document, New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.CurrentWorksheet, .StartRow = 3, .StartColumn = 8}, semanticPlan:=semantic)
        Dim plan = OfficeOutputPlanAdapter.PrepareWithPortableErrors(document, semantic, layout)
        For i = 0 To actual.Tables.Count - 1
            SameBits(actual.Tables(i), decoded.Artifacts.OfType(Of OutputTableArtifact)().ElementAt(i).Model)
            Dim table = actual.Tables(i), cells = plan.Tables(i).Cells
            For r = 0 To table.RowCount - 1
                For c = 0 To table.ColumnCount - 1
                    Dim rr = r, cc = c
                    If TypeOf table.Values(r, c) Is Double AndAlso Not Double.IsNaN(CDbl(table.Values(r, c))) AndAlso Not Double.IsInfinity(CDbl(table.Values(r, c))) Then
                        Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(table.Values(r, c))), BitConverter.DoubleToInt64Bits(cells.Single(Function(cell) cell.Row = rr AndAlso cell.Column = cc).Value.NumberValue.Value))
                    End If
                Next
            Next
        Next
        Assert.AreEqual(If(mode = 2, 3, If(mode = 0 AndAlso Not pooled, 2, 1)), semantic.Artifacts.First().Cells.Where(Function(c) c.IsPValue).Count())
        Assert.AreEqual(AnalysisMetricRole.Statistic, actual.Document.Metrics.Single(Function(m) m.Name = "Alpha").Role)
        Assert.AreEqual(AnalysisMetricRole.PValue, actual.Document.Metrics.Single(Function(m) m.Name = "PValue").Role)
        If mode = 2 Then Assert.AreEqual(AnalysisMetricRole.PValue, actual.Document.Metrics.Single(Function(m) m.Name = "LowerComponentPValue").Role)
        If TestContext IsNot Nothing Then
            Dim name = "independent-" & mode.ToString() & "-" & pooled.ToString() & "-" & descriptive.ToString() & "-" & box.ToString()
            Dim root = Path.Combine(TestContext.TestRunDirectory, name) : Directory.CreateDirectory(root)
            Dim captures As New List(Of KeyValuePair(Of String, String)) From {New KeyValuePair(Of String, String)("document.json", wire)}
#If NETCOREAPP Then
            captures.Add(New KeyValuePair(Of String, String)("plan.json", System.Text.Json.JsonSerializer.Serialize(plan, New System.Text.Json.JsonSerializerOptions With {.PropertyNamingPolicy = System.Text.Json.JsonNamingPolicy.CamelCase})))
            captures.Add(New KeyValuePair(Of String, String)("metrics.json", System.Text.Json.JsonSerializer.Serialize(actual.Document.ToContractSnapshot(), New System.Text.Json.JsonSerializerOptions With {.PropertyNamingPolicy = System.Text.Json.JsonNamingPolicy.CamelCase})))
#End If
            For Each pair In captures
                Dim file = Path.Combine(root, pair.Key) : System.IO.File.WriteAllText(file, pair.Value, New UTF8Encoding(False)) : TestContext.AddResultFile(file)
            Next
        End If
    End Sub
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualGroupReversalReversesOrdinaryAndDirectionalContrastsAndIntervals(pooled As Boolean)
        For mode = 0 To 2
            Dim forward = UnpairedTTestApplicationService.Run(Data(), MakeOptions(mode, pooled)), backward = UnpairedTTestApplicationService.Run(Data("reverse"), MakeOptions(mode, pooled))
            Assert.AreEqual(-forward.Metrics("MeanDifference"), backward.Metrics("MeanDifference"), 0.0)
            Assert.AreEqual(-forward.Metrics("ConfidenceUpper"), backward.Metrics("ConfidenceLower"), 2.0E-11)
            If mode = 1 Then Assert.AreNotEqual(forward.Metrics("PValue"), backward.Metrics("PValue"))
        Next
    End Sub
    Private Shared Function Vector(values As Object(), start As Integer, column As Integer) As SpreadsheetRangeData
        Return New SpreadsheetRangeData With {.WorkbookId = "synthetic", .WorksheetId = "sheet", .WorksheetName = "Input", .Address = "column", .StartRow = start, .StartColumn = column, .RowCount = values.Length, .ColumnCount = 1,
            .Rows = values.Select(Function(v) New List(Of SpreadsheetCellValue) From {If(v Is Nothing, SpreadsheetCellValue.BlankCell(), If(TypeOf v Is String, SpreadsheetCellValue.TextCell(CStr(v)), SpreadsheetCellValue.NumberCell(CDbl(v))))}).ToList()}
    End Function
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)>
    Public Sub SeparateRangesPreserveUnequalNPhysicalGapsDuplicateLabelsAndExplicitRoles(mode As Integer)
        Dim first = Vector(New Object() {"同", 1.0, Nothing, 2.0, 3.0, 4.0, 5.0}, 5, 2), second = Vector(New Object() {"同", 2.0, 2.0, 5.0, 9.0}, 20, 7)
        Dim result = UnpairedTTestApplicationService.Run(first, second, MakeOptions(mode, False, box:=True))
        CollectionAssert.AreEqual(New Integer() {5, 4}, result.Input.Groups.Select(Function(g) g.Length).ToArray())
        CollectionAssert.AreEqual(New String() {"同", "同"}, result.Input.Names)
        CollectionAssert.AreEqual(New Integer() {6, 8, 9, 10, 11, 21, 22, 23, 24}, result.Input.Sources.Select(Function(s) s.WorksheetRow).ToArray())
        Assert.AreEqual(7, result.Input.Sources.Last().WorksheetColumn)
        Assert.AreEqual(If(mode = 0, -1.5, 1.5), result.Metrics("MeanDifference"), 0.0)
        Dim old = result.Input.Groups : old(0)(0) = -900 : first.Rows(1)(0).NumberValue = -100
        Assert.AreEqual(1.0, result.Input.Groups(0)(0), 0.0)
        Assert.AreEqual(1.0, result.BoxPlot.Groups(0).Aggregate.RawValues(0), 0.0)
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)>
    Public Sub WrongGroupCountsOrInsufficientObservationsNeverExecute(kind As Integer)
        Dim groups = If(kind = 0, New Double()() {}, If(kind = 1, New Double()() {New Double() {1, 2}}, If(kind = 2, New Double()() {New Double() {1, 2}, New Double() {2}}, New Double()() {New Double() {1, 2}, New Double() {2, 3}, New Double() {3, 4}})))
        Dim invalid = New GroupedNumericData(Enumerable.Range(0, groups.Length).Select(Function(i) "group").ToArray(), groups)
        Assert.ThrowsException(Of ArgumentException)(Function() UnpairedTTestApplicationService.Run(invalid, MakeOptions(0, False)))
    End Sub
    <DataTestMethod> <DataRow("NaN")> <DataRow("Infinity")> <DataRow("-1")> <DataRow("0")>
    Public Sub InvalidExplicitAlphaAndMarginAreNeverCoerced(text As String)
        Dim value = Double.Parse(text, CultureInfo.InvariantCulture)
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Function() New UnpairedTTestAnalysisOptions(alpha:=value))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Function() New UnpairedTTestAnalysisOptions(margin:=value))
    End Sub
    <TestMethod>
    Public Sub DirectionUnknownEnumsCancellationAndDefaultSnapshotsAreExplicit()
        Assert.ThrowsException(Of ArgumentException)(Function() New UnpairedTTestAnalysisOptions(hypothesis:=CType(99, IndependentMeanHypothesis)))
        Assert.ThrowsException(Of ArgumentException)(Function() New UnpairedTTestAnalysisOptions(variance:=CType(99, IndependentVariance)))
        Assert.ThrowsException(Of ArgumentException)(Function() New UnpairedTTestAnalysisOptions(IndependentMeanHypothesis.NonInferiority, margin:=6))
        Assert.ThrowsException(Of ArgumentException)(Function() New UnpairedTTestAnalysisOptions(IndependentMeanHypothesis.Equivalence, margin:=6, explicitInputOrder:=True, orientation:=SpreadsheetGroupedOrientation.LongFormat))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Function() New UnpairedTTestAnalysisOptions(IndependentMeanHypothesis.NonInferiority, alpha:=0.5, margin:=6, explicitInputOrder:=True))
        Assert.ThrowsException(Of OperationCanceledException)(Function() UnpairedTTestApplicationService.Run(Data(), MakeOptions(0, False), New CancellationToken(True)))
        Dim options As New UnpairedTTestAnalysisOptions()
        Assert.AreEqual(IndependentVariance.Welch, options.Variance) : Assert.AreEqual(IndependentMeanHypothesis.TwoSidedDifference, options.Hypothesis)
        Assert.IsTrue(options.IncludeDescriptive) : Assert.IsTrue(options.IncludeBoxPlot) : Assert.IsFalse(options.Margin.HasValue)
        Assert.ThrowsException(Of ArgumentException)(Function() UnpairedTTestApplicationService.Run(Vector(New Object() {"A", 1.0, 2.0}, 5, 2), Vector(New Object() {"B", 2.0, 3.0}, 20, 7), New UnpairedTTestAnalysisOptions(orientation:=SpreadsheetGroupedOrientation.LongFormat)))
        Dim result = UnpairedTTestApplicationService.Run(Data())
        Assert.AreEqual(3, result.Tables.Count) : Assert.AreEqual(0, result.Input.Sources.Count)
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)>
    Public Sub InvalidKindsAndErrorCellsRemainErrorsRatherThanExcludedBlanks(kind As Integer)
        Dim first = Vector(New Object() {"A", 1.0, 2.0, 3.0}, 5, 2), second = Vector(New Object() {"B", 2.0, 3.0, 4.0}, 20, 7)
        first.Rows(1)(0) = If(kind = 0, SpreadsheetCellValue.TextCell("1"), If(kind = 1, SpreadsheetCellValue.ErrorCell("#NUM!", "native-error"), If(kind = 2, SpreadsheetCellValue.NumberCell(Double.NaN), SpreadsheetCellValue.NumberCell(Double.PositiveInfinity))))
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() UnpairedTTestApplicationService.Run(first, second, MakeOptions(0, False)))
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)>
    Public Sub HeaderRequiredNoneAndAutoUseExistingIndependentVectorAdmission(header As Integer)
        Dim values = If(header = 1, New Object() {1.0, 2.0, 3.0}, New Object() {"A", 1.0, 2.0, 3.0})
        Dim options As New UnpairedTTestAnalysisOptions(includeDescriptive:=False, includeBoxPlot:=False, header:=CType(header, SpreadsheetHeaderMode))
        Dim result = UnpairedTTestApplicationService.Run(Vector(values, 5, 2), Vector(values, 20, 7), options)
        CollectionAssert.AreEqual(New Integer() {3, 3}, result.Input.Groups.Select(Function(g) g.Length).ToArray())
        Assert.AreEqual(0.0, result.Metrics("MeanDifference"), 0.0)
    End Sub
    <TestMethod>
    Public Sub LongInputAdmitsExactlyTwoGroupsAndPreservesPhysicalNumericRowsOnlyForOrdinary()
        Dim range As New SpreadsheetRangeData With {.RowCount = 8, .ColumnCount = 2, .StartRow = 20, .StartColumn = 2, .Address = "B20:C27"}
        For Each row In New Object()() {New Object() {"ID", "Value"}, New Object() {"B", 2.0}, New Object() {Nothing, Nothing}, New Object() {"A", 1.0}, New Object() {"B", 5.0}, New Object() {"A", 2.0}, New Object() {"B", 9.0}, New Object() {"A", 3.0}}
            range.Rows.Add(row.Select(Function(v) If(v Is Nothing, SpreadsheetCellValue.BlankCell(), If(TypeOf v Is String, SpreadsheetCellValue.TextCell(CStr(v)), SpreadsheetCellValue.NumberCell(CDbl(v))))).ToList())
        Next
        Dim options As New UnpairedTTestAnalysisOptions(includeDescriptive:=False, includeBoxPlot:=True, orientation:=SpreadsheetGroupedOrientation.LongFormat)
        Dim result = UnpairedTTestApplicationService.Run(range, options)
        CollectionAssert.AreEqual(New String() {"B", "A"}, result.Input.Names)
        CollectionAssert.AreEqual(New Integer() {21, 23, 24, 25, 26, 27}, result.Input.Sources.Select(Function(s) s.WorksheetRow).ToArray())
        Assert.AreEqual(3, result.Input.Sources.First().WorksheetColumn)
        Assert.ThrowsException(Of ArgumentException)(Function() New UnpairedTTestAnalysisOptions(IndependentMeanHypothesis.NonInferiority, margin:=6, explicitInputOrder:=True, orientation:=SpreadsheetGroupedOrientation.LongFormat))
    End Sub
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub BoxOnlyRetainsMixedSignedZerosAndPhysicalGapWithoutDescriptiveOrShapiro(pooled As Boolean)
        Dim first As New List(Of Object) From {"constant zero ties"}
        For i = 0 To 39
            If i = 20 Then first.Add(Nothing)
            first.Add(If(i Mod 2 = 0, BitConverter.Int64BitsToDouble(Long.MinValue), 0.0))
        Next
        Dim input1 = Vector(first.ToArray(), 5, 2), input2 = Vector(New Object() {"other", 1.0, 2.0, 3.0, 4.0}, 60, 7)
        Dim result = UnpairedTTestApplicationService.Run(input1, input2, MakeOptions(0, pooled, box:=True))
        Assert.IsNull(result.SupplementaryReport) : Assert.AreEqual(2, result.Tables.Count)
        Dim raw = result.BoxPlot.Groups(0).Aggregate.RawValues
        CollectionAssert.AreEqual(Enumerable.Range(0, 40).Select(Function(i) If(i Mod 2 = 0, Long.MinValue, 0L)).ToArray(), raw.Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray())
        Assert.AreEqual(27, result.Input.Sources.Single(Function(s) s.GroupIndex = 0 AndAlso s.ObservationIndex = 20).WorksheetRow)
        Dim document = New OutputDocument(result.Tables.Select(Function(t) DirectCast(New OutputTableArtifact("table-" & t.Artifact.Index.ToString(), t.Artifact.Model), OutputArtifact)).Concat(result.PlotArtifacts))
        Dim round = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(document))
        Assert.AreEqual(44, round.Artifacts.OfType(Of OutputPlotArtifact)().Single().Data.Sources.Count)
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)>
    Public Sub BothConstantDesignsKeepOriginalCoreUnavailableOrRefusalBehavior(design As Integer)
        Dim groups As Double()() = {New Double() {0, 0, 0, 0}, Enumerable.Repeat(If(design = 0, 0.0, 3.0), 4).ToArray()}
        If design = 2 Then groups(0) = Enumerable.Repeat(BitConverter.Int64BitsToDouble(Long.MinValue), 4).ToArray()
        For Each pooled In New Boolean() {False, True}
            Dim engine As New UnpairedTtest(groups, {"A", "B"}), expected As ResultTableOutputModel = Nothing, errorType As Type = Nothing
            Try
                engine.compute() : expected = engine.wrapResults()(If(pooled, 0, 1)).ToOutputModel()
            Catch ex As ArgumentException
                errorType = ex.GetType()
            Catch ex As InvalidOperationException
                errorType = ex.GetType()
            End Try
            Try
                Dim actual = UnpairedTTestApplicationService.Run(New GroupedNumericData({"A", "B"}, groups), MakeOptions(0, pooled))
                Assert.IsNull(errorType) : SameBits(expected, actual.Tables(0).Artifact.Model)
            Catch ex As ArgumentException
                Assert.AreEqual(errorType, ex.GetType())
            Catch ex As InvalidOperationException
                Assert.AreEqual(errorType, ex.GetType())
            End Try
            Assert.ThrowsException(Of InvalidOperationException)(Function() UnpairedTTestApplicationService.Run(New GroupedNumericData({"A", "B"}, groups), MakeOptions(1, pooled)))
        Next
    End Sub
    <TestMethod>
    Public Sub OptionalBoxQuotaRefusalKeepsCompleteOrdinaryInferenceAndFullNativePreparedBox()
        Dim label = New String("x"c, PortableOutputCodec.MaximumCharacters + 1)
        Dim input = New GroupedNumericData({label, "B"}, Data().Groups)
        Dim result = UnpairedTTestApplicationService.Run(input, MakeOptions(0, False, box:=True))
        Assert.AreEqual(-1.5, result.Metrics("MeanDifference"), 0.0)
        Assert.IsNotNull(result.BoxPlot) : Assert.AreEqual(5, result.BoxPlot.Groups(0).Aggregate.N)
        Assert.IsFalse(result.PlotArtifacts.Single().Data.TransportAvailable)
        Assert.IsFalse(String.IsNullOrWhiteSpace(result.PlotArtifacts.Single().Data.TransportDiagnostic))
        Assert.AreEqual(2, result.Tables.Count)
    End Sub
    <DataTestMethod> <DataRow(1, False)> <DataRow(1, True)> <DataRow(2, False)> <DataRow(2, True)>
    Public Sub StoredProbabilityBoundaryUsesInclusiveEngineRuleWithoutRoundedCiDecision(mode As Integer, pooled As Boolean)
        Dim input = Data(), alpha As Double
        If mode = 1 Then
            alpha = EquivalenceNonInferiorityMethods.TestUnpairedMeansNonInferiority(input.Groups(0), input.Groups(1), 6, 0.05, pooled).PValue
        Else
            alpha = EquivalenceNonInferiorityMethods.TestUnpairedMeansEquivalence(input.Groups(0), input.Groups(1), -6, 6, 0.05, pooled).TostPValue
        End If
        'This is a source-derived decision/ULP property, not an independently refitted numerical golden.
        Dim bits = BitConverter.DoubleToInt64Bits(alpha)
        For Each offset In New Long() {-1, 0, 1}
            Dim level = BitConverter.Int64BitsToDouble(bits + offset)
            Dim result = UnpairedTTestApplicationService.Run(input, MakeOptions(mode, pooled, level))
            Assert.AreEqual(bits, BitConverter.DoubleToInt64Bits(result.Metrics("PValue")))
            Assert.AreEqual(offset >= 0, result.SupportsHypothesis.Value)
            Assert.AreEqual(level, result.Metrics("Alpha"), 0.0)
            Assert.AreEqual(2 * level, result.MarginAssessment.IntervalAlpha, 0.0)
        Next
    End Sub
End Class
