Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class NormalityWorkflowTests
    Private Shared Function Example() As Double()
        Return {-1.2R, -0.7R, -0.3R, 0.0R, 0.15R, 0.32R, 0.5R, 0.9R, 1.1R, 1.3R,
                -0.1R, 0.22R, 0.45R, -0.55R, 0.78R, 1.05R, -0.95R, 0.6R, -0.4R, 0.12R}
    End Function

    Private Shared Function Wide(values As Double()) As SpreadsheetRangeData
        Return New SpreadsheetRangeData With {.StartRow = 8, .StartColumn = 2,
            .RowCount = values.Length + 1, .ColumnCount = 1, .WorksheetId = "sheet", .WorkbookId = "book",
            .Rows = New List(Of List(Of SpreadsheetCellValue)) From {New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("Sample")}}.
                Concat(values.Select(Function(x) New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(x)})).ToList()}
    End Function

    <DataTestMethod>
    <DataRow(False)> <DataRow(True)>
    Public Sub MethodBoundariesKeepAccurateShapiroDiagnosticWithOrWithoutKs(useKs As Boolean)
        Const restriction As String = "Unavailable: Shapiro–Wilk requires 4 to 4,999 observations."
        Dim sizes = {3, 4, 5, 7, 8, 4999, 5000, 5001, 8193}
        Dim methodKeys = {"shapiro", "dagostino", "anderson", "shapiro-francia", "cramer-von-mises"}
        Dim probabilityRows = {3, 6, 9, 12, 15}
        Dim groups = sizes.Select(Function(n) Enumerable.Range(1, n).
            Select(Function(i) distributions.NormSInv((i - 0.375R) / (n + 0.25R))).ToArray()).ToArray()
        Dim names = sizes.Select(Function(n) "n=" & n.ToString(Globalization.CultureInfo.InvariantCulture)).ToArray()
        Dim ks = If(useKs, New KolmogorovSmirnovNormalityOptions(KolmogorovSmirnovNormalityMode.FixedNormal), Nothing)
        Dim options As New NormalityAnalysisOptions(includeDescriptive:=False, includeBoxPlot:=False, ks:=ks)
        Dim run = NormalityApplicationService.Run(New GroupedNumericData(names, groups), options)
        Dim model = run.Tables(0).Model
        Dim styles = OutputSemanticPlanner.Create(New OutputTableArtifact("normality", model), Nothing, options.Alpha, "en").
            Artifacts.Single().Cells
        Assert.AreEqual(16, model.RowCount)
        Assert.AreEqual(sizes.Length + 1, model.ColumnCount)
        Assert.AreEqual(5 * sizes.Length, run.PrimaryTests.Count)
        Assert.AreEqual(If(useKs, sizes.Length, 0), run.Report.KolmogorovSmirnov.Count)

        For g = 0 To sizes.Length - 1
            Dim groupIndex = g
            Dim n = sizes(g)
            Dim admitted = {n >= 4 AndAlso n <= 4999, n >= 9, n >= 8 AndAlso n <= 8192, n >= 5 AndAlso n <= 5000, n >= 8}
            Dim issues = run.Report.Validation.Issues.Where(Function(issue) issue.Code = "NORMALITY_SW_NOT_APPLICABLE" AndAlso
                issue.FieldPath.StartsWith("groups[" & groupIndex.ToString(Globalization.CultureInfo.InvariantCulture) & "]", StringComparison.Ordinal)).ToArray()
            Assert.AreEqual(If(admitted(0), 0, 1), issues.Length)
            If Not admitted(0) Then
                Assert.AreEqual(restriction, issues(0).Message)
                Assert.AreEqual(SpreadsheetValidationSeverity.Information, issues(0).Severity)
                For row = 1 To 3
                    Assert.AreEqual(restriction, model.Values(row, g + 1))
                Next
            End If

            For method = 0 To methodKeys.Length - 1
                Dim row = probabilityRows(method)
                Dim entry = run.PrimaryTests(g * methodKeys.Length + method)
                Dim cell = styles.Single(Function(item) item.Row = row AndAlso item.Column = groupIndex + 1)
                Assert.AreEqual(methodKeys(method), entry.Method)
                Assert.IsTrue(cell.IsPValue)
                If admitted(method) Then
                    Assert.IsTrue(entry.Statistic.HasValue, names(g) & " " & entry.Method)
                    Assert.IsTrue(entry.Probability.HasValue, names(g) & " " & entry.Method)
                    Assert.AreEqual(entry.Probability.Value, model.Values(row, g + 1))
                    Assert.AreEqual(entry.Probability.Value <= options.Alpha, entry.Reject.Value)
                    Assert.AreEqual(entry.Reject.Value, cell.IsSignificant)
                Else
                    Assert.AreEqual(NormalityInferenceAvailability.Inapplicable, entry.Availability)
                    Assert.IsFalse(entry.Statistic.HasValue OrElse entry.Probability.HasValue OrElse entry.Reject.HasValue)
                    Assert.IsFalse(cell.IsSignificant)
                    Assert.IsNull(cell.DisplayPreview)
                End If
            Next
        Next
    End Sub


    <TestMethod>
    Public Sub FiveMethodsUseRetainedGroupSizesAndUnroundedProbabilities()
        Dim source = Wide(Enumerable.Range(1, 20).Select(Function(i) If(i = 20, 1000.0R, CDbl(i))).ToArray())
        source.ColumnCount = 3
        source.Rows(0)(0) = SpreadsheetCellValue.TextCell("Extreme")
        source.Rows(0).Add(SpreadsheetCellValue.TextCell("Near alpha"))
        source.Rows(0).Add(SpreadsheetCellValue.TextCell("Five observations"))
        For i = 1 To 20
            source.Rows(i).Add(If(i <= 10, SpreadsheetCellValue.NumberCell(If(i = 10, 18.0R, CDbl(i))), SpreadsheetCellValue.BlankCell()))
            source.Rows(i).Add(If(i <= 5, SpreadsheetCellValue.NumberCell(CDbl(i)), SpreadsheetCellValue.BlankCell()))
        Next
        Dim options As New NormalityAnalysisOptions(alpha:=0.05175R, includeDescriptive:=False, includeBoxPlot:=False)
        Dim run = NormalityApplicationService.Run(source, options)
        Dim model = run.Tables(0).Model
        Assert.AreEqual(16, model.RowCount)
        Assert.AreEqual(4, model.ColumnCount)
        Assert.AreEqual(35, run.Input.Sources.Count)
        Assert.AreEqual(15, run.PrimaryTests.Count)
        For group = 0 To 2
            CollectionAssert.AreEqual({"shapiro", "dagostino", "anderson", "shapiro-francia", "cramer-von-mises"},
                                      run.PrimaryTests.Skip(group * 5).Take(5).Select(Function(entry) entry.Method).ToArray())
        Next
        Dim sf = run.PrimaryTests(8)
        Assert.AreEqual(NormalityInferenceAvailability.ApproximateProbabilityAvailable, sf.Availability)
        Assert.AreEqual(0.05178624776731518R, sf.Probability.Value, 1.0E-10R)
        Assert.IsFalse(sf.Reject.Value, "The rounded display can equal rounded alpha.")
        Assert.IsTrue(NormalityApplicationService.Run(source, New NormalityAnalysisOptions(alpha:=sf.Probability.Value,
                      includeDescriptive:=False, includeBoxPlot:=False)).PrimaryTests(8).Reject.Value)

        Dim cvm = run.PrimaryTests(4)
        Assert.AreEqual(NormalityInferenceAvailability.CalibrationUnavailable, cvm.Availability)
        Assert.AreEqual(1.407818993946013R, cvm.Statistic.Value, 1.0E-12R)
        Assert.IsFalse(cvm.Probability.HasValue OrElse cvm.Reject.HasValue)
        Assert.AreEqual("p < 7.37 × 10⁻¹⁰ (approximation limit)", model.Values(15, 1))
        Dim style = OutputSemanticPlanner.Create(New OutputTableArtifact("normality", model), Nothing, options.Alpha, "en")
        Dim qualified = style.Artifacts.Single().Cells.Single(Function(cell) cell.Row = 15 AndAlso cell.Column = 1)
        Assert.IsTrue(qualified.IsPValue, "The address is retained for the unavailable p position.")
        Assert.IsFalse(qualified.IsSignificant)
        Assert.IsNull(qualified.DisplayPreview)
        Dim nearAlpha = style.Artifacts.Single().Cells.Single(Function(cell) cell.Row = 12 AndAlso cell.Column = 2)
        Assert.IsTrue(nearAlpha.IsPValue)
        Assert.IsFalse(nearAlpha.IsSignificant)
        Assert.IsNotNull(nearAlpha.DisplayPreview)
        Assert.AreEqual(NormalityInferenceAvailability.Inapplicable, run.PrimaryTests(14).Availability)
        Assert.AreEqual(NormalityInferenceAvailability.ApproximateProbabilityAvailable, run.PrimaryTests(13).Availability)
        For col = 2 To 4
            Dim column = col
            CollectionAssert.AreEqual({3, 6, 9, 12, 15}, model.PvalueCells.Where(Function(cell) cell.BodyColumn = column).
                Select(Function(cell) cell.BodyRow).ToArray())
        Next
    End Sub


    <DataTestMethod>
    <DataRow(10)> <DataRow(12)> <DataRow(15)>
    Public Sub WorksheetPrefixKeepsOnlyIncludedNormalityProbabilityPositions(rows As Integer)
        Dim run = NormalityApplicationService.Run(Wide(Example()), New NormalityAnalysisOptions(includeBoxPlot:=False))
        Dim original As New OutputDocument(run.Tables.Select(Function(table) New OutputTableArtifact("table-" & table.Index.ToString(Globalization.CultureInfo.InvariantCulture), table.Model)))
        Dim target As New SpreadsheetOutputTarget With {.StartRow = 2, .StartColumn = 10}
        Dim extract = WorksheetOutputPrefix.Create(original, target, 2L * rows)
        Assert.AreEqual(rows + 1, extract.FirstOmittedRow)
        Assert.AreSame(original, extract.SourceDocument)
        Dim projected = DirectCast(extract.Document.Artifacts(0), OutputTableArtifact).Model
        Assert.AreEqual(rows, projected.RowCount)
        CollectionAssert.AreEqual({3, 6, 9, 12, 15}.Where(Function(row) row < rows).ToArray(),
                                  projected.PvalueCells.Select(Function(cell) cell.BodyRow).ToArray())
        Assert.IsTrue(projected.PvalueCells.All(Function(cell) cell.BodyColumn = 2))
        Dim full = WorksheetOutputPrefix.Create(original, target, Nothing)
        Assert.AreSame(original, full.Document)
        Assert.AreEqual(19, full.Layout.Placements(1).Bounds.StartRow)
    End Sub


    <DataTestMethod>
    <DataRow(False, False)> <DataRow(True, False)> <DataRow(False, True)> <DataRow(True, True)>
    Public Sub SupplementsKeepPrimaryReportAndSourceBits(descriptive As Boolean, box As Boolean)
        Dim values = Example()
        Dim source = Wide(values)
        Dim options As New NormalityAnalysisOptions(includeDescriptive:=descriptive, includeBoxPlot:=box)
        Dim result = SharedAnalysisApplicationService.Run(AnalysisIds.NormalityTests, source, options)
        Dim detail = DirectCast(result.Detail, NormalityAnalysisResult)
        Dim model = result.PrimaryTable
        Assert.AreEqual(16, model.RowCount)
        Assert.AreEqual(5, model.PvalueCells.Count)
        Assert.AreEqual(0.9794844656744224R, CDbl(model.Values(2, 1)), 0.000002R)
        Assert.AreEqual(0.9272709120184157R, CDbl(model.Values(3, 1)), 0.00004R)
        Assert.AreEqual(0.6728315807977749R, CDbl(model.Values(5, 1)), 0.0000005R)
        Assert.AreEqual(0.7143260341538881R, CDbl(model.Values(6, 1)), 0.0000005R)
        Assert.AreEqual(0.13249538810949948R, CDbl(model.Values(8, 1)), 0.00000001R)
        Assert.AreEqual(0.9809940431783803R, CDbl(model.Values(9, 1)), 0.00000001R)
        CollectionAssert.AreEqual(values.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray(),
                                  detail.Input.Groups(0).Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray())
        Assert.AreEqual(9, detail.Input.Sources(0).WorksheetRow)
        Assert.AreEqual(2, detail.Input.Sources(0).WorksheetColumn)
        Assert.AreEqual(1 + If(descriptive, 1, 0) + If(box, 1, 0), detail.Tables.Count)
        Assert.AreEqual(If(box, 1, 0), detail.PlotArtifacts.Count)
        Assert.IsNull(detail.KsCharts)
        detail.Input.Groups(0)(0) = 99
        Assert.AreEqual(values(0), detail.Input.Groups(0)(0))
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub FixedKsKeepsFitWitnessesAndRoundTripsPreparedDocument(tied As Boolean)
        Dim values = If(tied, {0.0R, 0.0R, 1.0R, 1.0R}, {-1.0R, 0.0R, 1.0R, 2.0R})
        Dim snapshot = Wide(values)
        Dim options As New NormalityAnalysisOptions(includeDescriptive:=False, includeBoxPlot:=False,
            ks:=New KolmogorovSmirnovNormalityOptions(KolmogorovSmirnovNormalityMode.FixedNormal))
        Dim computed = SharedAnalysisApplicationService.Run(AnalysisIds.NormalityTests, snapshot, options)
        Dim detail = DirectCast(computed.Detail, NormalityAnalysisResult)
        Dim inference = detail.Report.KolmogorovSmirnov.Single()
        Assert.AreEqual(If(tied, 0.15865525393145707R, 0.09134474606854293R), inference.Statistic.DPlus, 0.000000001R)
        Assert.AreEqual(If(tied, 0.5R, 0.3413447460685429R), inference.Statistic.DMinus, 0.000000001R)
        Assert.AreEqual(If(tied, 0.26999967167735456R, 0.6347475581065745R), inference.PValue.Value, 0.00000001R)
        Assert.AreEqual(tied, inference.Statistic.HasTies)
        Assert.AreSame(inference.Statistic, detail.KsCharts.Specs.Single().Statistic)
        Dim document = OutputDocument.FromPreparedAnalysis(computed.Document)
        Dim serialized = PortableOutputCodec.WriteDocument(document)
        Console.WriteLine("NORMALITY_FIXED_DOCUMENT=" & serialized)
        Dim replay = PortableOutputCodec.ReadDocument(serialized)
        Assert.AreEqual(serialized, PortableOutputCodec.WriteDocument(replay))
        Dim plotted = replay.Artifacts.OfType(Of OutputPlotArtifact)().Single().Data
        Assert.AreEqual(values.Length, plotted.Sources.Count)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(inference.PValue.Value),
                        BitConverter.DoubleToInt64Bits(PortableOutputCodec.ReadKolmogorovSmirnovPlot(plotted.Payload).PValue.Value))
    End Sub

    <TestMethod>
    Public Sub LongFormatRetainsTypedCategoryMembershipAndUnambiguousSourceOrder()
        Dim source As New SpreadsheetRangeData With {.StartRow = 10, .StartColumn = 2,
            .RowCount = 4, .ColumnCount = 2, .WorksheetId = "sheet", .WorkbookId = "book",
            .Rows = New List(Of List(Of SpreadsheetCellValue)) From {
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.NumberCell(3)},
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("1"), SpreadsheetCellValue.NumberCell(5)},
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("1"), SpreadsheetCellValue.NumberCell(9)},
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.NumberCell(7)}}}
        Dim result = NormalityApplicationService.Run(source, New NormalityAnalysisOptions(includeDescriptive:=False,
            includeBoxPlot:=False, header:=SpreadsheetHeaderMode.None, orientation:=SpreadsheetGroupedOrientation.LongFormat))
        CollectionAssert.AreEqual(New String() {"1", "1"}, result.Input.Names)
        CollectionAssert.AreEqual(New Double() {3.0R, 7.0R}, result.Input.Groups(0))
        CollectionAssert.AreEqual(New Double() {5.0R, 9.0R}, result.Input.Groups(1))
        Assert.AreEqual(13, result.Input.Sources.Single(Function(m) m.GroupIndex = 0 AndAlso m.ObservationIndex = 1).WorksheetRow)
        Assert.IsTrue(result.PrimaryTests.All(Function(test) test.Availability = NormalityInferenceAvailability.Inapplicable AndAlso Not test.Reject.HasValue))
    End Sub

    <TestMethod>
    Public Sub SingletonAndChartQuotaRetainNumericKsTables()
        Dim labels = Enumerable.Range(1, 21).Select(Function(i) "G" & i.ToString(Globalization.CultureInfo.InvariantCulture)).ToArray()
        Dim groups = labels.Select(Function(label) New Double() {0.0R}).ToArray()
        Dim data As New GroupedNumericData(labels, groups)
        Dim options As New NormalityAnalysisOptions(includeDescriptive:=False, includeBoxPlot:=False,
            ks:=New KolmogorovSmirnovNormalityOptions(KolmogorovSmirnovNormalityMode.FixedNormal))
        Dim prepared = NormalityApplicationService.Run(data, options)
        Assert.AreEqual(21, prepared.Report.KolmogorovSmirnov.Count)
        Assert.IsTrue(prepared.Report.KolmogorovSmirnov.All(Function(g) g.N = 1 AndAlso g.PValue.HasValue))
        Assert.IsTrue(prepared.KsCharts.HasUnavailable)
        Assert.AreEqual(0, prepared.KsCharts.Specs.Count)
        Assert.AreEqual(23, prepared.Tables.Count)
    End Sub

    <TestMethod>
    Public Sub RefittedKsRetainsPlusOneCalibrationAndHonorsCancellation()
        Dim data As New GroupedNumericData({"first", "second"}, {Example(), Example()})
        Dim options As New NormalityAnalysisOptions(includeDescriptive:=False, includeBoxPlot:=False,
            ks:=New KolmogorovSmirnovNormalityOptions(replicates:=1999))
        Dim result = NormalityApplicationService.Run(data, options)
        Dim first = result.Report.KolmogorovSmirnov(0).Fitted
        Assert.AreEqual(2731263UI, first.Seed)
        Assert.AreEqual((first.Exceedances.Value + 1.0R) / (first.B + 1.0R), first.PValue.Value)
        Assert.AreEqual(first.Exceedances, result.Report.KolmogorovSmirnov(1).Fitted.Exceedances)
        Using stopped As New CancellationTokenSource()
            stopped.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(
                Sub() SharedAnalysisApplicationService.RunDocument(AnalysisIds.NormalityTests, data, options, stopped.Token))
        End Using
    End Sub

    <TestMethod>
    Public Sub DirectBindingRefusesContradictoryOrDuplicateSources()
        Dim source = Wide({1.0R})
        Dim groups As New GroupedNumericData({"A"}, {New Double() {2.0R}})
        Dim location As New UnivariateObservationSource(0, 0, 2, 1, 9, 2, "book", "sheet", "Input", "B8:B9")
        Assert.ThrowsException(Of ArgumentException)(Sub() NormalityApplicationService.VerifyEvaluatedObservations(source, groups, {location}))
        Dim duplicate As New SourcedGroupedNumericData({"A"}, {New Double() {1.0R, 2.0R}}, {location, location})
        Assert.ThrowsException(Of ArgumentException)(Sub() NormalityApplicationService.Run(duplicate))
    End Sub

    <TestMethod>
    Public Sub ParsedRolesRefuseEqualValuedSwapsHeaderAndCategoryMasquerade()
        Dim source = Wide({2.0R, 2.0R, 4.0R})
        source.ColumnCount = 2
        source.Address = "B8:C11" : source.WorksheetName = "Input"
        source.Rows(0)(0) = SpreadsheetCellValue.NumberCell(2)
        source.Rows(0).Add(SpreadsheetCellValue.TextCell("B"))
        source.Rows(1).Add(SpreadsheetCellValue.NumberCell(2))
        source.Rows(2).Add(SpreadsheetCellValue.BlankCell())
        source.Rows(3).Add(SpreadsheetCellValue.NumberCell(5))
        Dim options As New SpreadsheetGroupedParseOptions With {.PreserveTypedCategoryIdentity = True}
        Dim parsed = ConfigurableGroupedNumericParser.Parse(source, options)
        Assert.IsTrue(parsed.Success)
        NormalityApplicationService.VerifyEvaluatedObservations(source, parsed.Data, parsed.ObservationSources, parsed)
        Dim original = parsed.ObservationSources.ToArray()
        Dim moved As Func(Of UnivariateObservationSource, Integer, Integer, UnivariateObservationSource) =
            Function(s, r, c) New UnivariateObservationSource(s.GroupIndex, s.ObservationIndex, r, c,
                source.StartRow + r - 1, source.StartColumn + c - 1, s.WorkbookId, s.WorksheetId, s.WorksheetName, s.Address)
        Dim reject As Action(Of UnivariateObservationSource()) =
            Sub(candidate) Assert.ThrowsException(Of ArgumentException)(
                Sub() NormalityApplicationService.VerifyEvaluatedObservations(source, parsed.Data, candidate, parsed))
        Dim map = original.ToArray()
        map(0) = moved(original(0), 2, 2) : map(3) = moved(original(3), 2, 1)
        reject(map)
        map = original.ToArray()
        map(0) = moved(original(0), 3, 1) : map(1) = moved(original(1), 2, 1)
        reject(map)
        map = original.ToArray()
        map(0) = moved(original(0), 1, 1)
        reject(map)
        map(0) = moved(original(0), 2, 2)
        reject(map)
        map(0) = New UnivariateObservationSource(0, 0, 2, 1, 9, 2, "foreign", "sheet", "Input", "B8:C11")
        reject(map)
        map(0) = New UnivariateObservationSource(0, 0, 2, 1, 10, 2, "book", "sheet", "Input", "B8:C11")
        reject(map)
        source.Rows(0)(0).NumberValue = 7
        reject(original)

        source.Rows(0)(0) = SpreadsheetCellValue.NumberCell(2)
        source.Rows(0)(1) = SpreadsheetCellValue.NumberCell(2)
        source.Rows(1)(0) = SpreadsheetCellValue.TextCell("2")
        source.Rows(2)(0) = SpreadsheetCellValue.TextCell("2")
        source.Rows(3)(0) = SpreadsheetCellValue.NumberCell(2)
        options.Orientation = SpreadsheetGroupedOrientation.LongFormat
        options.Header = SpreadsheetHeaderMode.None
        options.MinimumObservationsPerGroup = 1
        parsed = ConfigurableGroupedNumericParser.Parse(source, options)
        Assert.IsTrue(parsed.Success)
        CollectionAssert.AreEqual(New String() {"2", "2"}, parsed.Data.GroupNames)
        original = parsed.ObservationSources.ToArray()
        Assert.AreEqual(4, original.Single(Function(s) s.GroupIndex = 0 AndAlso s.ObservationIndex = 1).SelectedRow)
        Assert.AreEqual(2, original.Single(Function(s) s.GroupIndex = 1).SelectedColumn)
        NormalityApplicationService.VerifyEvaluatedObservations(source, parsed.Data, original, parsed)
        map = original.ToArray()
        map(0) = moved(original(0), 1, 1)
        reject(map)
        source.Rows(1)(0) = SpreadsheetCellValue.NumberCell(2)
        reject(original)
    End Sub

    <TestMethod>
    Public Sub KsDocumentBindsSuppliedSourcesToStoredGroupAndOriginalCount()
        Dim values = {0.0R, BitConverter.Int64BitsToDouble(Long.MinValue), 1.0R, 2.0R, 2.0R}
        Dim locations = values.Select(Function(value, i) New UnivariateObservationSource(1, i, 1 + 2 * i, 2,
            11 + 2 * i, 8, "book", "sheet", "Data", "G11:H19")).ToArray()
        Dim first As New UnivariateObservationSource(0, 0, 1, 1, 11, 7, "book", "sheet", "Data", "G11:H19")
        Dim source As New SourcedGroupedNumericData({"A", "B"}, {New Double() {2, 2, 2, 2, 2}, values}, {first}.Concat(locations))
        For Each mode In {KolmogorovSmirnovNormalityMode.FixedNormal, KolmogorovSmirnovNormalityMode.FittedNormalMonteCarlo}
            Dim options As New NormalityAnalysisOptions(includeDescriptive:=False, includeBoxPlot:=False,
                ks:=New KolmogorovSmirnovNormalityOptions(mode, replicates:=1999))
            Dim prepared = SharedAnalysisApplicationService.Run(AnalysisIds.NormalityTests, source, options)
            Dim wire = PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(prepared.Document))
            Dim restored = PortableOutputCodec.ReadDocument(wire)
            Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(restored))
            Dim plots = restored.Artifacts.OfType(Of OutputPlotArtifact)().ToArray()
            Dim groupB = plots.Single(Function(p) p.Id = "plot-ks-group-2")
            CollectionAssert.AreEqual(values.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray(),
                PortableOutputCodec.ReadKolmogorovSmirnovPlot(groupB.Data.Payload).Statistic.OriginalValues.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray())
            CollectionAssert.AreEqual(locations.Select(Function(s) s.WorksheetRow).ToArray(),
                groupB.Data.Sources.Select(Function(s) s.WorksheetRow).ToArray())
            Dim groupA = plots.Single(Function(p) p.Id = "plot-ks-group-1")
            Assert.AreEqual(mode = KolmogorovSmirnovNormalityMode.FixedNormal, groupA.Data.Available)
            Dim fixedMode = mode = KolmogorovSmirnovNormalityMode.FixedNormal
            Assert.AreEqual(If(fixedMode, 1, 0), groupA.Data.Sources.Count)
            Dim result = DirectCast(prepared.Detail, NormalityAnalysisResult)
            Assert.AreEqual(first, result.Report.KolmogorovSmirnov(0).Sources.Single())
            Assert.AreEqual(Not fixedMode, result.Warnings.Any(Function(w) w.Code = "NORMALITY_KS_PLOT_SOURCE_UNAVAILABLE"))
            Const lastKey As String = """group"":1,""observation"":4"
            For Each key In {"""group"":1,""observation"":5", """group"":1,""observation"":999",
                             """group"":0,""observation"":4", """group"":2,""observation"":4"}
                Assert.IsTrue(wire.Contains(lastKey))
                Dim contradiction = wire.Replace(lastKey, key)
                Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadDocument(contradiction))
            Next
        Next
    End Sub

    <DataTestMethod>
    <DataRow("Blom", "SPSS")> <DataRow("Blom", "OLS")> <DataRow("Blom", "R")>
    <DataRow("Rankit", "SPSS")> <DataRow("Rankit", "OLS")> <DataRow("Rankit", "R")>
    <DataRow("Van Der Waerden", "SPSS")> <DataRow("Van Der Waerden", "OLS")> <DataRow("Van Der Waerden", "R")>
    Public Sub QqGeometryUsesSameBoundSampleAndStoredLine(score As String, line As String)
        Dim values = {3.0R, 1.0R, 2.0R, 2.0R, 5.0R, BitConverter.Int64BitsToDouble(Long.MinValue), 0.0R}
        Dim prepared = NormalityApplicationService.Run(Wide(values), New NormalityAnalysisOptions(includeDescriptive:=False, includeBoxPlot:=False))
        Dim plot = NormalityDistributionCheck.Prepare(prepared, 0, score, line, ordinary:=True, detrended:=True, descriptive:=False)
        Dim ordinals = plot.Ordinary.SortedToSource
        CollectionAssert.AreEqual(New Integer() {5, 6, 1, 2, 3, 0, 4}, ordinals)
        CollectionAssert.AreEqual(ordinals, plot.Detrended.SourceOrdinals)
        Assert.AreEqual(values.Length, plot.Sources.Count)
        Assert.AreEqual(14, plot.Sources(5).WorksheetRow)
        Assert.AreEqual(Long.MinValue, BitConverter.DoubleToInt64Bits(plot.Ordinary.X(0)))
        Assert.AreEqual(plot.Ordinary.Y(3), plot.Ordinary.Y(4))
        Dim replay = PortableOutputCodec.ReadDetrendedNormalPlot(PortableOutputCodec.WriteDetrendedNormalPlot(plot.Detrended))
        CollectionAssert.AreEqual(plot.Detrended.Delta, replay.Delta)
    End Sub
End Class
