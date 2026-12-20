Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass> <DoNotParallelize>
Public Class GroupedSupplementaryTests
    'Prospective expectations: ordinary integer arithmetic and accepted independent
    '86 reference budgets. Existing frozen fixtures are not rewritten.
    Private Shared Function Groups() As Double()()
        Return {New Double() {1, 2, 3}, New Double() {2, 3, 4}, New Double() {5, 6, 7}}
    End Function
    Private Shared Function Wide() As SpreadsheetRangeData
        Dim data As New SpreadsheetRangeData With {.RowCount = 8, .ColumnCount = 3, .StartRow = 101, .StartColumn = 7,
            .WorkbookId = "synthetic-book", .WorksheetId = "synthetic-sheet", .WorksheetName = "Žltý hárok", .Address = "G101:I108"}
        Dim values = Groups(), names = {"Žltý", "同", "Žltý"}
        For row = 0 To 7
            Dim cells As New List(Of SpreadsheetCellValue)
            For col = 0 To 2
                If row = 0 Then
                    cells.Add(SpreadsheetCellValue.TextCell(names(col)))
                ElseIf {1, 3, 7}.Contains(row) Then
                    cells.Add(SpreadsheetCellValue.NumberCell(values(col)(Array.IndexOf(New Integer() {1, 3, 7}, row))))
                Else
                    cells.Add(SpreadsheetCellValue.BlankCell())
                End If
            Next
            data.Rows.Add(cells)
        Next
        Return data
    End Function
    Public Shared Function Cases() As IEnumerable(Of Object())
        Return From method In New String() {"anova.oneway", "nonparametric.kruskal-wallis"}
               From flags In Enumerable.Range(0, 64)
               From culture In New String() {"", "sk-SK"}
               Select New Object() {method, flags, culture}
    End Function
    <DataTestMethod> <DynamicData(NameOf(Cases), DynamicDataSourceType.Method)>
    Public Sub EverySupplementCombinationUsesOneAdmissionAndExactTypedTransport(method As String, flags As Integer, culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim options As SpreadsheetAnalysisOptions
            Dim homogeneity = CType(flags And 15, HomogeneityMethods), descriptive = (flags And 16) <> 0, box = (flags And 32) <> 0
            If method = "anova.oneway" Then
                options = New OneWayAnovaAnalysisOptions With {.Homogeneity = homogeneity, .IncludeDescriptive = descriptive, .IncludeBoxPlot = box}
            Else
                options = New KruskalWallisAnalysisOptions With {.Homogeneity = homogeneity, .IncludeDescriptive = descriptive, .IncludeBoxPlot = box}
            End If
            Dim wideInput = Wide(), grouped = SourcedGroupedNumericData.FromLegacyRange(wideInput)
            Dim left = SharedAnalysisApplicationService.Run(method, wideInput, options)
            Dim right = SharedAnalysisApplicationService.Run(method, grouped, options)
            Dim basic = SharedAnalysisApplicationService.Run(method, New GroupedNumericData(grouped.GroupNames, grouped.Groups))
            Dim detail = TryCast(left.Detail, OneWayAnovaApplicationResult), kw = TryCast(left.Detail, KruskalWallisApplicationResult)
            Dim supplemental = If(detail IsNot Nothing, detail.Supplements, kw.Supplements)
            Assert.AreEqual(basic.Tables.Count + If(homogeneity <> HomogeneityMethods.None, 1, 0) + If(descriptive, 1, 0) + If(box, 1, 0), left.Tables.Count)
            Assert.AreEqual(If(homogeneity <> HomogeneityMethods.None, 1, 0) + If(descriptive, 1, 0) + If(box, 1, 0), supplemental.Tables.Count)
            Assert.AreEqual(9, supplemental.Input.Sources.Count)
            CollectionAssert.AreEqual(New Integer() {102, 104, 108, 102, 104, 108, 102, 104, 108}, supplemental.Input.Sources.Select(Function(s) s.WorksheetRow).ToArray())
            CollectionAssert.AreEqual(New Integer() {0, 1, 2, 0, 1, 2, 0, 1, 2}, supplemental.Input.Sources.Select(Function(s) s.ObservationIndex).ToArray())
            CollectionAssert.AreEqual(grouped.GroupNames, supplemental.Input.Names)
            For Each key In basic.Metrics.Keys
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(basic.Metrics(key)), BitConverter.DoubleToInt64Bits(left.Metrics(key)), key)
            Next
            Dim primaryDocument = New OutputDocument(left.Tables.Take(basic.Tables.Count).Select(Function(t, i) New OutputTableArtifact("table-" & i, t)))
            Assert.AreEqual(PortableOutputCodec.WriteDocument(OutputDocument.FromResult(basic)), PortableOutputCodec.WriteDocument(primaryDocument))
            Dim document = OutputDocument.FromResult(left), exact = PortableOutputCodec.WriteDocument(document)
            Assert.AreEqual(exact, PortableOutputCodec.WriteDocument(OutputDocument.FromResult(right)))
            Dim replay = PortableOutputCodec.ReadDocument(exact)
            Assert.AreEqual(exact, PortableOutputCodec.WriteDocument(replay))
            Assert.AreEqual(If(box, 1, 0), document.Artifacts.OfType(Of OutputPlotArtifact)().Count())
            If box Then
                Dim original = supplemental.BoxPlot, decoded = replay.Artifacts.OfType(Of OutputPlotArtifact)().Single().Data
                Assert.IsTrue(decoded.Available) : Assert.AreEqual("box", decoded.Kind)
                Assert.AreEqual(9, decoded.Sources.Count)
                Assert.AreEqual(108, decoded.Sources(2).WorksheetRow)
                Assert.AreEqual(2, decoded.Sources(2).ObservationIndex)
                Assert.AreEqual(PortableOutputCodec.WriteBox(original), PortableOutputCodec.WriteBox(decoded.BoxPlot))
                Assert.AreEqual(2.0, original.Groups(0).Aggregate.Median)
                CollectionAssert.AreEqual(New Double() {1, 2, 3}, original.Groups(0).Aggregate.RawValues)
                Assert.IsTrue(document.Artifacts.OfType(Of OutputPlotArtifact)().Single().Description.Contains("not mean confidence intervals"))
            End If
            Dim first = supplemental.Input.Groups
            first(0)(0) = -999
            Assert.AreEqual(1.0, supplemental.Input.Groups(0)(0))
            Assert.AreEqual(102, AnalysisHandlerRegistry.All.Count)
        Assert.AreEqual(4, AnalysisHandlerRegistry.All.Where(Function(h) h.AnalysisId = AnalysisIds.OneWayAnova OrElse h.AnalysisId = AnalysisIds.KruskalWallis).Count())
        Assert.AreEqual(2, AnalysisHandlerRegistry.All.Where(Function(h) h.AnalysisId = AnalysisIds.DescriptiveStatistics).Count())
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub OldDefaultsAndAllFourComparisonBaselineKeepAcceptedLayout()
        Dim grouped As New GroupedNumericData({"A", "B", "C"}, Groups())
        Dim result = SharedAnalysisApplicationService.Run("anova.oneway", grouped,
            New OneWayAnovaAnalysisOptions With {.IncludeWelch = True, .IncludeFisherLsd = True, .IncludeBonferroni = True, .IncludeTukeyKramer = True, .IncludeGamesHowell = True})
        Dim detail = DirectCast(result.Detail, OneWayAnovaApplicationResult)
        Assert.AreEqual(13.0, detail.FStatistic)
        Assert.AreEqual(0.006591796875, detail.PValue, 2.0E-12 * 0.006591796875 + 2.0E-16)
        Assert.AreEqual(78.0 / 7.0, detail.WelchFStatistic, 4.0E-12 * (1 + 78.0 / 7.0))
        Assert.AreEqual(4.0, detail.WelchDenominatorDf)
        Assert.AreEqual(5, result.Tables.Count)
        Assert.AreEqual(0, detail.Supplements.Tables.Count)
        Assert.IsFalse(detail.Supplements.HasSupplementarySelections)
        Assert.AreEqual(4, detail.Supplements.PlotArtifacts.Count)
        Assert.AreEqual(0, OutputDocument.FromResult(result).Artifacts.OfType(Of OutputPlotArtifact)().Count())
        Dim doc = OutputDocument.FromResult(result)
        Dim semantic = OutputSemanticPlanner.Create(doc, Nothing, 0.05, "")
        Dim layout = OutputLayoutPlanner.Create(doc, New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.CurrentWorksheet, .StartRow = 6, .StartColumn = 3}, semanticPlan:=semantic)
        Dim prepared = OfficeOutputPlanAdapter.Prepare(doc, semantic, layout)
        Assert.AreEqual(6, prepared.UsedBounds.StartRow) : Assert.AreEqual(34, prepared.UsedBounds.EndRow)
        Assert.AreEqual(3, prepared.UsedBounds.StartColumn) : Assert.AreEqual(11, prepared.UsedBounds.EndColumn)
        Assert.AreEqual(29, prepared.Tables(4).Bounds.StartRow) : Assert.AreEqual(34, prepared.Tables(4).Bounds.EndRow)
        Assert.AreEqual(8, prepared.Tables(4).Bounds.EndColumn) : Assert.AreEqual(6, result.Tables(4).RowCount)
        Assert.AreEqual(2, result.Tables(4).FooterRows)
        Dim supplemented = SharedAnalysisApplicationService.Run("anova.oneway", grouped,
            New OneWayAnovaAnalysisOptions With {.IncludeWelch = True, .IncludeFisherLsd = True, .IncludeBonferroni = True, .IncludeTukeyKramer = True, .IncludeGamesHowell = True, .IncludeBoxPlot = True})
        For index = 0 To 4
            GamesHowellWorkflowTests.AssertTableBits(result.Tables(index), supplemented.Tables(index))
        Next
        Dim plots = OutputDocument.FromResult(supplemented).Artifacts.OfType(Of OutputPlotArtifact)().ToArray()
        Assert.AreEqual(5, plots.Length)
        For Each plot In plots.Where(Function(p) p.Data.Kind = "comparison")
            Dim payload = plot.Data.ComparisonData, geometry = plot.Data.ScatterGeometry
            Assert.AreEqual(3, payload.Estimates.Length) : Assert.AreEqual(7, geometry.Series.Count)
            Assert.IsTrue(geometry.Available)
            Assert.AreEqual("Difference of means (first group minus second)", geometry.XAxisTitle)
            For i = 0 To 2
                CollectionAssert.AreEqual(New Double() {payload.LowerLimits(i), payload.UpperLimits(i)}, geometry.Series(1 + 2 * i).XValues)
            Next
        Next
        Dim encoded = PortableOutputCodec.WriteDocument(OutputDocument.FromResult(supplemented))
        Assert.AreEqual(encoded, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(encoded)))
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub OptionalControlFamiliesUseSameResidualAndRejectStaleControl(lowest As Boolean)
        Dim groups = {New Double() {1, 2, 3}, New Double() {2, 4, 6}}
        Dim input As New AssumptionReportInput(groups, {"Kontrola", "Liečba"})
        Dim control = DunnettControlSelection.Choices(input)(1)
        Dim request As New OneWayAnovaAnalysisOptions With {.Dunnett = New DunnettOptions(control, True),
            .HsuMcb = New HsuMcbOptions(If(lowest, BestDirection.LowestMean, BestDirection.HighestMean), True), .CochranC = New CochranCOptions(True), .IncludeBoxPlot = True}
        Dim result = OneWayAnovaApplicationService.Run(New GroupedNumericData(input.Names, input.Groups), request)
        Assert.IsTrue(result.Supplements.Dunnett.Result.Available)
        Assert.IsTrue(result.Supplements.HsuMcb.Result.Available)
        Assert.IsTrue(result.Supplements.CochranC.Result.Available)
        Assert.AreEqual("admitted:1", result.Supplements.Dunnett.Result.Control.Id)
        Assert.AreEqual(result.Supplements.Dunnett.Result.MeanSquareError, result.Supplements.HsuMcb.Result.MeanSquareError)
        Assert.AreEqual(result.Supplements.Dunnett.Result.MeanSquareError, result.Supplements.CochranC.Result.PooledVariance)
        Dim doc = OutputDocument.FromResult(SharedAnalysisApplicationService.Run("anova.oneway", New GroupedNumericData(input.Names, input.Groups), request))
        Assert.AreEqual(4, doc.Artifacts.OfType(Of OutputPlotArtifact)().Count())
        Dim encoded = PortableOutputCodec.WriteDocument(doc)
        Assert.AreEqual(encoded, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(encoded)))
        groups(0)(0) = 0
        Assert.ThrowsException(Of ArgumentException)(Function() OneWayAnovaApplicationService.Run(New GroupedNumericData(input.Names, groups), request))
    End Sub

    <TestMethod>
    Public Sub UnequalReplicationAndGamesHowellUnavailableDoNotDiscardIndependentOutputs()
        Dim unequal As New GroupedNumericData({"A", "B", "C"}, {New Double() {1, 2, 3}, New Double() {2, 3, 4, 5}, New Double() {5, 6, 7}})
        Dim request As New OneWayAnovaAnalysisOptions With {.CochranC = New CochranCOptions(True), .IncludeDescriptive = True, .IncludeBoxPlot = True}
        Dim result = OneWayAnovaApplicationService.Run(unequal, request)
        Assert.IsFalse(result.Supplements.CochranC.Result.Available)
        Assert.IsNotNull(result.Supplements.BoxPlot)
        CollectionAssert.AreEqual(New Integer() {3, 4, 3}, result.GroupCounts)
        Dim degenerate As New GroupedNumericData({"A", "B", "C"}, {New Double() {1, 1, 1}, New Double() {2, 2, 2}, New Double() {0, 2, 4}})
        Dim isolated = OneWayAnovaApplicationService.Run(degenerate, New OneWayAnovaAnalysisOptions With {.IncludeGamesHowell = True, .IncludeFisherLsd = True, .IncludeDescriptive = True, .IncludeBoxPlot = True})
        Assert.IsNull(isolated.GamesHowellPlotData) : Assert.IsNotNull(isolated.FisherLsdPlotData)
        Assert.IsNotNull(isolated.Supplements.BoxPlot)
        Assert.IsTrue(isolated.Tables.SelectMany(Function(t) t.Values.Cast(Of Object)()).OfType(Of String)().Any(Function(s) s.Contains("Unavailable")))
    End Sub

    <TestMethod>
    Public Sub BoxOutliersPermutationAndExtremeSourceRowsRemainFullData()
        Dim groups = {New Double() {100, 1, 2, 3, 4, 5, 6, 7}, New Double() {-100, 8, 9, 10, 11, 12, 13, 14}}
        Dim sources As New List(Of UnivariateObservationSource)
        For g = 0 To 1
            For i = 0 To 7
                sources.Add(New UnivariateObservationSource(g, i, i + 1, g + 1, 1000000 + i * 2, g + 1, "book", "sheet", "原始", ""))
            Next
        Next
        Dim result = OneWayAnovaApplicationService.Run(New SourcedGroupedNumericData({"同", "同"}, groups, sources), New OneWayAnovaAnalysisOptions With {.IncludeBoxPlot = True})
        Dim box = result.Supplements.BoxPlot
        CollectionAssert.AreEqual(New Double() {100}, box.Groups(0).Aggregate.LargeOutliers)
        CollectionAssert.AreEqual(New Double() {-100}, box.Groups(1).Aggregate.SmallOutliers)
        CollectionAssert.AreEqual(New Integer() {1, 2, 3, 4, 5, 6, 7, 0}, box.Groups(0).Aggregate.SortedToInput)
        CollectionAssert.AreEqual(groups(0), box.Groups(0).Aggregate.RawValues)
        Assert.AreEqual(7.0, box.Groups(0).Aggregate.UQuartile + box.Groups(0).UpperWhiskerLength)
        Assert.AreEqual(8.0, box.Groups(1).Aggregate.LQuartile - box.Groups(1).LowerWhiskerLength)
        Assert.AreEqual(1000014, result.Supplements.Input.Sources(7).WorksheetRow)
    End Sub

    <TestMethod>
    Public Sub InvalidHomogeneitySourcesAndNonfiniteRequestsFailWithoutPartialPreparedResult()
        Dim good = New GroupedNumericData({"A", "B", "C"}, Groups())
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() OneWayAnovaApplicationService.Run(good, New OneWayAnovaAnalysisOptions With {.Homogeneity = CType(16, HomogeneityMethods)}))
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() KruskalWallisApplicationService.Run(good, New KruskalWallisAnalysisOptions With {.Homogeneity = CType(16, HomogeneityMethods)}))
        Dim badSource As New UnivariateObservationSource(0, 5000, 1, 1, 101, 1, "", "", "", "")
        Assert.ThrowsException(Of ArgumentException)(Function() OneWayAnovaApplicationService.Run(New SourcedGroupedNumericData(good.GroupNames, good.Groups, {badSource}), New OneWayAnovaAnalysisOptions With {.IncludeBoxPlot = True}))
        Dim nonfinite = Groups() : nonfinite(0)(0) = Double.PositiveInfinity
        Assert.ThrowsException(Of ArgumentException)(Function() KruskalWallisApplicationService.Run(New GroupedNumericData(good.GroupNames, nonfinite), New KruskalWallisAnalysisOptions With {.IncludeBoxPlot = True}))
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub LongFormatHeaderChoicesRetainUnequalGroupsAndFirstOccurrenceOrder(header As Boolean)
        Dim data As New SpreadsheetRangeData With {.ColumnCount = 2, .StartRow = 401, .StartColumn = 2, .WorksheetName = "Zdroj", .WorkbookId = "book", .WorksheetId = "sheet"}
        If header Then data.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("Skupina"), SpreadsheetCellValue.TextCell("Hodnota")})
        For Each row In New Object()() {New Object() {"β", 3.0}, New Object() {"A", 4.0}, New Object() {"β", 1.0}, New Object() {"A", 2.0}, New Object() {"A", 6.0}}
            data.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell(CStr(row(0))), SpreadsheetCellValue.NumberCell(CDbl(row(1)))})
        Next
        data.RowCount = data.Rows.Count
        Dim parsed = GroupedNumericRangeParser.ParseWithDiagnostics(data, New SpreadsheetGroupedParseOptions With {.Orientation = SpreadsheetGroupedOrientation.LongFormat, .Header = If(header, SpreadsheetHeaderMode.Required, SpreadsheetHeaderMode.None)})
        Assert.IsTrue(parsed.Success)
        CollectionAssert.AreEqual(New String() {"β", "A"}, parsed.Data.GroupNames)
        CollectionAssert.AreEqual(New Integer() {2, 3}, parsed.Data.GroupCounts)
        Dim result = OneWayAnovaApplicationService.Run(parsed.Data, New OneWayAnovaAnalysisOptions With {.IncludeDescriptive = True, .IncludeBoxPlot = True})
        Assert.AreEqual(5, result.Supplements.Input.Sources.Count)
        CollectionAssert.AreEqual(New Double() {3, 1}, result.Supplements.BoxPlot.Groups(0).Aggregate.RawValues)
        CollectionAssert.AreEqual(New Double() {4, 2, 6}, result.Supplements.BoxPlot.Groups(1).Aggregate.RawValues)
        Assert.AreEqual(401 + If(header, 1, 0), result.Supplements.Input.Sources(0).WorksheetRow)
        Assert.AreEqual(0, result.Supplements.Input.Sources(0).ObservationIndex)
        Assert.AreEqual(PortableOutputCodec.WriteBox(result.Supplements.BoxPlot), PortableOutputCodec.WriteBox(PortableOutputCodec.ReadBox(PortableOutputCodec.WriteBox(result.Supplements.BoxPlot))))
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub KruskalTiesDunnDirectionAndAllEqualUndefinedArePreserved(allEqual As Boolean)
        Dim groups = If(allEqual, New Double()() {New Double() {1, 1, 1}, New Double() {1, 1, 1}, New Double() {1, 1, 1}},
            New Double()() {New Double() {1, 2, 2}, New Double() {2, 3, 4}, New Double() {4, 4, 5}})
        Dim result = KruskalWallisApplicationService.Run(New GroupedNumericData({"A", "B", "C"}, groups),
            New KruskalWallisAnalysisOptions With {.IncludeDescriptive = True, .IncludeBoxPlot = True, .Homogeneity = HomogeneityMethods.All})
        Assert.AreEqual(2, result.PrimaryTables.Count)
        Assert.AreEqual(4, result.PrimaryTables(1).ColumnCount) 'Existing Dunn has adjusted p only; no fabricated raw p/CI/chart.
        Assert.AreEqual(4, result.PrimaryTables(1).RowCount)
        CollectionAssert.AreEqual(New String() {"A vs B", "A vs C", "B vs C"}, Enumerable.Range(1, 3).Select(Function(i) CStr(result.PrimaryTables(1).Values(i, 0))).ToArray())
        If allEqual Then
            Assert.AreEqual(0.0, result.HStatistic)
            Assert.IsTrue(Double.IsNaN(result.TieCorrectedHStatistic))
            Assert.IsTrue(Double.IsNaN(result.TieCorrectedPValue))
            Assert.IsTrue(Double.IsNaN(CDbl(result.PrimaryTables(1).Values(1, 3))))
        Else
            'Hand midranks (1,3,3),(3,5,7),(7,7,9); correction 1-48/720=14/15.
            Assert.AreEqual(5.68888888888889, result.HStatistic, 1.0E-12)
            Assert.AreEqual(6.095238095238097, result.TieCorrectedHStatistic, 1.0E-12)
            Assert.AreEqual(0.047471818078844354, result.TieCorrectedPValue, 1.0E-12)
            Assert.AreEqual(-8.0 / 3.0, CDbl(result.PrimaryTables(1).Values(1, 1)), 1.0E-12)
            Assert.AreEqual(-16.0 / 3.0, CDbl(result.PrimaryTables(1).Values(2, 1)), 1.0E-12)
            Assert.AreEqual((8.0 / 3.0) / Math.Sqrt(14.0 / 3.0), CDbl(result.PrimaryTables(1).Values(1, 2)), 1.0E-12)
        End If
        Assert.AreEqual(1, result.Supplements.PlotArtifacts.Count)
        Assert.AreEqual("box", result.Supplements.PlotArtifacts(0).Data.Kind)
        Assert.IsNotNull(result.Supplements.BoxPlot)
    End Sub

    <DataTestMethod> <DataRow(20)> <DataRow(32)> <DataRow(33)>
    Public Sub LargeCompletedComparisonFamiliesRetainEveryPairAndHonestGeometryAvailability(groupCount As Integer)
        'Display-only replay, not an additional scientific fit/reference campaign.
        Dim count = groupCount * (groupCount - 1) \ 2
        Dim data As New MultipleComparisonPlotData With {.ProcedureName = "Games-Howell", .Alpha = 0.05,
            .Labels = Enumerable.Range(0, count).Select(Function(i) "Žltý comparison " & i.ToString(CultureInfo.InvariantCulture)).ToArray(),
            .Estimates = Enumerable.Repeat(0.0, count).ToArray(), .LowerLimits = Enumerable.Repeat(-0.5, count).ToArray(), .UpperLimits = Enumerable.Repeat(0.5, count).ToArray()}
        Dim prepared = OutputPlotData.FromComparison(data)
        Assert.AreEqual(groupCount <= 32, prepared.Available)
        Assert.AreEqual(count, prepared.ComparisonData.Estimates.Length)
        CollectionAssert.AreEqual(data.Labels, prepared.ComparisonData.Labels)
        If prepared.Available Then
            Assert.AreEqual(1 + 2 * count, prepared.ScatterGeometry.Series.Count)
            Assert.AreEqual(CDbl(count), prepared.ScatterGeometry.Series(1).YValues(0)) 'Accepted ordinate direction retains first comparison at the top.
        Else
            Assert.AreEqual(0, prepared.ScatterGeometry.Series.Count)
            Assert.IsTrue(prepared.Diagnostic.Contains("series budget"))
        End If
        Dim doc As New OutputDocument({New OutputPlotArtifact("all-pairs", "completed-family", "Comparison plot data", prepared, "Comparison data", "Every stored pair, without pagination or truncation.")})
        Dim json = PortableOutputCodec.WriteDocument(doc)
        StringAssert.Contains(json, """version"":2")
        Assert.AreEqual(json, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(json)))
        Dim legacyVersion = json.Replace("""version"":2", """version"":1")
        Assert.ThrowsException(Of FormatException)(Function() PortableOutputCodec.ReadDocument(legacyVersion))
    End Sub

    <TestMethod>
    Public Sub PortableUndefinedCellsUseExplicitVersionTwoWithoutChangingVersionOneRefusal()
        Dim model As New ResultTableOutputModel(New Object(,) {{Double.NaN, Double.PositiveInfinity, Double.NegativeInfinity, Nothing, "=synthetic text"}}, 0, 0, 0, New Integer() {})
        Dim doc = OutputDocument.FromModel(model), semantic = OutputSemanticPlanner.Create(doc, Nothing, 0.05, "")
        Dim layout = OutputLayoutPlanner.Create(doc, New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.CurrentWorksheet, .StartRow = 6, .StartColumn = 3}, semanticPlan:=semantic)
        Assert.ThrowsException(Of ArgumentException)(Function() OfficeOutputPlanAdapter.Prepare(doc, semantic, layout))
        Dim prepared = OfficeOutputPlanAdapter.PrepareWithPortableErrors(doc, semantic, layout)
        Assert.AreEqual(2, prepared.SchemaVersion)
        Dim errors = prepared.Tables(0).Cells.Take(3).ToArray()
        For Each cell In errors
            Assert.AreEqual("portable-error", cell.Value.Kind)
            Assert.IsFalse(cell.Value.NumberValue.HasValue)
            StringAssert.Contains(cell.Value.TextValue, """kind"":9")
            StringAssert.Contains(cell.Value.TextValue, """display"":")
        Next
        StringAssert.Contains(errors(0).Value.TextValue, "number.nan")
        StringAssert.Contains(errors(1).Value.TextValue, "number.positive-infinity")
        StringAssert.Contains(errors(2).Value.TextValue, "number.negative-infinity")
        Assert.AreEqual("blank", prepared.Tables(0).Cells(3).Value.Kind)
        Assert.AreEqual("text", prepared.Tables(0).Cells(4).Value.Kind)
        Assert.AreEqual("=synthetic text", prepared.Tables(0).Cells(4).Value.TextValue)
        Dim native = OutputCell.SpreadsheetError("#NUM!", 2036, "synthetic metadata")
        Assert.ThrowsException(Of ArgumentException)(Function() OfficeOutputValue.FromCell(native))
        Dim transported = OfficeOutputValue.FromCell(native, True)
        Assert.AreEqual("portable-error", transported.Kind)
        StringAssert.Contains(transported.TextValue, """nativeCode"":2036")
        StringAssert.Contains(transported.TextValue, """original"":""#NUM!""")
        Dim finite As New ResultTableOutputModel(New Object(,) {{1.0, Nothing}}, 0, 0, 0, New Integer() {})
        Dim finiteDoc = OutputDocument.FromModel(finite), finiteSemantic = OutputSemanticPlanner.Create(finiteDoc, Nothing, 0.05, "")
        Dim finiteLayout = OutputLayoutPlanner.Create(finiteDoc, New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.CurrentWorksheet}, semanticPlan:=finiteSemantic)
        Dim oldPlan = OfficeOutputPlanAdapter.Prepare(finiteDoc, finiteSemantic, finiteLayout), newPlan = OfficeOutputPlanAdapter.PrepareWithPortableErrors(finiteDoc, finiteSemantic, finiteLayout)
        Assert.AreEqual(1, oldPlan.SchemaVersion) : Assert.AreEqual(1, newPlan.SchemaVersion)
        Assert.AreEqual(oldPlan.Tables(0).Cells(0).Value.NumberValue, newPlan.Tables(0).Cells(0).Value.NumberValue)
        Assert.AreEqual(oldPlan.Tables(0).Cells(1).Value.Kind, newPlan.Tables(0).Cells(1).Value.Kind)
    End Sub

    <DataTestMethod> <DataRow(20)> <DataRow(32)>
    Public Sub ActualAcceptedGamesHowellFamiliesKeepFullInferenceWithSelectedSupplements(groupCount As Integer)
        Dim groups = GamesHowellCaseData.Create("distinct", groupCount), names = GamesHowellCaseData.Names(groupCount)
        Dim result = OneWayAnovaApplicationService.Run(New GroupedNumericData(names, groups),
            New OneWayAnovaAnalysisOptions With {.IncludeGamesHowell = True, .IncludeDescriptive = True, .IncludeBoxPlot = True})
        Dim count = groupCount * (groupCount - 1) \ 2, data = result.GamesHowellPlotData
        Assert.IsNotNull(data) : Assert.AreEqual(count, data.Estimates.Length)
        Assert.AreEqual(2, result.PrimaryTables.Count)
        Assert.AreEqual(count + 3, result.PrimaryTables(1).RowCount)
        Assert.AreEqual(2, result.PrimaryTables(1).FooterRows)
        Assert.IsTrue(result.PrimaryTables(1).Values.Cast(Of Object)().OfType(Of String)().Any(Function(s) s.Contains("Bounded Games-Howell numerical route")))
        Dim plot = result.Supplements.PlotArtifacts.Single(Function(p) p.Data.Kind = "comparison").Data
        Assert.AreEqual(count, plot.ComparisonData.Estimates.Length)
        Assert.AreEqual(1 + 2 * count, plot.ScatterGeometry.Series.Count)
        CollectionAssert.AreEqual(data.Labels, plot.ComparisonData.Labels)
        CollectionAssert.AreEqual(data.Estimates, plot.ComparisonData.Estimates)
        CollectionAssert.AreEqual(data.LowerLimits, plot.ComparisonData.LowerLimits)
        CollectionAssert.AreEqual(data.UpperLimits, plot.ComparisonData.UpperLimits)
        Assert.AreEqual(groupCount, result.Supplements.BoxPlot.Groups.Length)
        Assert.AreEqual(4, result.Tables.Count)
        Dim generic = New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.OneWayAnova, result.Tables, New Dictionary(Of String, Double), result)
        Dim json = PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(generic.Document))
        Assert.AreEqual(json, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(json)))
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub FiniteExtremeBoxesRetainAllBitsWhenGeometryIsUnavailable(subnormal As Boolean)
        Dim tiny = Double.Epsilon
        Dim groups = If(subnormal, New Double()() {New Double() {tiny, tiny, tiny}, New Double() {2 * tiny, 2 * tiny, 2 * tiny}},
            New Double()() {New Double() {-1.0E308, 0, 1.0E308}, New Double() {-1.0E308, 1.0E308, 1.0E308}})
        Dim input As New GroupedNumericData({"A", "B"}, groups)
        Dim before = KruskalWallisApplicationService.Run(input)
        Dim result = KruskalWallisApplicationService.Run(input, New KruskalWallisAnalysisOptions With {.IncludeBoxPlot = True})
        For i = 0 To before.Tables.Count - 1
            GamesHowellWorkflowTests.AssertTableBits(before.Tables(i), result.PrimaryTables(i))
        Next
        Assert.AreEqual(before.Tables.Count + 1, result.Tables.Count)
        Dim plot = result.Supplements.PlotArtifacts.Single().Data
        Assert.IsFalse(plot.Available)
        Assert.IsTrue(plot.Diagnostic.Contains("complete stored statistics"))
        Dim box = plot.BoxPlot
        For g = 0 To 1
            CollectionAssert.AreEqual(groups(g).Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray(), box.Groups(g).Aggregate.RawValues.Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray())
        Next
        Dim generic = New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.KruskalWallis, result.Tables, New Dictionary(Of String, Double), result)
        Dim json = PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(generic.Document))
        Assert.AreEqual(json, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(json)))
    End Sub

    <TestMethod>
    Public Sub OrdinaryKruskalDunnMatchesFrozenIndependentMidrankArithmetic()
        'Frozen before comparison in ORDINARY_KW_DUNN_REFERENCE.json: scipy normal
        'survival and hand midranks, absolute budget 1e-12, no CI/raw-p fields invented.
        Dim result = KruskalWallisApplicationService.Run(New GroupedNumericData({"A", "B", "C"}, Groups()),
            New KruskalWallisAnalysisOptions With {.IncludeDescriptive = True, .IncludeBoxPlot = True})
        Assert.AreEqual(268.0 / 45.0, result.HStatistic, 1.0E-12)
        Assert.AreEqual(1072.0 / 177.0, result.TieCorrectedHStatistic, 1.0E-12)
        Assert.AreEqual(0.048400332881288914, result.TieCorrectedPValue, 1.0E-12)
        Dim diffs = {-5.0 / 3.0, -16.0 / 3.0, -11.0 / 3.0}
        Dim z = {0.7516460280028289, 2.405267289609052, 1.6536212616062234}
        Dim adjusted = {1.0, 0.04848192265233171, 0.29461346978589764}
        Dim table = result.PrimaryTables(1)
        Assert.AreEqual(4, table.ColumnCount) : Assert.AreEqual(4, table.RowCount)
        CollectionAssert.AreEqual(New String() {"A vs B", "A vs C", "B vs C"}, Enumerable.Range(1, 3).Select(Function(i) CStr(table.Values(i, 0))).ToArray())
        For i = 0 To 2
            Assert.AreEqual(diffs(i), CDbl(table.Values(i + 1, 1)), 1.0E-12)
            Assert.AreEqual(z(i), CDbl(table.Values(i + 1, 2)), 1.0E-12)
            Assert.AreEqual(adjusted(i), CDbl(table.Values(i + 1, 3)), 1.0E-12)
        Next
    End Sub

    <DataTestMethod> <DataRow("anova.oneway")> <DataRow("nonparametric.kruskal-wallis")>
    Public Sub SupplementaryWarningsKeepOrderedUndefinedIssuesAndAlphaDefaulting(method As String)
        Dim options As SpreadsheetAnalysisOptions = If(method = "anova.oneway",
            DirectCast(New OneWayAnovaAnalysisOptions With {.Alpha = Double.NaN, .IncludeDescriptive = True}, SpreadsheetAnalysisOptions),
            New KruskalWallisAnalysisOptions With {.Alpha = Double.NaN, .IncludeDescriptive = True})
        Dim result = SharedAnalysisApplicationService.Run(method, New GroupedNumericData({"A", "B", "C"}, Groups()), options)
        Dim anova = TryCast(result.Detail, OneWayAnovaApplicationResult), kw = TryCast(result.Detail, KruskalWallisApplicationResult)
        Dim report = If(anova IsNot Nothing, anova.Supplements.Report, kw.Supplements.Report)
        Dim expected = report.Validation.Issues.Where(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Warning).ToArray()
        Assert.IsTrue(expected.Length > 0)
        Assert.AreEqual(expected.Length + 1, result.Document.Warnings.Count)
        For i = 0 To expected.Length - 1
            Assert.AreEqual(expected(i).Code, result.Document.Warnings(i).Code)
            Assert.AreEqual(expected(i).Message, result.Document.Warnings(i).Message)
            Assert.AreEqual("supplements.report." & expected(i).FieldPath, result.Document.Warnings(i).FieldPath)
        Next
        Assert.AreEqual(AnalysisWarningCodes.AlphaDefaulted, result.Document.Warnings.Last().Code)
        Assert.AreEqual(result.Document.Warnings.Count, OutputDocument.FromResult(result).Artifacts.OfType(Of OutputDiagnosticArtifact)().Count())
        Assert.AreEqual(102, AnalysisHandlerRegistry.All.Count)
        Assert.AreEqual(4, AnalysisHandlerRegistry.All.Where(Function(h) h.AnalysisId = AnalysisIds.OneWayAnova OrElse h.AnalysisId = AnalysisIds.KruskalWallis).Count())
        Assert.AreEqual(2, AnalysisHandlerRegistry.All.Where(Function(h) h.AnalysisId = AnalysisIds.DescriptiveStatistics).Count())
    End Sub

    Private NotInheritable Class MutatingWarningOptions
        Inherits OneWayAnovaAnalysisOptions
        Public Property Calls As List(Of Double)
        Public Property MutateOriginal As Action
        Public Overrides Function GetWarnings() As IEnumerable(Of AnalysisWarning)
            Calls.Add(Alpha)
            Dim captured = Alpha
            Alpha = 0.7 : IncludeFisherLsd = False : IncludeDescriptive = True
            MutateOriginal.Invoke()
            Return {New AnalysisWarning("synthetic.warning", captured.ToString("R", CultureInfo.InvariantCulture), "options.alpha")}
        End Function
    End Class

    <TestMethod>
    Public Sub HandlerCapturesOptionsAndSubtypeWarningPolicyBeforeExecutionExactlyOnce()
        Dim calls As New List(Of Double)
        Dim options As New MutatingWarningOptions With {.Alpha = 0.03, .IncludeFisherLsd = True, .Calls = calls}
        options.MutateOriginal = Sub()
                                     options.Alpha = 0.91
                                     options.IncludeFisherLsd = False
                                     options.IncludeBoxPlot = True
                                 End Sub
        Dim result = SharedAnalysisApplicationService.Run("anova.oneway", New GroupedNumericData({"A", "B", "C"}, Groups()), options)
        Dim detail = DirectCast(result.Detail, OneWayAnovaApplicationResult)
        Assert.AreEqual(1, calls.Count) : Assert.AreEqual(0.03, calls(0))
        Assert.AreEqual(0.91, options.Alpha)
        Assert.IsNotNull(detail.FisherLsdPlotData)
        Assert.AreEqual(0.03, detail.FisherLsdPlotData.Alpha)
        Assert.AreEqual(2, result.Tables.Count)
        Assert.AreEqual(0, detail.Supplements.Tables.Count)
        Assert.IsNull(detail.Supplements.BoxPlot)
        Assert.AreEqual(1, result.Document.Warnings.Count)
        Assert.AreEqual("synthetic.warning", result.Document.Warnings(0).Code)
        Assert.AreEqual("0.03", result.Document.Warnings(0).Message)
        Assert.AreEqual(102, AnalysisHandlerRegistry.All.Count)
        Assert.AreEqual(4, AnalysisHandlerRegistry.All.Where(Function(h) h.AnalysisId = AnalysisIds.OneWayAnova OrElse h.AnalysisId = AnalysisIds.KruskalWallis).Count())
        Assert.AreEqual(2, AnalysisHandlerRegistry.All.Where(Function(h) h.AnalysisId = AnalysisIds.DescriptiveStatistics).Count())
    End Sub
End Class
