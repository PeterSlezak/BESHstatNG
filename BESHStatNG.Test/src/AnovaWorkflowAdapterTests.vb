Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class AnovaWorkflowAdapterTests
    Public Property TestContext As TestContext

    Friend Shared Function CatalystFixture(form As UibyID, Optional byId As Boolean = False,
                                            Optional unequal As Boolean = False) As MultiGroupsUnpairedData
        Dim labels = {"Control", "Catalyst 1", "Catalyst 2", "Catalyst 3"}
        Dim groups = {New Double() {50.7, 51.5, 49.2, 53.1, 52.7}, New Double() {54.1, 53.8, 53.1, 52.5, 54},
                      New Double() {52.7, 53.9, 57, 54.1, 52.5}, New Double() {51.2, 50.8, 49.7, 48, 47.2}}
        Dim reader As New DunnettInputFollowupTests.GridReader
        form.GroupedRangeReader = reader
        form.optByColumn.Checked = Not byId
        form.optByID.Checked = byId
        form.optWorksheet.Checked = True
        If byId Then
            reader.Put(1, 2, "Group")
            reader.Put(1, 3, "Response")
            For g = 0 To groups.Length - 1
                For i = 0 To groups(g).Length - 1
                    Dim row = g * 5 + i + 2
                    reader.Put(row, 2, labels(g))
                    reader.Put(row, 3, groups(g)(i))
                Next
            Next
            form.RefEdit1.txtAddress.Text = "'Data'!B1:B21"
            form.RefEdit2.txtAddress.Text = "'Data'!C1:C21"
        Else
            For g = 0 To groups.Length - 1
                reader.Put(1, g + 2, labels(g))
                For i = 0 To groups(g).Length - 1
                    If unequal AndAlso g = 3 AndAlso i = 4 Then Continue For
                    reader.Put(i + 2, g + 2, groups(g)(i))
                Next
            Next
            form.RefEdit2.txtAddress.Text = "'Data'!B1:E6"
        End If
        Dim message As String = ""
        Dim data = form.getDataMultipleGroups(message)
        Assert.IsNotNull(data, message)
        CollectionAssert.AreEqual(labels, data.varNames)
        For g = 0 To groups.Length - 1
            CollectionAssert.AreEqual(groups(g).Take(If(unequal AndAlso g = 3, 4, 5)).ToArray(), data.X(g))
        Next
        Return data
    End Function

    Friend Shared Sub SelectCatalystOptions(form As UibyID, cochran As Boolean, supplements As Boolean)
        form.ckCochranC.Checked = cochran
        form.ckWelch.Checked = supplements
        form.ckDescriptiveStatistics.Checked = supplements
        For Each optionBox In {form.ckBoxPlot, form.ckFlignerKilleen, form.ckLevene, form.ckSquaredRanks,
                               form.ckBartlett, form.ckLSD, form.ckBonferroni, form.ckTukey, form.ckGamesHowell,
                               form.ckDunnett, form.ckHsuMcb}
            optionBox.Checked = False
        Next
    End Sub

    <DataTestMethod>
    <DataRow("reported-on", "en-US")>
    <DataRow("reported-on", "sk-SK")>
    <DataRow("reported-off", "en-US")>
    <DataRow("only", "en-US")>
    <DataRow("by-id", "sk-SK")>
    <DataRow("co-selected", "en-US")>
    <DataRow("unequal", "sk-SK")>
    <DataRow("kruskal-wallis", "en-US")>
    Public Sub CatalystWorksheetCompositionPreservesTablesAndCochranOwnership(scenario As String, culture As String)
        Dim original = Thread.CurrentThread.CurrentCulture
        Dim originalUi = Thread.CurrentThread.CurrentUICulture
        Try
            Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Thread.CurrentThread.CurrentUICulture = CultureInfo.GetCultureInfo(culture)
            Dim kw = scenario = "kruskal-wallis", cochran = Not kw AndAlso scenario <> "reported-off"
            Using form As New UibyID(If(kw, HelpTopic.KruskalWallisTest, HelpTopic.OneWayANOVA))
                Dim data = CatalystFixture(form, byId:=scenario = "by-id", unequal:=scenario = "unequal")
                SelectCatalystOptions(form, cochran, supplements:=scenario <> "only")
                If kw Then
                    form.ckBoxPlot_KruskalWallis.Checked = False
                    form.ckFlignerKilleen_KruskalWallis.Checked = False
                    form.ckLevene_KruskalWallis.Checked = False
                    form.ckSquaredRanks_KruskalWallis.Checked = False
                    form.ckBartlett_KruskalWallis.Checked = False
                End If
                Dim captured = WindowsAnovaWorkflowAdapter.CaptureDunnettInput(data)
                Assert.AreSame(WindowsUnivariateInputAdapter.GetOriginalSelection(data), captured)
                If scenario = "co-selected" Then
                    form.ckDunnett.Checked = True
                    form.DunnettChoiceAcquisition = Function(ByRef errorText As String) captured
                    form.DunnettChoiceFault = Sub(failure) Assert.Fail(failure.Message)
                    DunnettPreparationAdapterTests.ClickLoad(form)
                    form.cmbDunnettControl.SelectedIndex = 0
                    form.ckHsuMcb.Checked = True
                End If
                Dim options = form.CaptureGroupedAnalysisOptions(0.05)
                Dim workflow = WindowsAnovaWorkflowAdapter.AnalyzeCapturedGrouped(captured, options)
                Dim supplementary = WindowsAnovaWorkflowAdapter.PrepareSupplements(workflow).Tables
                Dim comparisonTables As New List(Of ResultTable)
                If workflow.Dunnett IsNot Nothing Then comparisonTables.AddRange(workflow.Dunnett.Tables.Select(Function(t) t.ToLegacyTable()))
                If workflow.HsuMcb IsNot Nothing Then comparisonTables.AddRange(workflow.HsuMcb.Tables.Select(Function(t) t.ToLegacyTable()))
                If scenario = "co-selected" Then
                    Assert.IsTrue(workflow.Dunnett.Result.Available, workflow.Dunnett.Result.Diagnostic)
                    Assert.IsTrue(workflow.HsuMcb.Result.Available, workflow.HsuMcb.Result.Diagnostic)
                    Assert.AreEqual(2, workflow.Dunnett.Tables.Count)
                    Assert.AreEqual(3, workflow.HsuMcb.Tables.Count)
                End If
                supplementary.InsertRange(0, comparisonTables)
                Dim document = UibyID.ComposeGroupedWorksheetDocument(workflow, supplementary)
                Dim payload = PortableOutputCodec.WriteDocument(document)
                Dim restored = PortableOutputCodec.ReadDocument(payload)
                Assert.AreEqual(payload, PortableOutputCodec.WriteDocument(restored))
                Dim tables = restored.Artifacts.OfType(Of OutputTableArtifact)().ToArray()
                Dim expected = workflow.LegacyAnalysis.Tables.Concat(comparisonTables.Select(Function(t) t.ToOutputModel())).ToList()
                If cochran Then expected.AddRange(workflow.CochranC.Tables.Select(Function(t) t.ToLegacyTable().ToOutputModel()))
                expected.AddRange(supplementary.Skip(comparisonTables.Count).Select(Function(t) t.ToOutputModel()))
                Assert.AreEqual(expected.Count, tables.Length)
                For i = 0 To tables.Length - 1
                    SameModel(expected(i), tables(i).Model)
                    Dim count = workflow.LegacyAnalysis.Tables.Count
                    Assert.AreEqual(If(i < count, $"table-{i}", $"supplementary-{i - count + 1}"), tables(i).Id)
                Next
                Dim plots = restored.Artifacts.OfType(Of OutputPlotArtifact)().Where(Function(artifact) artifact.Id = "plot-cochran").ToArray()
                Assert.AreEqual(If(cochran, 1, 0), plots.Length)
                If scenario = "reported-on" Then
                    Assert.AreEqual(4, tables.Length)
                    Assert.AreEqual(1, restored.Artifacts.OfType(Of OutputPlotArtifact)().Count())
                    Assert.AreEqual("Descriptive Statistics", CStr(tables.Last().Model.Values(0, 0)))
                End If
                If kw Then Return
                Dim primary = tables(0).Model
                Dim titleRows = primary.TitleRows
                Assert.AreEqual(options.Welch, primary.Values.Cast(Of Object)().Contains("Welch P-value"))
                If scenario <> "unequal" Then
                    Assert.AreEqual(16.0, CDbl(primary.Values(titleRows + primary.HeaderTopRows + 1, 2)))
                    Assert.AreEqual(2.30075, CDbl(primary.Values(titleRows + primary.HeaderTopRows + 1, 3)), 1.0E-12)
                End If
                If Not cochran Then Return
                Dim plot = plots.Single().Data.CochranPlot
                Dim summary = tables.Single(Function(t) CStr(t.Model.Values(0, 0)) = "Cochran C variance-outlier test")
                Dim groupTables = tables.Where(Function(t) CStr(t.Model.Values(0, 0)) = "Cochran group [identity]").ToArray()
                Assert.AreEqual("p (upper bound)", CStr(summary.Model.Values(10, 0)))
                Assert.AreEqual(10, summary.Model.PvalueCells.Single().BodyRow)
                Assert.AreEqual(2, summary.Model.PvalueCells.Single().BodyColumn)
                If scenario = "unequal" Then
                    Assert.IsFalse(plot.Available)
                    Assert.IsFalse(plot.Source.Available)
                    StringAssert.Contains(plot.Source.Diagnostic.ToLowerInvariant(), "replication")
                    Assert.AreEqual(0, plot.Source.Groups.Count)
                    Assert.AreEqual(0, groupTables.Length)
                    Return
                End If
                Dim groups = groupTables.Single()
                Assert.AreEqual(5, groups.Model.RowCount)
                Dim result = plot.Source
                Dim variances = {2.478, 0.465, 3.238, 3.022}
                Assert.IsTrue(plot.Available)
                For i = 0 To variances.Length - 1
                    Assert.AreEqual(variances(i), result.Groups(i).Variance, 1.0E-12)
                    Assert.AreEqual(variances(i), CDbl(groups.Model.Values(i + 1, 3)), 1.0E-12)
                    Assert.AreEqual(5, result.Groups(i).Count)
                    Assert.AreEqual(i = 2, result.Groups(i).IsObservedMaximum)
                    Assert.IsFalse(result.Groups(i).IsFlagged)
                Next
                Assert.AreEqual("Catalyst 2", result.Groups.Single(Function(g) g.IsObservedMaximum).Label)
                Assert.IsFalse(result.Reject)
                Assert.AreEqual(9.203, result.SumVariance, 1.0E-12)
                Assert.AreEqual(2.30075, result.PooledVariance, 1.0E-12)
                Assert.AreEqual(3238.0 / 9203.0, result.Statistic, 1.0E-12)
                Assert.AreEqual(0.9226845363387717, result.ProbabilityBound, 1.0E-12)
                Assert.AreEqual(0.6287244614833352, result.Critical, 1.0E-12)
                Assert.AreEqual(5.50515789473684, result.OverallVariance, 1.0E-12)
                Assert.AreEqual(5.78615121903113, result.CriticalVariance, 1.0E-12)
                For Each owner In {summary, groups}
                    Dim other = restored.Artifacts.Where(Function(artifact) artifact.Id <> owner.Id)
                    Assert.ThrowsException(Of ArgumentException)(Function() PortableOutputCodec.WriteDocument(New OutputDocument(other)))
                    Dim repeated = restored.Artifacts.Concat({New OutputTableArtifact("repeated-owner", owner.Model)})
                    Assert.ThrowsException(Of ArgumentException)(Function() PortableOutputCodec.WriteDocument(New OutputDocument(repeated)))
                Next
                TestContext.WriteLine(String.Join(", ", tables.Select(Function(t) t.Id & "=" & Convert.ToString(t.Model.Values(0, 0), CultureInfo.InvariantCulture))))
                TestContext.WriteLine(FormattableString.Invariant($"C={result.Statistic:R}; p bound={result.ProbabilityBound:R}; C critical={result.Critical:R}; sum={result.SumVariance:R}; pooled={result.PooledVariance:R}; overall={result.OverallVariance:R}; critical variance={result.CriticalVariance:R}"))
            End Using
        Finally
            Thread.CurrentThread.CurrentCulture = original
            Thread.CurrentThread.CurrentUICulture = originalUi
        End Try
    End Sub


    Private Shared Function Groups() As MultiGroupsUnpairedData
        Return New MultiGroupsUnpairedData With {.X = {New Double() {7, 1, 3, 4}, New Double() {9, 2, 6, 8, 3}, New Double() {11, 4, 5}}, .varNames = {"Z'eta", "0", "alpha"}}
    End Function
    Private Shared Function Copy(data As MultiGroupsUnpairedData) As MultiGroupsUnpairedData
        Return New MultiGroupsUnpairedData With {.X = data.X.Select(Function(g) DirectCast(g.Clone(), Double())).ToArray(), .varNames = DirectCast(data.varNames.Clone(), String())}
    End Function
    Private Shared Sub SameModel(expected As ResultTableOutputModel, actual As ResultTableOutputModel)
        CollectionAssert.AreEqual(expected.Values, actual.Values)
        Assert.AreEqual(expected.HeaderTopRows, actual.HeaderTopRows)
        Assert.AreEqual(expected.HeaderLeftColumns, actual.HeaderLeftColumns)
        Assert.AreEqual(expected.FooterRows, actual.FooterRows)
        Assert.AreEqual(expected.TitleRows, actual.TitleRows)
        CollectionAssert.AreEqual(expected.PvalueColumns, actual.PvalueColumns)
        CollectionAssert.AreEqual(expected.PvalueCells.Select(Function(c) c.BodyRow).ToArray(), actual.PvalueCells.Select(Function(c) c.BodyRow).ToArray())
        CollectionAssert.AreEqual(expected.PvalueCells.Select(Function(c) c.BodyColumn).ToArray(), actual.PvalueCells.Select(Function(c) c.BodyColumn).ToArray())
        For r = 0 To expected.RowCount - 1
            For c = 0 To expected.ColumnCount - 1
                If expected.Values(r, c) IsNot Nothing Then Assert.AreEqual(expected.Values(r, c).GetType(), actual.Values(r, c).GetType())
            Next
        Next
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(4)> <DataRow(8)> <DataRow(16)> <DataRow(31)>
    Public Sub ActualGroupedBridgeMatchesPreExtractionDispatcherAndDoesNotMutateOriginal(bits As Integer)
        Dim before = Groups(), after = Copy(before)
        Dim legacyOptions As New OneWayAnovaAnalysisOptions With {.IncludeWelch = (bits And 1) <> 0, .IncludeFisherLsd = (bits And 2) <> 0,
            .IncludeBonferroni = (bits And 4) <> 0, .IncludeTukeyKramer = (bits And 8) <> 0, .IncludeGamesHowell = (bits And 16) <> 0, .Alpha = 0.1}
        Dim expected = SharedAnalysisApplicationService.Run(New SpreadsheetAnalysisRequest(SpreadsheetAnalysisKind.OneWayAnova, ExcelDnaSharedApplicationAdapter.ToGroupedNumericData(before), legacyOptions))
        Dim result = WindowsAnovaWorkflowAdapter.AnalyzeGrouped(after, New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, 0.1,
            welch:=(bits And 1) <> 0, lsd:=(bits And 2) <> 0, bonferroni:=(bits And 4) <> 0, tukey:=(bits And 8) <> 0, gamesHowell:=(bits And 16) <> 0))
        Assert.AreEqual(expected.Tables.Count, result.LegacyAnalysis.Tables.Count)
        For t = 0 To expected.Tables.Count - 1
            SameModel(expected.Tables(t), result.LegacyAnalysis.Tables(t))
        Next
        For g = 0 To before.X.Length - 1
            CollectionAssert.AreEqual(before.X(g), after.X(g))
        Next
    End Sub

    Public Shared Function SupplementCases() As IEnumerable(Of Object())
        Return From kind In New SpreadsheetAnalysisKind() {SpreadsheetAnalysisKind.OneWayAnova, SpreadsheetAnalysisKind.KruskalWallis}
               From flags In Enumerable.Range(0, 8) Select New Object() {kind, flags}
    End Function
    <DataTestMethod> <DynamicData(NameOf(SupplementCases), DynamicDataSourceType.Method)>
    Public Sub RealSupplementBridgeMatchesFrozenHelpersAndBoxCalculations(kind As SpreadsheetAnalysisKind, flags As Integer)
        Dim before = Groups(), after = Copy(before)
        Dim options As New AnovaGroupedWorkflowOptions(kind, homogeneity:=If((flags And 1) <> 0, HomogeneityMethods.All, HomogeneityMethods.None), descriptive:=(flags And 2) <> 0, boxSummary:=(flags And 4) <> 0)
        Dim expected As New List(Of ResultTable)
        If kind = SpreadsheetAnalysisKind.OneWayAnova Then
            If (flags And 1) <> 0 Then expected.Add(LegacyAssumptionCharacterization.ComputeVarianceHomogeneity(before, True, True, True, True))
            If (flags And 2) <> 0 Then expected.Add(LegacyAssumptionCharacterization.ComputeDescriptiveStats(before))
        Else
            If (flags And 2) <> 0 Then expected.Add(LegacyAssumptionCharacterization.ComputeDescriptiveStats(before))
            If (flags And 1) <> 0 Then expected.Add(LegacyAssumptionCharacterization.ComputeVarianceHomogeneity(before, True, True, True, True))
        End If
        If (flags And 4) <> 0 Then
            Dim box = DirectCast(Activator.CreateInstance(GetType(graphics.BoxPlot), New Object() {before.X, before.varNames, Nothing, ""}), graphics.BoxPlot)
            box.Calculate() : box.CalcForPlotting() : expected.Add(box.wrapResults())
        End If
        Dim actual = WindowsAnovaWorkflowAdapter.PrepareSupplements(after, options)
        Assert.AreEqual(expected.Count, actual.Tables.Count)
        For t = 0 To expected.Count - 1
            SameModel(expected(t).ToOutputModel(), actual.Tables(t).ToOutputModel())
        Next
        Assert.AreEqual((flags And 4) <> 0, actual.Box IsNot Nothing)
        For g = 0 To before.X.Length - 1
            CollectionAssert.AreEqual(before.X(g), after.X(g))
        Next
    End Sub

    Public Shared Function RepeatedCases() As IEnumerable(Of Object())
        Return From bits In Enumerable.Range(0, 32) From culture In New String() {"", "sk-SK"} Select New Object() {bits, culture}
    End Function
    Private Shared Function RepeatedData() As MultiGroupsPairedData
        Return New MultiGroupsPairedData With {.X = New Double(,) {{1, 1.2, 1.1}, {0.9, 1.1, 1}, {1.1, 1.3, 1.25}, {1.05, 1.15, 1.2}, {0.95, 1.05, 1}, {1.2, 1.25, 1.3}}, .varNames = {"A", "B", "C"}}
    End Function
    <DataTestMethod> <DynamicData(NameOf(RepeatedCases), DynamicDataSourceType.Method)>
    Public Sub RealRepeatedBridgeMatchesFrozenSourceAllOptions(bits As Integer, culture As String)
        Dim saved = Thread.CurrentThread.CurrentCulture
        Try
            Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim before = RepeatedData(), after = RepeatedData()
            Dim expected = LegacyAnovaWorkflow.Repeated(before, 0.1, (bits And 1) <> 0, (bits And 2) <> 0, (bits And 4) <> 0, (bits And 8) <> 0, (bits And 16) <> 0)
            Dim options As New RepeatedAnovaWorkflowOptions(0.1, greenhouseGeisser:=(bits And 1) <> 0, huynhFeldt:=(bits And 2) <> 0,
                tukey:=(bits And 4) <> 0, mauchly:=(bits And 8) <> 0, descriptive:=(bits And 16) <> 0)
            Dim actual = WindowsAnovaWorkflowAdapter.Repeated(after, options)
            Assert.AreEqual(expected.Count, actual.Tables.Count)
            For t = 0 To expected.Count - 1
                SameModel(expected(t).ToOutputModel(), actual.Tables(t).ToOutputModel())
            Next
            CollectionAssert.AreEqual(before.X, after.X)
        Finally
            Thread.CurrentThread.CurrentCulture = saved
        End Try
    End Sub

    <DataTestMethod> <DataRow(False, "")> <DataRow(True, "")> <DataRow(False, "sk-SK")> <DataRow(True, "sk-SK")>
    Public Sub RepeatedBoxRemainsHostComputationAndNoChartIsRendered(desc As Boolean, culture As String)
        Dim saved = Thread.CurrentThread.CurrentCulture
        Try
            Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim before = RepeatedData(), after = RepeatedData()
            Dim expected = LegacyAnovaWorkflow.Repeated(before, 0.05, True, True, True, True, desc)
            Dim box = DirectCast(Activator.CreateInstance(GetType(graphics.BoxPlot), New Object() {before.X, before.varNames, Nothing, ""}), graphics.BoxPlot)
            box.Calculate() : box.CalcForPlotting() : expected.Add(box.wrapResults())
            Dim actual = WindowsAnovaWorkflowAdapter.Repeated(after, New RepeatedAnovaWorkflowOptions(0.05, True, True, True, True, desc, True))
            Assert.IsNotNull(actual.Box)
            For t = 0 To expected.Count - 1
                SameModel(expected(t).ToOutputModel(), actual.Tables(t).ToOutputModel())
            Next
        Finally
            Thread.CurrentThread.CurrentCulture = saved
        End Try
    End Sub

    Private Shared Function NestedData(Optional unbalanced As Boolean = False) As MultiGroupsPairedDataObj
        Dim rows As New List(Of Object()) From {New Object() {"B", "b2", 10.0}, New Object() {"A", "a1", 1.0}, New Object() {"A", "a2", 7.0},
            New Object() {"B", "b1", 2.0}, New Object() {"A", "a1", 3.0}, New Object() {"B", "b2", 8.0}, New Object() {"A", "a2", 5.0}, New Object() {"B", "b1", 4.0}}
        If unbalanced Then rows.Add(New Object() {"A", "a1", 2.0})
        Dim matrix(rows.Count - 1, 2) As Object
        For r = 0 To rows.Count - 1
            For c = 0 To 2
                matrix(r, c) = rows(r)(c)
            Next
        Next
        Return New MultiGroupsPairedDataObj With {.X = matrix, .varNames = {"Parent", "Child", "Response"}}
    End Function

    <TestMethod>
    Public Sub NestedCommandReportPlansOnlyItsFirstBannerValueAtOutputOne()
        Dim result = WindowsAnovaWorkflowAdapter.Nested(NestedData())
        Dim report = Ui9ANOVA2nested.NestedReport(result)
        For Each destination In {SpreadsheetOutputDestination.NewWorksheet, SpreadsheetOutputDestination.NewWorkbook,
                                 SpreadsheetOutputDestination.CurrentWorksheet}
            Dim target As New SpreadsheetOutputTarget With {.Destination = destination, .WorksheetName = "Proposed",
                .StartRow = 3, .StartColumn = 4}
            Dim extract = WorksheetOutputPrefix.Create(report, target, 1, New OutputLayoutOptions(blankRowsBetweenTables:=0))
            Dim block = extract.Layout.Placements.Single()
            Assert.AreEqual("nested-anova-banner", extract.FirstOmittedTable)
            Assert.AreEqual(2, extract.FirstOmittedRow)
            Assert.AreEqual("R3C4:R3C4", block.Bounds.ToString())
            Assert.AreEqual("Two-Way Nested ANOVA", DirectCast(block.Artifact, OutputTableArtifact).Model.Values(0, 0))
        Next
    End Sub
    <DataTestMethod> <DataRow(False, "")> <DataRow(True, "")> <DataRow(False, "sk-SK")> <DataRow(True, "sk-SK")>
    Public Sub NestedTablesBannerSeparatorsAndSortingMatchSource(unbalanced As Boolean, culture As String)
        Dim saved = Thread.CurrentThread.CurrentCulture
        Try
            Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim before = NestedData(unbalanced), after = NestedData(unbalanced)
            Dim expected = LegacyAnovaWorkflow.Nested(before), actual = WindowsAnovaWorkflowAdapter.Nested(after)
            Assert.AreEqual(expected.Item2, actual.BalancedDesign.Value)
            For t = 0 To expected.Item1.Count - 1
                SameModel(expected.Item1(t).ToOutputModel(), actual.ToLegacyTables()(t).ToOutputModel())
            Next
            CollectionAssert.AreEqual(before.X, after.X)
            Assert.AreEqual("Two-Way Nested ANOVA", actual.Banner(0, 0))
            Assert.AreEqual("Balanced design = " & expected.Item2.ToString(), actual.Banner(1, 0))
            CollectionAssert.AreEqual(New Object(,) {{"", ""}, {"Satterthwaite approximation", ""}}, actual.Separators(0))
        Finally
            Thread.CurrentThread.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub ActualBlockProducerKeepsGapsAndFailureAtomicity()
        Dim source As New DataObj
        source.DataImportRawMatrix(New Object(,) {{1, 3, 2}, {Nothing, 2, 9}, {4, 7, 2}, {Nothing, Nothing, Nothing},
            {Nothing, 4, 5}, {7, Nothing, 9}, {6, 3, 7}}, {"A", "B", "C"}, firstSourceRow:=101)
        Dim errorText As String = ""
        Dim data = WindowsPairedInputAdapter.SelectBlocks(source, errorText)
        Assert.IsNotNull(data, errorText)
        Dim evidence = WindowsPairedInputAdapter.GetBlockEvidence(data)
        CollectionAssert.AreEqual(New Integer() {101, 103, 107}, evidence.Blocks.Select(Function(b) b(0).WorksheetRow).ToArray())
        Dim result = WindowsAnovaWorkflowAdapter.Repeated(data, New RepeatedAnovaWorkflowOptions())
        CollectionAssert.AreEqual(New Integer() {101, 103, 107}, result.Report.Blocks.Blocks.Select(Function(b) b(0).WorksheetRow).ToArray())
        data.X(0, 0) = 1000 'negative control: never attach original rows to changed values
        Dim writes = 0
        Try
            Dim invalid = WindowsAnovaWorkflowAdapter.Repeated(data, New RepeatedAnovaWorkflowOptions())
            writes += invalid.Tables.Count
        Catch ex As SpreadsheetInputValidationException
            Assert.IsTrue(ex.Report.HasErrors)
        End Try
        Assert.AreEqual(0, writes)
    End Sub

    <TestMethod>
    Public Sub ActualNestedProducerRetainsOriginalRowMapWhileCoreSortsSeparateScratch()
        Dim raw = NestedData().X, source As New DataObj
        source.DataImportRawMatrix(raw, {"Parent", "Child", "Response"}, firstSourceRow:=201, CharCols:=1)
        Dim errorText As String = ""
        Dim data = WindowsPairedInputAdapter.SelectNested(source, errorText)
        Assert.IsNotNull(data, errorText)
        Dim original = DirectCast(data.X.Clone(), Object(,))
        Dim report = WindowsAnovaWorkflowAdapter.Nested(data)
        Assert.IsTrue(report.Success)
        CollectionAssert.AreEqual(Enumerable.Range(201, 8).ToArray(), report.Nested.Responses.Blocks.Select(Function(b) b(0).WorksheetRow).ToArray())
        For r = 0 To original.GetLength(0) - 1
            Assert.AreEqual(original(r, 0), report.Nested.GroupLabels(r))
            Assert.AreEqual(CDbl(original(r, 2)), report.Nested.Responses.Blocks(r)(0).Value)
        Next
        Assert.AreEqual("A", data.X(0, 0)) 'legacy Core sorting replayed; row map explicitly remains original
    End Sub

    <TestMethod>
    Public Sub ActualUnivariateProducerPreservesOriginalRowsAndDoesNotInventIdentity()
        Dim a As New DataObj, b As New DataObj
        a.DataImportRawMatrix(New Object(,) {{7}, {Nothing}, {1}, {3}, {4}}, {"second"}, firstSourceRow:=101)
        b.DataImportRawMatrix(New Object(,) {{2}, {4}, {5}, {8}, {9}}, {"first"}, firstSourceRow:=201)
        Dim errorText As String = ""
        Dim data = WindowsUnivariateInputAdapter.SelectColumns({a, b}, errorText)
        Dim report = WindowsAnovaWorkflowAdapter.AnalyzeGrouped(data, New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova))
        CollectionAssert.AreEqual(New Integer() {101, 103, 104, 105, 201, 202, 203, 204, 205}, report.Input.Sources.Select(Function(s) s.WorksheetRow).ToArray())
        Assert.IsTrue(report.Input.Sources.All(Function(s) s.WorkbookId = "" AndAlso s.WorksheetId = ""))
        WindowsAnovaWorkflowAdapter.PrepareSupplements(data, New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, descriptive:=True))
        CollectionAssert.AreEqual(New Double() {7, 1, 3, 4}, report.Input.Groups(0))
        CollectionAssert.AreEqual(New Double() {1, 3, 4, 7}, data.X(0))
    End Sub

    <TestMethod>
    Public Sub CancelledAndInvalidAdaptersNeverReturnWritableResults()
        Assert.ThrowsException(Of OperationCanceledException)(Sub() WindowsAnovaWorkflowAdapter.AnalyzeGrouped(Groups(), New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova), New CancellationToken(True)))
        Assert.ThrowsException(Of OperationCanceledException)(Sub() WindowsAnovaWorkflowAdapter.Repeated(RepeatedData(), New RepeatedAnovaWorkflowOptions(), New CancellationToken(True)))
        Assert.ThrowsException(Of OperationCanceledException)(Sub() WindowsAnovaWorkflowAdapter.Nested(NestedData(), New CancellationToken(True)))
        Assert.ThrowsException(Of ArgumentException)(Sub() WindowsAnovaWorkflowAdapter.Repeated(Nothing, New RepeatedAnovaWorkflowOptions()))
    End Sub

    <DataTestMethod> <DataRow(False, "")> <DataRow(True, "")> <DataRow(False, "sk-SK")> <DataRow(True, "sk-SK")>
    Public Sub PreparedGroupedSupplementsFeedNativeBoxWithoutRecapturingMutableInput(kruskal As Boolean, culture As String)
        Dim saved = Thread.CurrentThread.CurrentCulture
        Try
            Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim data = Groups(), original = Copy(data)
            Dim kind = If(kruskal, SpreadsheetAnalysisKind.KruskalWallis, SpreadsheetAnalysisKind.OneWayAnova)
            Dim workflow = WindowsAnovaWorkflowAdapter.AnalyzeGrouped(data,
                New AnovaGroupedWorkflowOptions(kind, homogeneity:=HomogeneityMethods.All, descriptive:=True, boxSummary:=True))
            Dim captured = workflow.Supplements
            Assert.IsNotNull(captured)
            For g = 0 To original.X.Length - 1
                CollectionAssert.AreEqual(original.X(g), captured.Input.Groups(g))
            Next
            'A late host mutation must never re-enter statistical preparation or change
            'the report/plot generated for this admitted snapshot.
            data.X(0)(0) = Double.NaN : data.varNames(0) = "changed after preparation"
            Dim actual = WindowsAnovaWorkflowAdapter.PrepareSupplements(workflow)
            Assert.AreSame(captured.Report, actual.Computation)
            Assert.AreSame(captured.BoxPlot, GetType(graphics.BoxPlot).GetField("pPrepared", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).GetValue(actual.Box))
            Assert.AreEqual(captured.Tables.Count, actual.Tables.Count)
            For t = 0 To actual.Tables.Count - 1
                SameModel(captured.Tables(t).ToLegacyTable().ToOutputModel(), actual.Tables(t).ToOutputModel())
            Next
            SameModel(actual.Tables.Last().ToOutputModel(), actual.Box.wrapResults().ToOutputModel())
            CollectionAssert.AreEqual(original.varNames, captured.BoxPlot.Labels)
            Dim shape As New StandardBoxPlotCommandTests.RecordedBoxShape
            actual.Box.RenderAllocatedBox(shape, Nothing, captured.BoxPlot.Axis)
            CollectionAssert.AreEqual(original.varNames, DirectCast(shape.Chart.SeriesCollection(1).XValues, String()))
            CollectionAssert.AreEqual(captured.BoxPlot.Groups.Select(Function(g) g.Aggregate.Mean).ToArray(), DirectCast(shape.Chart.SeriesCollection(8).Values, Double()))
            CollectionAssert.AreEqual(captured.BoxPlot.Groups.Select(Function(g) g.LowerWhiskerLength).ToArray(), DirectCast(shape.Chart.SeriesCollection(7).Errors(0)(4), Double()))
            StringAssert.Contains(shape.AlternativeText, "Whiskers describe spread, not confidence intervals")
            Assert.ThrowsException(Of OperationCanceledException)(Sub() WindowsAnovaWorkflowAdapter.PrepareSupplements(workflow, New CancellationToken(True)))
        Finally
            Thread.CurrentThread.CurrentCulture = saved
        End Try
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualGroupedFormCapturesLegacyDefaultsAndIndependentSelectionsOnce(kruskal As Boolean)
        Using form As New UibyID(If(kruskal, HelpTopic.KruskalWallisTest, HelpTopic.OneWayANOVA))
            Dim captured = form.CaptureGroupedAnalysisOptions(0.01)
            Assert.AreEqual(0.01, captured.Alpha)
            Assert.AreEqual(HomogeneityMethods.All, captured.Homogeneity)
            Assert.IsTrue(captured.Descriptive) : Assert.IsTrue(captured.BoxSummary)
            Assert.IsNull(captured.Dunnett) : Assert.IsNull(captured.HsuMcb) : Assert.IsNull(captured.CochranC)
            If kruskal Then
                Assert.AreEqual(Global.BESHStatNG.Core.nonparametric.KruskalWallisPostHocMethod.Dunn, captured.KruskalWallisPostHoc.Method)
                Assert.AreEqual(Global.BESHStatNG.Core.nonparametric.KruskalWallisAdjustment.Bonferroni, captured.KruskalWallisPostHoc.Adjustment.Value)
                Assert.IsFalse(captured.Welch OrElse captured.Lsd OrElse captured.Bonferroni OrElse captured.Tukey OrElse captured.GamesHowell)
            Else
                Assert.IsTrue(captured.Welch AndAlso captured.Lsd AndAlso captured.Bonferroni AndAlso captured.Tukey AndAlso captured.GamesHowell)
            End If
            form.ckWelch.Checked = False : form.ckLSD.Checked = False : form.ckBonferroni.Checked = False
            form.ckTukey.Checked = False : form.ckGamesHowell.Checked = False
            form.ckLevene.Checked = False : form.ckBartlett.Checked = False
            form.ckSquaredRanks.Checked = False : form.ckFlignerKilleen.Checked = False
            form.ckDescriptiveStatistics.Checked = False : form.ckBoxPlot.Checked = False
            If kruskal Then
                Dim dedicated = form.CaptureGroupedAnalysisOptions(0.2)
                Assert.AreEqual(HomogeneityMethods.All, dedicated.Homogeneity)
                Assert.IsTrue(dedicated.Descriptive AndAlso dedicated.BoxSummary)
                form.ckFlignerKilleen_KruskalWallis.Checked = False
                form.ckLevene_KruskalWallis.Checked = False
                form.ckSquaredRanks_KruskalWallis.Checked = False
                form.ckBartlett_KruskalWallis.Checked = False
                form.ckDescriptiveStatistics_KruskalWallis.Checked = False
                form.ckBoxPlot_KruskalWallis.Checked = False
            End If
            Dim changed = form.CaptureGroupedAnalysisOptions(0.2)
            Assert.AreEqual(0.01, captured.Alpha)
            Assert.AreEqual(HomogeneityMethods.All, captured.Homogeneity)
            Assert.IsTrue(captured.Descriptive AndAlso captured.BoxSummary)
            Assert.AreEqual(HomogeneityMethods.None, changed.Homogeneity)
            Assert.IsFalse(changed.Descriptive OrElse changed.BoxSummary)
            Assert.IsFalse(changed.Welch OrElse changed.Lsd OrElse changed.Bonferroni OrElse changed.Tukey OrElse changed.GamesHowell)
            'Selecting a box independently does not silently re-enable descriptive
            'tables, variance tests or any post-hoc procedure.
            If kruskal Then
                form.ckBoxPlot_KruskalWallis.Checked = True
            Else
                form.ckBoxPlot.Checked = True
            End If
            Dim boxOnly = form.CaptureGroupedAnalysisOptions(0.2)
            Assert.IsTrue(boxOnly.BoxSummary) : Assert.IsFalse(boxOnly.Descriptive)
            Assert.AreEqual(HomogeneityMethods.None, boxOnly.Homogeneity)
            Assert.IsFalse(boxOnly.Welch OrElse boxOnly.Lsd OrElse boxOnly.Bonferroni OrElse boxOnly.Tukey OrElse boxOnly.GamesHowell)
        End Using
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            Assert.ThrowsException(Of InvalidOperationException)(Function() form.CaptureGroupedAnalysisOptions(0.05))
        End Using
    End Sub

    <DataTestMethod> <DataRow("")> <DataRow("sk-SK")>
    Public Sub NumericTextColumnKeepsRawEvidenceAndSurvivingFrameworkCoercion(culture As String)
        Dim saved = Thread.CurrentThread.CurrentCulture
        Try
            Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim raw = NestedData().X
            raw(0, 2) = 1.2345678901234567
            raw(1, 2) = 3.0.ToString(CultureInfo.CurrentCulture)
            Dim source As New DataObj
            source.DataImportRawMatrix(raw, {"Parent", "Child", "Response"}, firstSourceRow:=301, CharCols:=1)
            Dim errorText As String = ""
            Dim data = WindowsPairedInputAdapter.SelectNested(source, errorText)
            Assert.IsNotNull(data, errorText)
            Dim original = WindowsPairedInputAdapter.GetNestedEvidence(data)
            Dim coreInput = WindowsPairedInputAdapter.GetNestedCoreInput(data)
            Dim rawValue = CDbl(raw(0, 2)), surviving = Convert.ToDouble(data.X(0, 2), CultureInfo.CurrentCulture)
            Assert.AreEqual(rawValue, original.Responses.Blocks(0)(0).Value)
            Assert.AreEqual(surviving, coreInput.Responses.Blocks(0)(0).Value)
            Assert.AreNotEqual(rawValue, surviving, "This net48 fixture must exercise the existing 15-digit stringification.")
            Assert.AreEqual(301, coreInput.Responses.Blocks(0)(0).WorksheetRow)
            Dim before As New MultiGroupsPairedDataObj With {.X = DirectCast(data.X.Clone(), Object(,)), .varNames = data.varNames}
            Dim expected = LegacyAnovaWorkflow.Nested(before), result = WindowsAnovaWorkflowAdapter.Nested(data)
            Assert.AreEqual(rawValue, result.OriginalNestedInput.Responses.Blocks(0)(0).Value)
            Assert.AreEqual(surviving, result.Nested.Responses.Blocks(0)(0).Value)
            For t = 0 To expected.Item1.Count - 1
                SameModel(expected.Item1(t).ToOutputModel(), result.ToLegacyTables()(t).ToOutputModel())
            Next
        Finally
            Thread.CurrentThread.CurrentCulture = saved
        End Try
    End Sub
End Class
