Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class KruskalWallisPostHocWorkflowTests
    Private Shared ReadOnly Labels As String() = {"=1+1", "B vs C, 'literal", "C", "D"}

    <DataTestMethod>
    <DataRow(KruskalWallisPostHocMethod.None)>
    <DataRow(KruskalWallisPostHocMethod.Dunn)>
    <DataRow(KruskalWallisPostHocMethod.ConoverIman)>
    <DataRow(KruskalWallisPostHocMethod.Dscf)>
    Public Sub TypedRangeAndGroupedHandlersAgreeAndRetainSupplementOrder(method As KruskalWallisPostHocMethod)
        Dim options As New KruskalWallisAnalysisOptions With {
            .PostHoc = New KruskalWallisPostHocOptions(method),
            .IncludeDescriptive = True, .Homogeneity = HomogeneityMethods.All, .IncludeBoxPlot = True
        }
        Dim wideInput = Wide()
        Dim admitted = SourcedGroupedNumericData.FromLegacyRange(wideInput)
        Dim wideResult = SharedAnalysisApplicationService.Run(AnalysisIds.KruskalWallis, wideInput, options)
        Dim groupedResult = SharedAnalysisApplicationService.Run(AnalysisIds.KruskalWallis, admitted, options)
        Dim detail = DirectCast(wideResult.Detail, KruskalWallisApplicationResult)
        Dim serialized = PortableOutputCodec.WriteDocument(OutputDocument.FromResult(wideResult))
        Assert.AreEqual(serialized, PortableOutputCodec.WriteDocument(OutputDocument.FromResult(groupedResult)))
        Assert.AreEqual(serialized, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(serialized)))
        Assert.AreEqual(0.001118647562292249, wideResult.Metrics(AnalysisMetricNames.TieCorrectedPValue), 1.0E-12)
        Assert.AreEqual("Kruskal-Wallis Test", wideResult.Tables(0).Values(0, 0))
        Assert.AreEqual("P-value (uncorrected)", wideResult.Tables(0).Values(4, 0))
        Assert.AreEqual("P-value (tie-corrected)", wideResult.Tables(0).Values(6, 0))
        CollectionAssert.AreEqual(Labels, detail.GroupNames)
        CollectionAssert.AreEqual(New Integer() {5, 4, 6, 5}, detail.GroupCounts)
        CollectionAssert.AreEqual(New Integer() {43, 44, 46, 47, 48},
            detail.Supplements.Input.Sources.Take(5).Select(Function(source) source.WorksheetRow).ToArray())
        Assert.AreEqual(3, detail.Supplements.Tables.Count)
        Assert.AreEqual(1, detail.Supplements.PlotArtifacts.Count)
        Dim primaryCount = If(method = KruskalWallisPostHocMethod.None, 1, 2)
        Assert.AreEqual(primaryCount, detail.PrimaryTables.Count)
        Assert.AreEqual(primaryCount + 3, wideResult.Tables.Count)
        For i As Integer = 0 To 2
            CollectionAssert.AreEqual(detail.Supplements.Tables(i).Artifact.Model.Values.Cast(Of Object)().ToArray(), wideResult.Tables(primaryCount + i).Values.Cast(Of Object)().ToArray())
        Next
        If primaryCount = 1 Then Return

        Dim table = wideResult.Tables(1)
        Assert.AreEqual("Group A", table.Values(1, 0))
        Assert.AreEqual("Group B", table.Values(1, 1))
        Assert.AreEqual(Labels(0), table.Values(2, 0))
        Assert.AreEqual(Labels(1), table.Values(2, 1))
        Assert.AreEqual(5, table.Values(2, 2))
        Assert.AreEqual(4, table.Values(2, 3))
        Assert.IsInstanceOfType(table.Values(2, 4), GetType(Double))
        StringAssert.Contains(CStr(table.Values(0, 0)), "Two-sided | Alpha 0.05 | 6 pairs")
    End Sub

    <DataTestMethod>
    <DataRow(SpreadsheetGroupedOrientation.LongFormat)>
    <DataRow(SpreadsheetGroupedOrientation.GroupsInRows)>
    Public Sub ConfigurableArrangementsRetainPhysicalRowsAndAdmittedGroupIdentity(orientation As SpreadsheetGroupedOrientation)
        Dim source = If(orientation = SpreadsheetGroupedOrientation.LongFormat,
            Range(New Object() {"ID", "Value"}, New Object() {"=first", 1.0}, New Object() {"C", 4.0},
                  New Object() {"B, D", 2.0}, New Object() {"=first", 2.0}, New Object() {"C", 4.0},
                  New Object() {"B, D", 3.0}, New Object() {"C", 5.0}, New Object() {"=first", 2.0}, New Object() {"B, D", 4.0}),
            Range(New Object() {"=first", 1.0, Nothing, 2.0, 2.0},
                  New Object() {"C", 4.0, 4.0, Nothing, 5.0},
                  New Object() {"B, D", 2.0, 3.0, 4.0, Nothing}))
        Dim admitted = GroupedNumericRangeParser.ParseWithDiagnostics(source, New SpreadsheetGroupedParseOptions With {
            .Orientation = orientation, .Header = SpreadsheetHeaderMode.Required, .PreserveTypedCategoryIdentity = True
        })
        Assert.IsTrue(admitted.Success, String.Join(", ", admitted.Validation.Issues.Select(Function(i) i.Message)))
        Dim run = AnovaWorkflowPolicy.RunGrouped(admitted.AdmittedSnapshot,
            AnovaGroupedWorkflowOptions.CreateKruskalWallis(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dunn, KruskalWallisAdjustment.Holm)))
        Assert.IsTrue(run.Success)
        Dim detail = DirectCast(run.LegacyAnalysis.Detail, KruskalWallisApplicationResult)
        Dim grouped = DirectCast(admitted.Data, SourcedGroupedNumericData)
        CollectionAssert.AreEqual(New String() {"=first", "C", "B, D"}, detail.GroupNames)
        CollectionAssert.AreEqual(grouped.GroupKeys.ToArray(), detail.GroupKeys.ToArray())
        If orientation = SpreadsheetGroupedOrientation.LongFormat Then Assert.AreEqual(3, detail.GroupKeys.Count)
        CollectionAssert.AreEqual(admitted.ObservationSources.Select(Function(item) item.WorksheetRow).ToArray(),
            detail.Supplements.Input.Sources.Select(Function(item) item.WorksheetRow).ToArray())
        Dim table = detail.PrimaryTables(1)
        Assert.AreEqual("=first", table.Values(2, 0))
        Assert.AreEqual("C", table.Values(2, 1))
        Assert.AreEqual("B, D", table.Values(3, 1))
        Assert.AreEqual(-16.0 / 3.0, CDbl(table.Values(2, 4)), 1.0E-11)
        Assert.AreEqual(0.040663998194446535, CDbl(table.Values(2, 8)), 1.0E-10)
    End Sub

    <TestMethod>
    Public Sub ExplicitOptionsSurviveSnapshotsAndKeepLegacyFourColumnContract()
        Dim input = Wide()
        Dim compatibility = New KruskalWallisAnalysisOptions()
        Assert.IsTrue(compatibility.IncludeDunnComparisons)
        Assert.IsNull(compatibility.PostHoc)
        Dim legacy = KruskalWallisApplicationService.Run(input, compatibility)
        Assert.IsNull(legacy.PostHoc)
        Assert.AreEqual("Two sided P-value", legacy.PrimaryTables(0).Values(4, 0))
        Assert.AreEqual("Two sided p-value", legacy.PrimaryTables(0).Values(6, 0))
        Assert.AreEqual(4, legacy.PrimaryTables(1).ColumnCount)
        Dim options As New KruskalWallisAnalysisOptions With {
            .PostHoc = New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dunn),
            .Alpha = Double.NaN
        }
        Dim captured = DirectCast(options.CaptureSnapshot(), KruskalWallisAnalysisOptions)
        options.IncludeDunnComparisons = False
        Assert.IsNull(options.PostHoc)
        Assert.AreEqual(1, KruskalWallisApplicationService.Run(input, options).PrimaryTables.Count)
        Dim result = SharedAnalysisApplicationService.Run(AnalysisIds.KruskalWallis, input, captured)
        Dim detail = DirectCast(result.Detail, KruskalWallisApplicationResult)
        Assert.AreEqual(KruskalWallisAdjustment.Bonferroni, detail.PostHoc.Options.Adjustment.Value)
        Assert.AreEqual(0.05, detail.PostHoc.Alpha)
        Assert.AreEqual(AnalysisWarningCodes.AlphaDefaulted, result.Document.Warnings.Single().Code)
        Assert.AreEqual(10, detail.PrimaryTables(1).ColumnCount)
        Assert.IsTrue(CDbl(detail.PrimaryTables(1).Values(3, 6)) < 0.0)
        Assert.AreEqual(CDbl(legacy.PrimaryTables(1).Values(2, 2)), Math.Abs(CDbl(detail.PrimaryTables(1).Values(3, 6))))
        Assert.AreEqual(legacy.PrimaryTables(1).Values(2, 3), detail.PrimaryTables(1).Values(3, 8))
        Dim data = SourcedGroupedNumericData.FromLegacyRange(input)
        Dim spill = UdfInferencePreparation.BuildKruskalMcpTables(data.Groups, data.GroupNames, 0.1)(1).ToOutputModel()
        Assert.AreEqual(4, spill.ColumnCount)
        Assert.AreEqual(legacy.PrimaryTables(1).Values(2, 3), spill.Values(2, 3))
    End Sub

    <TestMethod>
    Public Sub GateAndUnavailableExplanationsAreVisibleWithSupplementsOff()
        Dim grouped As New GroupedNumericData({"A", "B", "C"}, {New Double() {1, 2, 2}, New Double() {2, 3, 4}, New Double() {4, 4, 5}})
        Dim options As New KruskalWallisAnalysisOptions With {
            .PostHoc = New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.ConoverIman), .Alpha = 0.01
        }
        Dim gated = SharedAnalysisApplicationService.Run(AnalysisIds.KruskalWallis, grouped, options)
        Assert.AreEqual(2, gated.Tables.Count)
        StringAssert.Contains(CStr(gated.Tables(1).Values(1, 0)), "greater than alpha")
        Assert.AreEqual("kruskal-wallis.post-hoc.family-unavailable", gated.Document.Warnings.Single().Code)
        options.Alpha = 0.05
        Dim open = SharedAnalysisApplicationService.Run(AnalysisIds.KruskalWallis, grouped, options)
        Assert.AreEqual(0, open.Document.Warnings.Count)
        Assert.AreEqual("Significant", open.Tables(1).Values(3, 10))
        Assert.AreEqual(6, open.Tables(1).Values(3, 7))

        Dim equal As New GroupedNumericData({"A", "B", "C"}, {New Double() {1, 1}, New Double() {1}, New Double() {1}})
        options.PostHoc = New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dscf)
        Dim unavailable = SharedAnalysisApplicationService.Run(AnalysisIds.KruskalWallis, equal, options)
        Assert.AreEqual("Unavailable", unavailable.Tables(0).Values(5, 1))
        Assert.AreEqual("Unavailable", unavailable.Tables(0).Values(6, 1))
        Assert.AreEqual("Unavailable: The pair has zero rank variance.", unavailable.Tables(1).Values(2, 8))
        Assert.IsNull(unavailable.Tables(1).Values(2, 7))
        Assert.AreEqual(2, unavailable.Document.Warnings.Count)
        Assert.IsFalse(unavailable.Tables.SelectMany(Function(table) table.Values.OfType(Of Double)()).Any(
            Function(value) Double.IsInfinity(value) OrElse Double.IsNaN(value)))
    End Sub

    <TestMethod>
    Public Sub TruncationAndDestinationReplayUseFullComputedFamily()
        Dim result = SharedAnalysisApplicationService.Run(AnalysisIds.KruskalWallis, Wide(), New KruskalWallisAnalysisOptions With {
            .PostHoc = New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dunn, KruskalWallisAdjustment.Holm)
        })
        Dim document = OutputDocument.FromResult(result)
        Dim target As New SpreadsheetOutputTarget With {.StartRow = 5, .StartColumn = 7}
        Dim head = result.Tables(0)
        Dim family = result.Tables(1)
        Dim cutoff = CLng(head.RowCount) * head.ColumnCount + 4L * family.ColumnCount
        Dim prefix = WorksheetOutputPrefix.Create(document, target, cutoff)
        Assert.AreSame(document, prefix.SourceDocument)
        Dim visible = prefix.Document.Artifacts.OfType(Of OutputTableArtifact)().Last().Model
        Assert.AreEqual(4, visible.RowCount)
        Assert.AreEqual(0.03892309947740556, CDbl(visible.Values(3, 8)), 1.0E-10)
        Assert.AreEqual(family.Values(3, 8), visible.Values(3, 8))
        Assert.AreEqual("Significant", visible.Values(3, 9))
        Dim semantics = OutputSemanticPlanner.Create(prefix.Document, Nothing, 0.05, "en")
        Dim styles = semantics.Artifacts.Last().Cells
        Assert.IsFalse(styles.Single(Function(cell) cell.Row = 3 AndAlso cell.Column = 7).IsPValue)
        Assert.IsTrue(styles.Single(Function(cell) cell.Row = 3 AndAlso cell.Column = 8).IsSignificant)

        Dim relocated = WorksheetOutputPrefix.Create(document, New SpreadsheetOutputTarget With {.StartRow = 30, .StartColumn = 4}, Nothing)
        Assert.AreSame(document, relocated.Document)
        Assert.AreEqual(30, relocated.Layout.Placements(0).Bounds.StartRow)
        Assert.AreEqual(8, relocated.Document.Artifacts.OfType(Of OutputTableArtifact)().Last().RowCount)
    End Sub

    <TestMethod>
    Public Sub UnderflowingProbabilityFormatsAsWordsWithAJustifiedDecision()
        Dim groups = Enumerable.Range(0, 3).Select(Function(i) Enumerable.Repeat(CDbl(i), 495).ToArray()).ToArray()
        Dim result = KruskalWallisApplicationService.Run(New GroupedNumericData({"A", "B", "C"}, groups),
            New KruskalWallisAnalysisOptions With {.PostHoc = New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dunn)})
        Dim pair = result.PostHoc.Pairs(1)
        Assert.AreEqual(Double.Epsilon, pair.FamilyProbability.Value)
        Assert.IsTrue(pair.Reject.Value)
        Dim table = result.Tables(1).Values
        Assert.AreEqual("Below worksheet numeric range", table(3, 7))
        Assert.AreEqual("Below worksheet numeric range", table(3, 8))
        Assert.AreEqual("Significant", table(3, 9))
        Assert.IsInstanceOfType(table(2, 8), GetType(Double))
        Assert.IsInstanceOfType(table(4, 8), GetType(Double))
    End Sub

    <TestMethod>
    Public Sub PositiveSubnormalProbabilitiesStayTypedAndPublishAsWords()
        Dim low = Enumerable.Range(0, 970).Select(Function(i) CDbl(i)).ToArray()
        Dim high = Enumerable.Range(970, 970).Select(Function(i) CDbl(i)).ToArray()
        Dim grouped As New GroupedNumericData({"A", "B"}, {low, high})
        Dim result = KruskalWallisApplicationService.Run(grouped, New KruskalWallisAnalysisOptions With {
            .PostHoc = New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dunn)
        })
        Dim pair = result.PostHoc.Pairs.Single()
        Assert.IsTrue(result.PValue > 0.0 AndAlso result.PValue < WorksheetOutputPrefix.MinimumExcelProbability)
        Assert.IsTrue(pair.RawProbability.Value > 0.0 AndAlso pair.RawProbability.Value < WorksheetOutputPrefix.MinimumExcelProbability)
        Assert.AreEqual(pair.RawProbability, pair.FamilyProbability)
        Assert.AreEqual("Below worksheet numeric range", result.Tables(0).Values(4, 1))
        Assert.AreEqual("Below worksheet numeric range", result.Tables(1).Values(2, 7))
        Assert.AreEqual("Below worksheet numeric range", result.Tables(1).Values(2, 8))
        Assert.AreEqual("Significant", result.Tables(1).Values(2, 9))
    End Sub

    <TestMethod>
    Public Sub CancellableTypedDocumentHandlerStopsBeforeExecution()
        Using cancellation As New CancellationTokenSource
            cancellation.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(
                Sub() SharedAnalysisApplicationService.RunDocument(AnalysisIds.KruskalWallis, Wide(),
                    New KruskalWallisAnalysisOptions With {.PostHoc = New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dscf)},
                    cancellation.Token))
        End Using
    End Sub

    Private Shared Function Wide() As SpreadsheetRangeData
        Return Range(Labels.Cast(Of Object)().ToArray(),
            New Object() {1.0, 2.0, 4.0, 7.0}, New Object() {1.0, 3.0, 5.0, 8.0},
            New Object() {Nothing, Nothing, Nothing, Nothing},
            New Object() {2.0, 3.0, 6.0, 8.0}, New Object() {2.0, 4.0, 6.0, 9.0},
            New Object() {3.0, Nothing, 7.0, 10.0}, New Object() {Nothing, Nothing, 9.0, Nothing})
    End Function

    Private Shared Function Range(ParamArray values As Object()()) As SpreadsheetRangeData
        Dim source As New SpreadsheetRangeData With {.RowCount = values.Length, .ColumnCount = values(0).Length,
            .StartRow = 42, .StartColumn = 7, .WorkbookId = "book", .WorksheetId = "sheet", .WorksheetName = "Data"}
        For Each row In values
            Dim cells As New List(Of SpreadsheetCellValue)
            For Each value In row
                If value Is Nothing Then
                    cells.Add(SpreadsheetCellValue.BlankCell())
                ElseIf TypeOf value Is String Then
                    cells.Add(SpreadsheetCellValue.TextCell(CStr(value)))
                Else
                    cells.Add(SpreadsheetCellValue.NumberCell(CDbl(value)))
                End If
            Next
            source.Rows.Add(cells)
        Next
        Return source
    End Function
End Class
