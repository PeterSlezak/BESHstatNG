Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PcoaWorksheetTests
    <TestMethod>
    Public Sub RawCohortPreservesRolesAndRejectsWorksheetErrors()
        Dim source = Block({{"Object", "X", "Y", "Weight", "Group"},
                            {"=ID", 0.0, 0.0, 1.0, "red"}, {"omitted", Nothing, Nothing, 3.0, "red"},
                            {42.0, 4.0, 0.0, 2.0, "blue"}, {True, 0.0, 3.0, 1.0, "red"}})
        Dim options As New PcoaAnalysisOptions With {.Mode = PcoaInputMode.Raw, .Layout = PcoaInputLayout.Both,
            .WeightColumn = 3, .GroupColumn = 4, .OmitMissing = True, .FeatureColumns = {1, 2}}
        Dim fit = PcoaApplicationService.Fit(source, options)
        CollectionAssert.AreEqual(New Object() {"=ID", 42.0, True}, fit.Ids.ToArray())
        CollectionAssert.AreEqual(New Integer() {8, 10, 11}, fit.SourceRows.ToArray())
        CollectionAssert.AreEqual(New Double() {1.0, 2.0, 1.0}, fit.Weights.ToArray())
        CollectionAssert.AreEqual(New Object() {"red", "blue", "red"}, fit.Groups.ToArray())
        Assert.AreEqual(9, fit.Validation.Issues.Single().WorksheetRow)
        StringAssert.Contains(fit.Validation.Issues.Single().Message, "Blank features: 2.")
        Assert.AreEqual(2, fit.Validation.Issues.Single().SelectedColumn)
        source.Rows(2)(2) = SpreadsheetCellValue.ErrorCell("#REF!", "23")
        Dim problem = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() PcoaApplicationService.Fit(source, options))
        Assert.AreEqual(9, problem.Report.Issues.Single().WorksheetRow)
        StringAssert.Contains(problem.Message, "#REF!")
        StringAssert.Contains(problem.Message, "23")
    End Sub

    <TestMethod>
    Public Sub LayoutsAndTypedIdentityAreExplicit()
        Dim labeled = Block({{Nothing, "5", "B"}, {"5", 0.0, 3.0}, {"B", 3.0, 0.0}})
        Dim options As New PcoaAnalysisOptions With {.Layout = PcoaInputLayout.Both}
        Dim fit = PcoaApplicationService.Fit(labeled, options)
        CollectionAssert.AreEqual(New Object() {"5", "B"}, fit.Ids.ToArray())
        labeled.Rows(1)(0) = SpreadsheetCellValue.NumberCell(5.0)
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() PcoaApplicationService.Fit(labeled, options))
        Dim one = Block({{3.0}})
        Assert.ThrowsException(Of ArgumentException)(Sub() PcoaApplicationService.Fit(one, New PcoaAnalysisOptions()))
        options.Mode = PcoaInputMode.Condensed
        options.Layout = PcoaInputLayout.None
        Dim condensed = PcoaApplicationService.Fit(one, options, labels:=Block({{"A", "B"}}))
        Assert.AreEqual(4.5, condensed.Fit.EffectiveSpectrum.Eigenvalue(0), 1.0E-10)
        Assert.ThrowsException(Of ArgumentException)(Sub() PcoaApplicationService.Fit(Block({{1.0, 2.0}, {3.0, 4.0}}), options))
    End Sub

    <TestMethod>
    Public Sub ReportsAndSpillsUseTheSameGeometry()
        Dim options As New PcoaAnalysisOptions With {.Mode = PcoaInputMode.Raw, .ShowScree = True, .ShowCumulative = True,
            .ShowPairs = True, .ShowShepard = True, .ShowVectors = True, .ShowLabels = True, .ShowMatrix = PcoaMatrix.Fitted}
        Dim model = PcoaApplicationService.Fit(Block({{0.0, 0.0}, {4.0, 0.0}, {0.0, 3.0}, {4.0, 3.0}}), options)
        Dim report = PcoaReport.Create(model, options)
        Dim scores = PcoaWorksheetContract.Project(model, "scores")
        Dim table = report.Artifacts.OfType(Of OutputTableArtifact)().Single(Function(artifact) artifact.Id = PcoaReport.ScoresId)
        Dim map = report.Artifacts.OfType(Of OutputPlotArtifact)().Single(Function(plot) plot.Id = PcoaReport.MapId).Data.PreparedXY
        Assert.AreEqual(ChartAvailability.Available, map.Availability)
        For i = 1 To 4
            Dim point = map.Series.First().Points(i - 1)
            Assert.AreEqual(CDbl(scores(i, 1)), point.X.Value, 1.0E-12)
            Assert.AreEqual(CDbl(table.Model.Values(i + 1, 2)), point.Y.Value, 1.0E-12)
        Next
        Dim requested = report.Artifacts.OfType(Of OutputTableArtifact)().Sum(Function(item) CLng(item.RowCount) * item.ColumnCount)
        Dim target As New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.NewWorksheet, .StartRow = 1, .StartColumn = 1}
        Assert.AreEqual(requested, WorksheetOutputPrefix.Create(report, target, requested).Retained)
        Assert.ThrowsException(Of ArgumentException)(Sub() WorksheetOutputPrefix.Create(report, target, requested - 1))
        Dim remapped = PcoaReport.ReprojectMap(report, 2, 1, True)
        Dim swapped = remapped.Artifacts.OfType(Of OutputPlotArtifact)().Single(Function(plot) plot.Id = PcoaReport.MapId).Data.PreparedXY
        Assert.AreEqual(map.Series.First().Points(0).Y.Value, swapped.Series.First().Points(0).X.Value, 1.0E-12)
        Dim pairs = PcoaWorksheetContract.Project(model, "pairs")
        Assert.AreEqual(7, pairs.GetLength(0))
        Assert.AreEqual(4.0, CDbl(pairs(1, 3)), 1.0E-10)
        Assert.AreEqual(0.0, CDbl(pairs(1, 5)), 1.0E-10)
        Dim vectors = PcoaWorksheetContract.Project(model, "vectors")
        Assert.AreEqual(1.0, Math.Abs(CDbl(vectors(1, 2))), 1.0E-10)
        Assert.AreEqual(0.0, Math.Abs(CDbl(vectors(1, 3))), 1.0E-10)
        Dim external = PcoaWorksheetContract.Project(model, "vectors", flags:=SpreadsheetCellValue.BooleanCell(False),
                                                     descriptors:=Block({{2.0}, {2.0}, {2.0}, {2.0}}))
        StringAssert.Contains(CStr(external(1, 1)), "constant")
        Assert.AreEqual(ChartAvailability.Available, report.Artifacts.OfType(Of OutputPlotArtifact)().
                        Single(Function(plot) plot.Id = PcoaReport.ShepardId).Data.PreparedXY.Availability)
    End Sub

    <TestMethod>
    Public Sub OptionsAndHandlesRejectContradictionsAndForeignSnapshots()
        Dim input = Block({{0.0, 1.0}, {1.0, 0.0}})
        Dim options = PcoaWorksheetContract.ReadOptions(Nothing, Nothing, Nothing, Nothing, Nothing, Nothing, Nothing, Nothing, Nothing)
        Dim model = PcoaApplicationService.Fit(input, options)
        Assert.ThrowsException(Of ArgumentException)(Sub() PcoaWorksheetContract.ReadOptions(
            Nothing, Nothing, Nothing, SpreadsheetCellValue.TextCell("euclidean"), Nothing, Nothing, Nothing, Nothing, Nothing))
        TransitionWarning(True, 0.0)
        TransitionWarning(False, Nothing)
        Dim store As New PcoaHandleStore
        Dim first = store.Publish("a", model)
        Dim second = store.Publish("a", model)
        Assert.AreNotEqual(first, second)
        Assert.AreSame(model, store.Read("a", first))
        Assert.IsNull(store.Read("b", first))
        Assert.IsNull(store.Read("a", "PCA:" & Guid.NewGuid().ToString("N")))
        store.Invalidate("a", first)
        Assert.IsNull(store.Read("a", first))
        Assert.AreSame(model, store.Read("a", second))
        For i = 1 To PcoaHandleStore.MaximumHandles
            store.Publish("b", model)
        Next
        Assert.IsNull(store.Read("a", second))
        Assert.ThrowsException(Of OperationCanceledException)(
            Sub() PcoaWorksheetContract.Project(model, "scores", cancellation:=New CancellationToken(True)))
    End Sub

    Private Shared Sub TransitionWarning(value As Boolean, expected As Double?)
        Dim options = PcoaWorksheetContract.ReadOptions(Nothing, Nothing, Nothing, Nothing, Nothing,
            Nothing, Nothing, Nothing, SpreadsheetCellValue.BooleanCell(value))
        Assert.AreEqual(expected, options.NegativeWarningThreshold)
    End Sub

    <TestMethod>
    Public Sub WideListwiseInputEmitsOneCompleteOmissionPerObject()
        Dim input(71, 511) As Object
        For j = 0 To 511
            input(0, j) = 0.0
            input(1, j) = If(j = 0, 1.0, 0.0)
        Next
        Dim data = Block(input)
        Dim options As New PcoaAnalysisOptions With {.Mode = PcoaInputMode.Raw, .OmitMissing = True}
        Dim result = PcoaApplicationService.Fit(data, options)
        Dim summary = PcoaWorksheetContract.Summary(result)
        Assert.AreEqual(72, result.InputCount)
        Assert.AreEqual(70, result.Validation.Issues.Count)
        Assert.AreEqual(70, result.Validation.Issues.Select(Function(issue) issue.WorksheetRow).Distinct().Count())
        Assert.AreEqual(70, Enumerable.Range(0, summary.GetLength(0)).
            Count(Function(i) CStr(summary(i, 0)).StartsWith("Omitted worksheet row ", StringComparison.Ordinal)))
        StringAssert.Contains(result.Validation.Issues.First().Message, "512")
        Assert.AreEqual(1, result.Validation.Issues.First().SelectedColumn)
        Assert.AreEqual(2, result.Fit.ObjectCount)
        Assert.AreEqual(1.0, result.Fit.MatrixValue(PcoaMatrix.Original, 0, 1), 1.0E-12)
        Assert.AreEqual(0.5, result.Fit.EffectiveSpectrum.Eigenvalue(0), 1.0E-12)
        Assert.AreEqual(1.0, result.Fit.Gof1, 1.0E-12)
        Assert.AreEqual(1.0, result.Fit.Gof2, 1.0E-12)
        Dim descriptors(71, 0) As Object
        descriptors(0, 0) = -2.0
        descriptors(1, 0) = 8.0
        Dim vectors = PcoaWorksheetContract.Project(result, "vectors", flags:=SpreadsheetCellValue.BooleanCell(False),
                                                     descriptors:=Block(descriptors))
        Assert.AreEqual(1.0, Math.Abs(CDbl(vectors(1, 2))), 1.0E-12)

        data.Rows(2)(511) = SpreadsheetCellValue.ErrorCell("#REF!", "23")
        Dim problem = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() PcoaApplicationService.Fit(data, options))
        Assert.AreEqual(512, problem.Report.Issues.Single().SelectedColumn)
        StringAssert.Contains(problem.Message, "#REF!")
    End Sub

    Private Shared Function Block(values As Object(,)) As SpreadsheetRangeData
        Dim range As New SpreadsheetRangeData With {.RowCount = values.GetLength(0),
            .ColumnCount = values.GetLength(1), .StartRow = 7, .StartColumn = 4}
        For i = 0 To range.RowCount - 1
            Dim row As New List(Of SpreadsheetCellValue)
            For j = 0 To range.ColumnCount - 1
                Dim value = values(i, j)
                If value Is Nothing Then
                    row.Add(SpreadsheetCellValue.BlankCell())
                ElseIf TypeOf value Is String Then
                    row.Add(SpreadsheetCellValue.TextCell(CStr(value)))
                ElseIf TypeOf value Is Boolean Then
                    row.Add(SpreadsheetCellValue.BooleanCell(CBool(value)))
                Else
                    row.Add(SpreadsheetCellValue.NumberCell(CDbl(value)))
                End If
            Next
            range.Rows.Add(row)
        Next
        Return range
    End Function
End Class
