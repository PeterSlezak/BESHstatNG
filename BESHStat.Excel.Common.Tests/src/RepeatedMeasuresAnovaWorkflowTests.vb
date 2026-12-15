Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class RepeatedMeasuresAnovaWorkflowTests
    Private Shared ReadOnly OrdinaryValues As Double(,) = {{2, 5, 4}, {7, 10, 5}, {4, 3, 7}, {5, 9, 10}, {2, 7, 9}, {6, 6, 8}}

    <TestMethod>
    Public Sub OptionsStartAtShippingDefaultsAndCheckAlpha()
        Dim defaults As New RepeatedMeasuresAnovaAnalysisOptions()
        Assert.AreEqual(0.05R, defaults.Alpha)
        Assert.IsTrue(defaults.Mauchly AndAlso defaults.GreenhouseGeisser AndAlso defaults.HuynhFeldt)
        Assert.IsTrue(defaults.Tukey AndAlso defaults.IncludeDescriptive AndAlso defaults.IncludeBoxPlot)
        Assert.AreEqual(0.00001R, New RepeatedMeasuresAnovaAnalysisOptions(alpha:=0.00001R).Alpha)
        For Each invalid In {0.0R, 1.0R, -0.5R, Double.NaN, Double.PositiveInfinity, Double.NegativeInfinity}
            Assert.ThrowsException(Of ArgumentOutOfRangeException)(
                Sub()
                    Dim unused As New RepeatedMeasuresAnovaAnalysisOptions(alpha:=invalid)
                End Sub)
        Next
    End Sub

    <TestMethod>
    Public Sub ReportAndBoxUseTheIdenticalAdmittedMatrix()
        ' The ordinary and missing-case fixtures have independent R and Python references.
        Dim raw = BlockedSubjectPreparationTests.Range(New Object(,) {
            {"Before", "Week 1", "Week 2"}, {2, 5, 4}, {7, 10, 5}, {9, Nothing, 8}, {4, 3, 7},
            {5, 9, 10}, {Nothing, 3, 9}, {2, 7, 9}, {6, 6, 8}}, 5, 4)
        raw.Address = "D5:F13"
        Dim parsed = BlockedSubjectInputAdapter.PrepareWide(raw,
            New SpreadsheetBlockParseOptions With {.Header = SpreadsheetHeaderMode.Required},
            New BlockedSubjectOptions(BlockedSubjectMissingPolicy.SkipIncompleteBlocks))
        Assert.IsTrue(parsed.Success)
        Dim input = parsed.Data
        Dim options As New RepeatedMeasuresAnovaAnalysisOptions(alpha:=0.10R, huynhFeldt:=False)
        Dim result = RepeatedMeasuresAnovaApplicationService.Run(input, options)
        Assert.AreSame(input, result.Input)
        Assert.AreSame(options, result.Options)
        CollectionAssert.AreEqual(OrdinaryValues.Cast(Of Double)().ToArray(), input.CompleteMatrix().Cast(Of Double)().ToArray())
        CollectionAssert.AreEqual(New Integer() {2, 5}, input.ExcludedSubjects.ToArray())
        Dim model = result.Tables(0).Model
        Assert.AreEqual(27.4444444444444R, CDbl(Body(model, 0, 0)), 1.0E-10R)
        Assert.AreEqual(2, CInt(Body(model, 0, 1)))
        Assert.AreEqual(10, CInt(Body(model, 2, 1)))
        Assert.AreEqual(3.3288409703504054R, CDbl(Body(model, 0, 3)), 1.0E-10R)
        Assert.AreEqual(0.0779699350829341R, CDbl(Body(model, 0, 4)), 1.0E-10R)
        Assert.AreEqual(0.0862420974038378R, CDbl(Body(model, 0, 6)), 1.0E-9R)
        Assert.IsTrue(result.Availability.Omnibus)
        Assert.IsTrue(result.Availability.GreenhouseGeisser.Value)
        Assert.IsTrue(result.Availability.Mauchly.Value)
        Assert.IsFalse(result.Availability.HuynhFeldt.HasValue)
        Dim legacy = BlockedSubjectReportPolicy.Repeated(input,
            New RepeatedAnovaWorkflowOptions(0.10R, greenhouseGeisser:=True, tukey:=True, mauchly:=True, descriptive:=True)).Report
        Assert.AreEqual(legacy.Tables.Count + 1, result.Tables.Count)
        For index = 0 To legacy.Tables.Count - 1
            EqualModels(legacy.Tables(index).Artifact.Model, result.Tables(index).Model, typedProbabilities:=index = 1 OrElse index = 2)
        Next
        Dim plot = result.Plots.Single().Data
        CollectionAssert.AreEqual(input.TreatmentNames.ToArray(), plot.BoxPlot.Labels)
        CollectionAssert.AreEqual(New Integer() {6, 7, 9, 10, 12, 13},
            plot.Sources.Where(Function(item) item.GroupIndex = 0).Select(Function(item) item.WorksheetRow).ToArray())
        For treatment = 0 To input.TreatmentNames.Count - 1
            Dim groupIndex = treatment
            CollectionAssert.AreEqual(Enumerable.Range(0, 6).Select(Function(row) OrdinaryValues(row, groupIndex)).ToArray(),
                plot.BoxPlot.Groups(treatment).Aggregate.RawValues)
            Assert.IsTrue(plot.Sources.Where(Function(item) item.GroupIndex = groupIndex).
                All(Function(item) item.WorksheetColumn = 4 + groupIndex AndAlso item.Address = "D5:F13"))
        Next
    End Sub

    <TestMethod>
    Public Sub RequestedSupplementsAreIndependentAcrossAllCombinations()
        Dim input = BlockedSubjectInputAdapter.FromComplete(OrdinaryValues, {"Before", "Week 1", "Week 2"})
        For flags = 0 To 63
            Dim options As New RepeatedMeasuresAnovaAnalysisOptions(0.10R,
                mauchly:=(flags And 1) <> 0, greenhouseGeisser:=(flags And 2) <> 0,
                huynhFeldt:=(flags And 4) <> 0, tukey:=(flags And 8) <> 0,
                includeDescriptive:=(flags And 16) <> 0, includeBoxPlot:=(flags And 32) <> 0)
            Dim result = RepeatedMeasuresAnovaApplicationService.Run(input, options)
            Dim expectedTables = 1 + If(options.Mauchly, 1, 0) + If(options.Tukey, 2, 0) +
                If(options.IncludeDescriptive, 1, 0) + If(options.IncludeBoxPlot, 1, 0)
            Assert.AreEqual(expectedTables, result.Tables.Count, flags.ToString())
            Assert.AreEqual(If(options.IncludeBoxPlot, 1, 0), result.Plots.Count, flags.ToString())
            Assert.AreEqual(6 + If(options.GreenhouseGeisser, 2, 0) + If(options.HuynhFeldt, 2, 0), result.Tables(0).ColumnCount)
            Assert.AreEqual(options.Mauchly, result.Availability.Mauchly.HasValue)
            Assert.AreEqual(options.GreenhouseGeisser, result.Availability.GreenhouseGeisser.HasValue)
            Assert.AreEqual(options.HuynhFeldt, result.Availability.HuynhFeldt.HasValue)
        Next
    End Sub

    <TestMethod>
    Public Sub PendingHuynhFeldtAndZeroResidualResultsHaveNoProbabilityRole()
        ' Retain the held execution identity. The independently confirmed positive correction
        ' supersedes the pending mask, while the additive boundary remains unavailable.
        Dim ordinary = BlockedSubjectInputAdapter.FromComplete(OrdinaryValues, {"Before", "Week 1", "Week 2"})
        Dim options As New RepeatedMeasuresAnovaAnalysisOptions(0.05R, mauchly:=False, tukey:=False,
            includeDescriptive:=False, includeBoxPlot:=False)
        Dim report = RepeatedMeasuresAnovaApplicationService.Run(ordinary, options)
        Dim table = report.Tables(0).Model
        Assert.IsTrue(report.Availability.HuynhFeldt.Value)
        Assert.IsTrue(report.Availability.GreenhouseGeisser.Value)
        Assert.AreEqual(1.3666200549584566R, CDbl(Body(table, 0, 7)), 1.0E-10R)
        Assert.AreEqual(0.07796993508293402R, CDbl(Body(table, 0, 8)), 1.0E-12R)
        Assert.IsTrue(table.PvalueCells.Any(Function(cell) cell.BodyColumn = 9))
        Assert.IsFalse(report.Warnings.Any(Function(issue) issue.FieldPath = "huynh-feldt"))
        Dim legacy = BlockedSubjectReportPolicy.Repeated(ordinary,
            New RepeatedAnovaWorkflowOptions(greenhouseGeisser:=True, huynhFeldt:=True)).Report.Tables(0).Artifact.Model
        Assert.AreEqual(1.3666200549584566R, CDbl(Body(legacy, 0, 7)), 1.0E-10R)
        Assert.AreEqual(0.07796993508293402R, CDbl(Body(legacy, 0, 8)), 1.0E-12R)

        Dim additive = BlockedSubjectInputAdapter.FromComplete(
            New Double(,) {{3, 13, 23}, {4, 14, 24}, {5, 15, 25}, {6, 16, 26}}, {"Before", "Week 1", "Week 2"})
        Dim unavailable = RepeatedMeasuresAnovaApplicationService.Run(additive, options)
        Dim additiveTable = unavailable.Tables(0).Model
        Assert.IsFalse(unavailable.Availability.Omnibus)
        Assert.AreEqual(800.0R, CDbl(Body(additiveTable, 0, 0)), 0.0R)
        Assert.AreEqual(15.0R, CDbl(Body(additiveTable, 1, 0)), 0.0R)
        Assert.AreEqual(0.0R, CDbl(Body(additiveTable, 2, 2)), 0.0R)
        Assert.AreEqual(815.0R, CDbl(Body(additiveTable, 3, 0)), 0.0R)
        Assert.IsNull(Body(additiveTable, 0, 3))
        Assert.IsNull(Body(additiveTable, 0, 4))
        Assert.AreEqual(0, additiveTable.PvalueCells.Count)
        Assert.AreEqual(0, additiveTable.PvalueColumns.Count)
    End Sub

    <TestMethod>
    Public Sub CorrectedZeroTailIsUnavailableWhileItsEpsilonIsRetained()
        ' The held zero-tail diagnostic was superseded by independently evaluated positive tails.
        Dim matrix(23, 2) As Double
        For row = 0 To 23
            For treatment = 0 To 2
                matrix(row, treatment) = OrdinaryValues(row Mod 6, treatment) + 50 * treatment
            Next
        Next
        Dim input = BlockedSubjectInputAdapter.FromComplete(matrix, {"Before", "Week 1", "Week 2"})
        Dim result = RepeatedMeasuresAnovaApplicationService.Run(input,
            New RepeatedMeasuresAnovaAnalysisOptions(mauchly:=False, tukey:=False, includeDescriptive:=False, includeBoxPlot:=False))
        Dim table = result.Tables(0).Model
        Assert.IsTrue(result.Availability.Omnibus)
        Assert.IsTrue(result.Availability.GreenhouseGeisser.Value)
        Assert.IsTrue(result.Availability.HuynhFeldt.Value)
        Assert.AreEqual(0.8969294530099441R, CDbl(Body(table, 0, 5)), 1.0E-10R)
        Assert.AreEqual(0.9679416345138606R, CDbl(Body(table, 0, 7)), 1.0E-10R)
        Dim gg = CDbl(Body(table, 0, 6)), hf = CDbl(Body(table, 0, 8))
        Assert.IsTrue(gg > 0.0R)
        Assert.IsTrue(hf > 0.0R)
        Assert.AreEqual(1.0R, gg / 1.90320373445E-60R, 1.0E-8R)
        Assert.AreEqual(1.0R, hf / 4.77267225691E-65R, 1.0E-8R)
        Assert.IsFalse(result.Warnings.Any(Function(warning) warning.FieldPath = "greenhouse-geisser" OrElse warning.FieldPath = "huynh-feldt"))
    End Sub

    <TestMethod>
    Public Sub TukeyKeepsValidComparisonsAndBlankRolesForUndefinedRows()
        Dim input = BlockedSubjectInputAdapter.FromComplete(
            New Double(,) {{1, 11, 3}, {2, 12, 8}, {3, 13, 1}, {4, 14, 9}, {5, 15, 4}, {6, 16, 5}},
            {"Before", "Week 1", "Week 2"})
        Dim options As New RepeatedMeasuresAnovaAnalysisOptions(0.10R, mauchly:=False, greenhouseGeisser:=False,
            huynhFeldt:=False, includeDescriptive:=False, includeBoxPlot:=False)
        Dim result = RepeatedMeasuresAnovaApplicationService.Run(input, options)
        Dim legacy = BlockedSubjectReportPolicy.Repeated(input, New RepeatedAnovaWorkflowOptions(0.10R, tukey:=True)).Report
        Dim legacyPaired = legacy.Tables(1).Artifact.Model
        Dim paired = result.Tables(1).Model
        Assert.AreEqual("-10", CStr(Body(legacyPaired, 0, 1)))
        Assert.IsNull(Body(legacyPaired, 0, 2))
        Assert.IsNull(Body(legacyPaired, 0, 3))
        Assert.AreEqual(Body(legacyPaired, 0, 0), Body(paired, 0, 0))
        EqualModels(legacyPaired, paired, typedProbabilities:=True)
        CollectionAssert.AreEqual(New Integer() {2, 3}, paired.PvalueCells.Select(Function(cell) cell.BodyRow).ToArray())
        Assert.IsTrue(paired.PvalueCells.All(Function(cell) cell.BodyColumn = 4))
        Assert.AreEqual(0, paired.PvalueColumns.Count)
        Assert.IsTrue(result.Warnings.Any(Function(warning) warning.FieldPath = "tukey.difference-specific"))
        EqualModels(legacy.Tables(2).Artifact.Model, result.Tables(2).Model, typedProbabilities:=True)

        Dim additive = BlockedSubjectInputAdapter.FromComplete(
            New Double(,) {{3, 13, 23}, {4, 14, 24}, {5, 15, 25}, {6, 16, 26}}, {"Before", "Week 1", "Week 2"})
        Dim unavailable = RepeatedMeasuresAnovaApplicationService.Run(additive, options)
        For index = 1 To 2
            Dim table = unavailable.Tables(index).Model
            Assert.AreEqual(0, table.PvalueCells.Count)
            Assert.AreEqual(0, table.PvalueColumns.Count)
            Assert.IsNotNull(Body(table, 0, 0))
            Assert.AreEqual("-10", CStr(Body(table, 0, 1)))
            Assert.IsNull(Body(table, 0, 2))
            Assert.IsNull(Body(table, 0, 3))
        Next
        Assert.IsTrue(unavailable.Warnings.Any(Function(warning) warning.FieldPath = "tukey.pooled"))
    End Sub

    <TestMethod>
    Public Sub TwoVisitMauchlyIsUnavailableAndDoesNotMaskPairedInference()
        Dim input = BlockedSubjectInputAdapter.FromComplete(New Double(,) {{2, 3}, {4, 4}, {6, 9}, {9, 8}}, {"Before", "After"})
        Dim result = RepeatedMeasuresAnovaApplicationService.Run(input,
            New RepeatedMeasuresAnovaAnalysisOptions(greenhouseGeisser:=False, huynhFeldt:=False,
                tukey:=False, includeDescriptive:=False, includeBoxPlot:=False))
        Assert.IsTrue(result.Availability.Omnibus)
        Assert.IsFalse(result.Availability.Mauchly.Value)
        StringAssert.Contains(CStr(Body(result.Tables(1).Model, 0, 1)), "Automatic with two treatments")
        Assert.IsNull(Body(result.Tables(1).Model, 1, 1))
        Assert.AreEqual(0, result.Tables(1).Model.PvalueCells.Count)
    End Sub

    <TestMethod>
    Public Sub SphericalCorrectionUsesUnitEpsilonAtThePointZeroTwoDecision()
        Dim data = BlockedSubjectInputAdapter.FromComplete(
            New Double(,) {{1, 0, 2}, {1, 1, 1}, {-1, 2, 2}, {0, 2, 1}, {-1, 1, 3}, {0, 0, 3}}, {"A", "B", "C"})
        Dim options As New RepeatedMeasuresAnovaAnalysisOptions(0.02R, mauchly:=False, tukey:=False,
            includeDescriptive:=False, includeBoxPlot:=False)
        Dim model = RepeatedMeasuresAnovaApplicationService.Run(data, options).Tables(0).Model
        Assert.AreEqual(5.0R, CDbl(Body(model, 0, 3)), 1.0E-12R)
        Assert.AreEqual(5.0R / 3.0R, CDbl(Body(model, 0, 7)), 1.0E-12R)
        Assert.AreEqual(0.03125R, CDbl(Body(model, 0, 8)), 1.0E-12R)
        Assert.IsTrue(CDbl(Body(model, 0, 8)) > options.Alpha)
    End Sub

    <TestMethod>
    Public Sub TwoSubjectsAndTwoTreatmentsRetainBothCorrectionsWithUnitFactors()
        Dim data = BlockedSubjectInputAdapter.FromComplete(New Double(,) {{5, 3}, {8, 2}}, {"A", "B"})
        Dim result = RepeatedMeasuresAnovaApplicationService.Run(data,
            New RepeatedMeasuresAnovaAnalysisOptions(tukey:=False, includeDescriptive:=False, includeBoxPlot:=False))
        Dim model = result.Tables(0).Model
        Assert.AreEqual(4.0R, CDbl(Body(model, 0, 3)), 1.0E-12R)
        Assert.AreEqual(0.2951672353008665R, CDbl(Body(model, 0, 4)), 1.0E-12R)
        Assert.AreEqual(CDbl(Body(model, 0, 4)), CDbl(Body(model, 0, 6)), 1.0E-12R)
        Assert.AreEqual(CDbl(Body(model, 0, 4)), CDbl(Body(model, 0, 8)), 1.0E-12R)
        Assert.IsNull(Body(model, 0, 7))
        Assert.IsTrue(result.Availability.GreenhouseGeisser.Value)
        Assert.IsTrue(result.Availability.HuynhFeldt.Value)
        Assert.IsFalse(result.Availability.Mauchly.Value)
    End Sub

    <TestMethod>
    Public Sub CenteredResidualRecoveryDistinguishesTinyVarianceAndInsufficientSubjects()
        Dim nearAdditive = BlockedSubjectInputAdapter.FromComplete(
            New Double(,) {{1, 11, 21}, {2, 12, 22}, {3, 13, 23}, {4, 14, 24 + Math.Pow(2.0R, -26)}}, {"A", "B", "C"})
        Dim options As New RepeatedMeasuresAnovaAnalysisOptions(mauchly:=False, tukey:=False,
            includeDescriptive:=False, includeBoxPlot:=False)
        Dim positive = RepeatedMeasuresAnovaApplicationService.Run(nearAdditive, options)
        Assert.IsTrue(positive.Availability.Omnibus)
        Dim table = positive.Tables(0).Model
        Assert.AreEqual(1.0R, CDbl(Body(table, 2, 0)) / Math.Pow(2.0R, -53), 1.0E-12R)
        Assert.AreEqual(0.5R, CDbl(Body(table, 0, 5)), 1.0E-12R)
        Assert.AreEqual(0.5R, CDbl(Body(table, 0, 7)), 1.0E-12R)
        Assert.AreEqual(1.0R, CDbl(Body(table, 0, 6)) / 2.1941647207338518E-29R, 1.0E-10R)
        Assert.AreEqual(1.0R, CDbl(Body(table, 0, 8)) / 2.1941647207338518E-29R, 1.0E-10R)

        Dim raw = BlockedSubjectPreparationTests.Range(New Object(,) {{Nothing, 2, 3}, {3, 2, 1}, {3, Nothing, 2}}, 5, 4)
        Dim prepared = BlockedSubjectInputAdapter.PrepareWide(raw, New SpreadsheetBlockParseOptions(),
            New BlockedSubjectOptions(BlockedSubjectMissingPolicy.SkipIncompleteBlocks)).Data
        Dim one = RepeatedMeasuresAnovaApplicationService.Run(prepared,
            New RepeatedMeasuresAnovaAnalysisOptions(includeBoxPlot:=False))
        CollectionAssert.AreEqual(New Integer() {1}, one.Input.IncludedSubjects.ToArray())
        Assert.IsFalse(one.Availability.Omnibus)
        Assert.AreEqual(5, one.Tables.Count)
        Assert.AreEqual(0, one.Tables(0).Model.PvalueCells.Count)
        Assert.IsTrue(one.Warnings.Any(Function(issue) issue.Message.Contains("at least two complete subjects")))
        Assert.AreEqual("2", CStr(Body(one.Tables(1).Model, 1, 1)))
    End Sub

    <TestMethod>
    Public Sub LongBoxPlotUsesEachAdmittedResponseCoordinateAndChecksCancellation()
        Dim input = BlockedSubjectPreparationTests.PrepareLong().Data
        Dim options As New RepeatedMeasuresAnovaAnalysisOptions(mauchly:=False, greenhouseGeisser:=False,
            huynhFeldt:=False, tukey:=False, includeDescriptive:=False)
        Dim result = RepeatedMeasuresAnovaApplicationService.Run(input, options)
        Dim plot = result.Plots.Single().Data
        CollectionAssert.AreEqual(New Integer() {11, 10, 17, 8},
            plot.Sources.Where(Function(item) item.GroupIndex = 0).Select(Function(item) item.WorksheetRow).ToArray())
        Assert.IsTrue(plot.Sources.All(Function(item) item.WorksheetColumn = 4))
        Using canceled As New CancellationTokenSource()
            canceled.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(
                Sub() RepeatedMeasuresAnovaApplicationService.Run(input, options, canceled.Token))
        End Using
    End Sub

    Private Shared Function Body(table As ResultTableOutputModel, row As Integer, column As Integer) As Object
        Return table.Values(table.TitleRows + table.HeaderTopRows + row, table.HeaderLeftColumns + column)
    End Function

    Private Shared Sub EqualModels(expected As ResultTableOutputModel, actual As ResultTableOutputModel,
                                   Optional typedProbabilities As Boolean = False)
        Assert.AreEqual(expected.HeaderTopRows, actual.HeaderTopRows)
        Assert.AreEqual(expected.FooterRows, actual.FooterRows)
        Assert.AreEqual(expected.RowCount, actual.RowCount)
        Assert.AreEqual(expected.ColumnCount, actual.ColumnCount)
        CollectionAssert.AreEqual(expected.PvalueColumns.ToArray(), actual.PvalueColumns.ToArray())
        CollectionAssert.AreEqual(expected.PvalueCells.ToArray(), actual.PvalueCells.ToArray())
        For row = 0 To expected.RowCount - 1
            For column = 0 To expected.ColumnCount - 1
                Dim original = expected.Values(row, column), observed = actual.Values(row, column)
                Dim bodyRow = row - expected.HeaderTopRows - expected.TitleRows + 1
                Dim bodyColumn = column - expected.HeaderLeftColumns + 1
                If typedProbabilities AndAlso expected.PvalueCells.Any(
                    Function(cell) cell.BodyRow = bodyRow AndAlso cell.BodyColumn = bodyColumn) Then
                    Assert.IsInstanceOfType(observed, GetType(Double))
                    Assert.AreEqual(CSng(original), CSng(observed))
                Else
                    Assert.AreEqual(original, observed)
                End If
            Next
        Next
    End Sub
End Class
