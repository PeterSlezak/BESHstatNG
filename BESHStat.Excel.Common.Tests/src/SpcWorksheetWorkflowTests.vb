Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core.StatisticalProcessControl
Imports BESHStatNG.Excel.Common

<TestClass>
Public Partial Class SpcWorksheetWorkflowTests
    <TestMethod>
    Public Sub SpcWorksheetShewhartWideStackedAndFrozenLimits()
        Dim options As New SpcWorksheetOptions With {.Chart = SpcChartType.XBarR, .LastPhaseIPoint = 3}
        Dim wide = SpcWorksheetApplicationService.Run(Range({{1.0, 2.0, 3.0}, {2.0, 3.0, 4.0}, {3.0, 4.0, 5.0}, {9.0, 10.0, 11.0}}), options)
        Dim stackedOptions = options.Copy()
        stackedOptions.Stacked = True
        stackedOptions.SubgroupColumn = 2
        stackedOptions.LabelColumn = 3
        Dim stacked = SpcWorksheetApplicationService.Run(Range({{1, "A", "duplicate"}, {2, "A", "duplicate"}, {3, "A", "duplicate"},
            {2, "B", "duplicate"}, {3, "B", "duplicate"}, {4, "B", "duplicate"}, {3, "C", "duplicate"}, {4, "C", "duplicate"},
            {5, "C", "duplicate"}, {9, "D", "duplicate"}, {10, "D", "duplicate"}, {11, "D", "duplicate"}}), stackedOptions)
        ' n=3 control-chart factors d2=1.693 and d3=.888, tabulated to three decimals.
        Const expectedLcl As Double = 0.953867917816
        Const expectedUcl As Double = 5.046132082184
        Const expectedRcl As Double = 5.147076196102
        For Each result In {wide, stacked}
            CollectionAssert.AreEqual({2.0, 3.0, 4.0, 10.0}, Values(result, "spc-panel-1", "statistic"))
            CollectionAssert.AreEqual({2.0, 2.0, 2.0, 2.0}, Values(result, "spc-panel-2", "statistic"))
            For i = 0 To 3
                Assert.AreEqual(3.0, Values(result, "spc-panel-1", "centre")(i), 0.000001)
                Assert.AreEqual(expectedLcl, Values(result, "spc-panel-1", "lcl")(i), 0.000001)
                Assert.AreEqual(expectedUcl, Values(result, "spc-panel-1", "ucl")(i), 0.000001)
                Assert.AreEqual(0.0, Values(result, "spc-panel-2", "lcl")(i), 0.000001)
                Assert.AreEqual(expectedRcl, Values(result, "spc-panel-2", "ucl")(i), 0.000001)
            Next
            Assert.AreEqual(4.0, Values(result, "spc-panel-1", "signals", horizontal:=True).Single())
            Assert.IsTrue(GetChart(result, "spc-panel-1").Series.Single(Function(series) series.Id = "statistic").Points.
                          Any(Function(point) point.X.GetValueOrDefault() = 3.5 AndAlso Not point.Y.HasValue))
        Next
        Dim data = Table(stacked, "spc-chart-data")
        Assert.AreEqual("10, 11, 12", Convert.ToString(data.ValueAt(2, 4), CultureInfo.InvariantCulture))
        Assert.AreEqual("duplicate", CStr(data.ValueAt(2, 5)))
        Dim changed = SpcWorksheetApplicationService.Run(Range({{1.0, 2.0, 3.0}, {2.0, 3.0, 4.0}, {3.0, 4.0, 5.0}, {99.0, 100.0, 101.0}}), options)
        CollectionAssert.AreEqual(Values(wide, "spc-panel-1", "ucl"), Values(changed, "spc-panel-1", "ucl"))
    End Sub

    <TestMethod>
    Public Sub SpcWorksheetExclusionsMissingRulesAndRowProvenance()
        Dim input = Range({{0, False, "initial", "I"}, {0, False, "initial", "I"}, {0, False, "initial", "I"},
            {99, True, "initial", "I"}, {Nothing, False, "monitor", "II"}, {3, False, "monitor", "II"}, {3.001, False, "monitor", "II"}})
        Dim options As New SpcWorksheetOptions With {
            .Missing = SpcMissingValuePolicy.OmitPoint, .ExclusionColumn = 2, .StageColumn = 3, .PhaseColumn = 4,
            .ParameterSource = SpcParameterSource.UseHistoricalParameters,
            .Historical = New SpcWorksheetHistory With {.Mean = 0, .Sigma = 1},
            .RulePreset = SpcRulePreset.Custom,
            .CustomRules = {
                New SpcWorksheetRule With {.Code = "U3", .Number = 1, .Kind = SpcRuleKind.BeyondSigma, .Sigma = 3},
                New SpcWorksheetRule With {.Code = "U3B", .Number = 2, .Kind = SpcRuleKind.BeyondSigma, .Sigma = 3}
            }}
        Dim document = SpcWorksheetApplicationService.Run(input, options)
        Dim chart = GetChart(document, "spc-panel-1")
        Dim plotted = chart.Series.Single(Function(series) series.Id = "statistic").Points
        Assert.IsTrue(plotted.Any(Function(point) point.X.GetValueOrDefault() = 4 AndAlso Not point.Y.HasValue))
        Assert.IsTrue(plotted.Any(Function(point) point.X.GetValueOrDefault() = 5 AndAlso Not point.Y.HasValue))
        Assert.AreEqual(13, chart.Series.Single(Function(series) series.Id = "excluded").Points.Single().SourceRow)
        Dim signal = chart.Series.Single(Function(series) series.Id = "signals").Points.Single()
        Assert.AreEqual(16, signal.SourceRow)
        Assert.AreEqual("R1,2", signal.Label)
        Assert.AreEqual(7.0, signal.X.Value)
        Dim rowMap = Table(document, "spc-source-rows")
        Assert.AreEqual(14, rowMap.ValueAt(6, 0))
        Assert.AreEqual(5, rowMap.ValueAt(6, 1))
        Assert.AreEqual(1, rowMap.ValueAt(6, 3))
    End Sub

    <TestMethod>
    Public Sub SpcWorksheetRunRuleStartsAgainAtStageBoundary()
        Dim data = Range({{0.25, "first"}, {0.25, "first"}, {0.25, "second"}, {0.25, "second"}, {0.25, "second"}})
        Dim options As New SpcWorksheetOptions With {.StageColumn = 2, .ParameterSource = SpcParameterSource.UseHistoricalParameters,
            .Historical = New SpcWorksheetHistory With {.Mean = 0, .Sigma = 1}, .RulePreset = SpcRulePreset.Custom,
            .CustomRules = {New SpcWorksheetRule With {.Code = "RUN", .Number = 1, .Kind = SpcRuleKind.RunOnOneSide, .Window = 3, .MinimumPoints = 3}}}
        Dim output = SpcWorksheetApplicationService.Run(data, options)
        CollectionAssert.AreEqual({5.0}, Values(output, "spc-panel-1", "signals", horizontal:=True))
        Dim boundaries = Table(output, "spc-plot-stages")
        Assert.AreEqual(2, boundaries.ValueAt(2, 0))
        Assert.AreEqual(3, boundaries.ValueAt(2, 1))
        Assert.AreEqual(2.5, boundaries.ValueAt(2, 2))
    End Sub

    <TestMethod>
    Public Sub SpcWorksheetManualStageUsesReferenceAndStageSpecificHistory()
        Dim data = Range({{0.0}, {1.0}, {7.0}, {8.0}, {11.0}, {12.0}})
        Dim options As New SpcWorksheetOptions With {.ParameterSource = SpcParameterSource.DefinedByStage,
            .StageDefinitions = {
                New SpcWorksheetStage With {.StageId = "baseline", .FirstPoint = 1, .LastPoint = 2,
                    .LimitMode = SpcStageLimitMode.UseHistoricalParameters},
                New SpcWorksheetStage With {.StageId = "monitor", .FirstPoint = 3, .LastPoint = 4, .Phase = SpcPhase.PhaseII,
                    .LimitMode = SpcStageLimitMode.UseReferenceStage, .ReferenceStageId = "baseline"},
                New SpcWorksheetStage With {.StageId = "new-spec", .FirstPoint = 5, .LastPoint = 6, .Phase = SpcPhase.PhaseII,
                    .LimitMode = SpcStageLimitMode.UseHistoricalParameters}},
            .HistoricalStages = {
                New SpcWorksheetHistory With {.StageId = "baseline", .Mean = 0, .Sigma = 1},
                New SpcWorksheetHistory With {.StageId = "new-spec", .Mean = 10, .Sigma = 2}}}
        Dim output = SpcWorksheetApplicationService.Run(data, options)
        CollectionAssert.AreEqual({0.0, 0.0, 0.0, 0.0, 10.0, 10.0}, Values(output, "spc-panel-1", "centre"))
        CollectionAssert.AreEqual({3.0, 3.0, 3.0, 3.0, 16.0, 16.0}, Values(output, "spc-panel-1", "ucl"))
        options.HistoricalStages(1).StageId = "typo"
        Assert.AreEqual("spc-history-stage", SpcWorksheetApplicationService.Validate(data, options).Issues.Single().Code)
    End Sub

    <TestMethod>
    Public Sub SpcWorksheetValidationNativeErrorRolesAndCancellation()
        Dim options As New SpcWorksheetOptions With {.Culture = "sk"}
        Dim data = Range({{1.0}, {SpreadsheetCellValue.ErrorCell("#N/A", "native-code")}, {2.0}})
        Dim rejected = SpcWorksheetApplicationService.Validate(data, options)
        Dim issue = rejected.Issues.Single()
        Assert.AreEqual("spc-native-error", issue.Code)
        Assert.AreEqual(11, issue.WorksheetRow)
        StringAssert.Contains(issue.Message, "native-code")
        StringAssert.Contains(issue.Message, "Vyriešte")
        options.LabelColumn = 1
        options.MeasurementColumns = {1}
        Assert.AreEqual("spc-column-role", SpcWorksheetApplicationService.Validate(data, options).Issues.Single().Code)
        Assert.ThrowsException(Of OperationCanceledException)(
            Sub() SpcWorksheetApplicationService.Run(data, options, New CancellationToken(True)))
    End Sub

    Private Shared Function Range(data As Object(,)) As SpreadsheetRangeData
        Dim result As New SpreadsheetRangeData With {.WorksheetName = "Process", .StartRow = 9, .StartColumn = 4,
            .WorkbookName = "Fixture", .WorksheetId = "fixture-sheet", .WorkbookId = "fixture-book",
            .RowCount = data.GetLength(0) + 1, .ColumnCount = data.GetLength(1)}
        result.Address = $"D9:{ChrW(AscW("D"c) + result.ColumnCount - 1)}{result.RowCount + 8}"
        result.Rows.Add(Enumerable.Range(1, result.ColumnCount).Select(Function(i) SpreadsheetCellValue.TextCell($"V{i}")).ToList())
        For row = 0 To data.GetUpperBound(0)
            Dim cells As New List(Of SpreadsheetCellValue)
            For column = 0 To data.GetUpperBound(1)
                Dim value = data(row, column)
                If value Is Nothing Then
                    cells.Add(SpreadsheetCellValue.BlankCell())
                ElseIf TypeOf value Is SpreadsheetCellValue Then
                    cells.Add(DirectCast(value, SpreadsheetCellValue))
                ElseIf TypeOf value Is String Then
                    cells.Add(SpreadsheetCellValue.TextCell(CStr(value)))
                ElseIf TypeOf value Is Boolean Then
                    cells.Add(SpreadsheetCellValue.BooleanCell(CBool(value)))
                Else
                    cells.Add(SpreadsheetCellValue.NumberCell(Convert.ToDouble(value, CultureInfo.InvariantCulture)))
                End If
            Next
            result.Rows.Add(cells)
        Next
        Return result
    End Function

    Private Shared Function Values(document As OutputDocument, id As String, channel As String,
                                   Optional horizontal As Boolean = False) As Double()
        Return GetChart(document, id).Series.Single(Function(series) series.Id = channel).Points.
            Where(Function(point) point.Y.HasValue).Select(Function(point) If(horizontal, point.X.Value, point.Y.Value)).ToArray()
    End Function

    Private Shared Function GetChart(document As OutputDocument, id As String) As ChartDescription
        Dim plot = DirectCast(document.Artifacts.Single(Function(artifact) artifact.Id = id), OutputPlotArtifact)
        Assert.IsNotNull(plot.Data.PreparedXY, plot.Data.TransportDiagnostic)
        Return plot.Data.PreparedXY
    End Function

    Private Shared Function Table(document As OutputDocument, id As String) As OutputTableArtifact
        Return DirectCast(document.Artifacts.Single(Function(artifact) artifact.Id = id), OutputTableArtifact)
    End Function

    Private Shared Function NamedValue(table As OutputTableArtifact, name As String, Optional column As Integer = 1) As Double
        For row = 2 To table.RowCount - 1
            If Convert.ToString(table.ValueAt(row, 0), CultureInfo.InvariantCulture) = name Then
                Return Convert.ToDouble(table.ValueAt(row, column), CultureInfo.InvariantCulture)
            End If
        Next
        Assert.Fail("Missing table row " & name)
        Return Double.NaN
    End Function
End Class
