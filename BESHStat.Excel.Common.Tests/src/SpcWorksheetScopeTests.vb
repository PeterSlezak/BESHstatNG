Option Explicit On
Option Strict On

Imports System.Linq
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core.StatisticalProcessControl
Imports BESHStatNG.Excel.Common

Public Partial Class SpcWorksheetWorkflowTests
    <TestMethod>
    Public Sub MixedPointScopesPreserveWideAndStackedLimitsSignalsAndCapability()
        Dim wide = Range({{0, 2, Nothing, Nothing, "I"}, {20, 22, "estimation", "Sensor A", "I"},
            {2, 4, "rules", "Calibration", "I"}, {-20, -18, "both", "Shutdown", "I"}, {9, 11, Nothing, Nothing, "II"}})
        Dim options As New SpcWorksheetOptions With {.Chart = SpcChartType.XBarR, .ExclusionScopeColumn = 3,
            .ExclusionReasonColumn = 4, .PhaseColumn = 5, .IncludeCapability = True, .LowerSpecification = -5, .UpperSpecification = 10}
        Dim stacked = Range({{0, "A", Nothing, Nothing, "I"}, {2, "A", Nothing, Nothing, "I"},
            {20, "B", "odhad", "Sensor A", "I"}, {22, "B", Nothing, Nothing, "I"},
            {2, "C", "pravidlá", "Calibration", "I"}, {4, "C", "rules", Nothing, "I"},
            {-20, "D", "oboje", "Shutdown", "I"}, {-18, "D", Nothing, Nothing, "I"},
            {9, "E", Nothing, Nothing, "II"}, {11, "E", Nothing, Nothing, "II"}})
        Dim stackedOptions = options.Copy()
        stackedOptions.Stacked = True
        stackedOptions.SubgroupColumn = 2
        Dim results = {SpcWorksheetApplicationService.Run(wide, options), SpcWorksheetApplicationService.Run(stacked, stackedOptions)}
        ' Phase I estimation keeps A and rule-only C. Their means are 1 and 3, and both ranges are 2.
        ' The n=2 factor d2=1.128 implies a 3-sigma X-bar limit of 2 ± 6/(1.128*sqrt(2)).
        Dim width = 6.0 / (1.128 * Math.Sqrt(2.0))
        For Each output In results
            CollectionAssert.AreEqual({1.0, 10.0}, Values(output, "spc-panel-1", "statistic"))
            CollectionAssert.AreEqual({21.0, 3.0, -19.0}, Values(output, "spc-panel-1", "excluded"))
            CollectionAssert.AreEqual({2.0, 5.0}, Values(output, "spc-panel-1", "signals", horizontal:=True))
            For i = 0 To 4
                Assert.AreEqual(2.0, Values(output, "spc-panel-1", "centre")(i), 1.0E-12)
                Assert.AreEqual(2.0 - width, Values(output, "spc-panel-1", "lcl")(i), 1.0E-10)
                Assert.AreEqual(2.0 + width, Values(output, "spc-panel-1", "ucl")(i), 1.0E-10)
            Next
            Assert.AreEqual(4.0, NamedValue(Table(output, "spc-capability"), "Measurements"))
            Assert.AreEqual(2.0, NamedValue(Table(output, "spc-capability"), "Process mean"))
            Dim audit = Table(output, "spc-exclusion-scopes")
            Assert.AreEqual("Parameter estimation", audit.ValueAt(2, 5))
            Assert.AreEqual("Rule evaluation", audit.ValueAt(3, 5))
            Assert.AreEqual("Estimation and rules", audit.ValueAt(4, 5))
            Assert.AreEqual("Sensor A", audit.ValueAt(2, 6))
            Assert.AreEqual("I", audit.ValueAt(2, 4))
            Assert.AreEqual("Parameter estimation · Sensor A", GetChart(output, "spc-panel-1").Series.
                Single(Function(series) series.Id = "excluded").Points(0).Label)
        Next
        Assert.AreEqual("11", Table(results(0), "spc-exclusion-scopes").ValueAt(2, 2))
        Assert.AreEqual("12, 13", Table(results(1), "spc-exclusion-scopes").ValueAt(2, 2))
        Assert.AreEqual("B", Table(results(1), "spc-exclusion-scopes").ValueAt(2, 1))
    End Sub

    <TestMethod>
    Public Sub ExplicitScopeOverridesDefaultAndRejectsConflictingSubgroupCells()
        Dim options As New SpcWorksheetOptions With {.Chart = SpcChartType.XBar, .Stacked = True,
            .ExclusionColumn = 3, .ExclusionScopeColumn = 4, .ExclusionScope = SpcExclusionScope.RuleEvaluation,
            .SubgroupColumn = 2, .Culture = "sk"}
        Dim data = Range({{1, "A", Nothing, "odhad"}, {2, "A", True, Nothing},
            {1, "B", True, Nothing}, {2, "B", False, Nothing}, {2, "C", Nothing, Nothing}, {3, "C", Nothing, Nothing},
            {3, "D", Nothing, Nothing}, {4, "D", Nothing, Nothing}})
        Dim audit = Table(SpcWorksheetApplicationService.Run(data, options), "spc-exclusion-scopes")
        Assert.AreEqual("Odhad parametrov", audit.ValueAt(2, 5))
        Assert.AreEqual("Vyhodnotenie pravidiel", audit.ValueAt(3, 5))

        data.Rows(2)(3) = SpreadsheetCellValue.TextCell("rules")
        Dim conflict = SpcWorksheetApplicationService.Validate(data, options).Issues.Single()
        Assert.AreEqual("spc-exclusion-scope-conflict", conflict.Code)
        Assert.AreEqual(11, conflict.WorksheetRow)
        Assert.AreEqual(7, conflict.WorksheetColumn)
        StringAssert.Contains(conflict.Message, "Riadok hárka 11, stĺpec 7")

        data.Rows(2)(3) = SpreadsheetCellValue.BlankCell()
        data.Rows(2)(2) = SpreadsheetCellValue.BooleanCell(False)
        conflict = SpcWorksheetApplicationService.Validate(data, options).Issues.Single()
        Assert.AreEqual("spc-exclusion-indicator-conflict", conflict.Code)
        Assert.AreEqual(11, conflict.WorksheetRow)
        Assert.AreEqual(6, conflict.WorksheetColumn)

        data.Rows(2)(3) = SpreadsheetCellValue.NumberCell(2)
        conflict = SpcWorksheetApplicationService.Validate(data, options).Issues.Single()
        Assert.AreEqual("spc-exclusion-scope", conflict.Code)
        Assert.AreEqual(7, conflict.WorksheetColumn)
    End Sub

    <TestMethod>
    Public Sub MultivariateMixedScopesPreserveHistoricalStatisticAndSignalEligibility()
        Dim options As New SpcWorksheetOptions(True) With {.ExclusionScopeColumn = 3, .ExclusionReasonColumn = 4, .PhaseColumn = 5,
            .ParameterSource = SpcParameterSource.UseHistoricalParameters, .HistoricalMean = {0, 0},
            .HistoricalCovariance = {New Double() {1, 0}, New Double() {0, 1}}, .ControlAlpha = 0.2}
        Dim data = Range({{0, 0, Nothing, Nothing, "I"}, {1, 2, "estimation", "Test original", "I"},
            {1, 2, "rules", Nothing, "I"}, {1, 2, "both", Nothing, "I"}, {1, 2, Nothing, Nothing, "II"}})
        Dim output = SpcWorksheetApplicationService.Run(data, options)
        ' With identity covariance, x=(1,2) has T²=1²+2²=5 and exceeds -2 ln(0.10).
        CollectionAssert.AreEqual({0.0, 5.0}, Values(output, "spc-panel-1", "statistic"))
        CollectionAssert.AreEqual({5.0, 5.0, 5.0}, Values(output, "spc-panel-1", "excluded"))
        CollectionAssert.AreEqual({2.0, 5.0}, Values(output, "spc-panel-1", "signals", horizontal:=True))
        For Each limit In Values(output, "spc-panel-1", "ucl")
            Assert.AreEqual(-2 * Math.Log(0.1), limit, 1.0E-10)
        Next
        Dim audit = Table(output, "spc-exclusion-scopes")
        Assert.AreEqual("11", audit.ValueAt(2, 2))
        Assert.AreEqual("Test original", audit.ValueAt(2, 6))
        Dim diagnostics = Table(output, "spc-diagnostics-1")
        Dim total = Enumerable.Range(0, diagnostics.ColumnCount).
            Single(Function(column) Object.Equals(diagnostics.ValueAt(1, column), "Contribution Total"))
        For Each point In {2, 5}
            Dim row = Enumerable.Range(2, diagnostics.RowCount - 2).
                Single(Function(index) Object.Equals(diagnostics.ValueAt(index, 0), point))
            Assert.AreEqual(1.0, CDbl(diagnostics.ValueAt(row, total - 2)), 1.0E-12)
            Assert.AreEqual(4.0, CDbl(diagnostics.ValueAt(row, total - 1)), 1.0E-12)
            Assert.AreEqual(5.0, CDbl(diagnostics.ValueAt(row, total)), 1.0E-12)
        Next
    End Sub

    <TestMethod>
    Public Sub SlovakCapabilityAndTimeWeightedWarningsDescribeTheSameInputs()
        Dim options As New SpcWorksheetOptions With {.Culture = "sk", .IncludeCapability = True,
            .LowerSpecification = 0.0, .UpperSpecification = 10.0}
        Dim capability = SpcWorksheetApplicationService.Run(Range({{1.0}, {2.0}, {3.0}}), options)
        StringAssert.Contains(CStr(Table(capability, "spc-capability-warnings").ValueAt(3, 0)), "menej ako 50 konečných meraní")
        Dim ewma As New SpcWorksheetOptions With {.Chart = SpcChartType.Ewma, .Culture = "sk", .Lambda = 0.5,
            .Missing = SpcMissingValuePolicy.OmitPoint, .ParameterSource = SpcParameterSource.UseHistoricalParameters,
            .Historical = New SpcWorksheetHistory With {.Mean = 0, .Sigma = 1}}
        Dim result = SpcWorksheetApplicationService.Run(Range({{2.0}, {Nothing}, {4.0}}), ewma)
        CollectionAssert.AreEqual({1.0, 2.0}, Values(result, "spc-panel-1", "statistic"))
        Dim warnings = Table(result, "spc-summary-4")
        StringAssert.Contains(CStr(warnings.ValueAt(2, 2)), "Počet bodov grafu vynechaných pre chýbajúce hodnoty: 1")
    End Sub
End Class
