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

Public Partial Class SpcWorksheetWorkflowTests
    <TestMethod>
    Public Sub SpcWorksheetSequentialHistoricalFixture()
        Dim data = Range({{2.0}, {4.0}, {0.0}})
        Dim options As New SpcWorksheetOptions With {
            .Chart = SpcChartType.Ewma, .ParameterSource = SpcParameterSource.UseHistoricalParameters,
            .Historical = New SpcWorksheetHistory With {.Mean = 0, .Sigma = 1}, .Lambda = 0.5}
        Dim output = SpcWorksheetApplicationService.Run(data, options)
        CollectionAssert.AreEqual({1.0, 2.5, 1.25}, Values(output, "spc-panel-1", "statistic"))
        options.Chart = SpcChartType.Cusum
        output = SpcWorksheetApplicationService.Run(data, options)
        CollectionAssert.AreEqual({1.5, 5.0, 4.5}, Values(output, "spc-panel-1", "statistic"))
        CollectionAssert.AreEqual({0.0, 0.0, 0.0}, Values(output, "spc-panel-2", "statistic"))
        Assert.IsFalse(GetChart(output, "spc-panel-1").Series.Any(Function(series) series.Id = "signals"))
        output = SpcWorksheetApplicationService.Run(Range({{2.0}, {4.001}, {0.0}}), options)
        Assert.AreEqual(2.0, Values(output, "spc-panel-1", "signals", horizontal:=True).Single())
        options.Chart = SpcChartType.MovingAverage
        options.MovingAverageSpan = 2
        output = SpcWorksheetApplicationService.Run(data, options)
        CollectionAssert.AreEqual({2.0, 3.0, 2.0}, Values(output, "spc-panel-1", "statistic"))
        options.SteadyState = True
        output = SpcWorksheetApplicationService.Run(data, options)
        CollectionAssert.AreEqual({3.0, 2.0}, Values(output, "spc-panel-1", "statistic"))
        CollectionAssert.AreEqual({2.0, 3.0}, Values(output, "spc-panel-1", "statistic", horizontal:=True))
    End Sub

    <TestMethod>
    Public Sub SpcWorksheetHistoricalHotellingSubgroupsAndRankRefusal()
        Dim data = Range({{1.0, 2.0, "II"}, {0.0, 0.0, "II"}, {2.0, 3.0, "II"}})
        Dim options As New SpcWorksheetOptions(True) With {
            .ParameterSource = SpcParameterSource.UseHistoricalParameters, .PhaseColumn = 3,
            .HistoricalMean = {0.0, 0.0}, .HistoricalCovariance = {New Double() {1, 0}, New Double() {0, 1}},
            .ControlAlpha = 0.05, .AllowPseudoInverse = False}
        Dim chart = SpcWorksheetApplicationService.Run(data, options)
        Assert.AreEqual(5.0, Values(chart, "spc-panel-1", "statistic")(0), 0.00000000001)
        ' Individual historical Hotelling allocates alpha/2 per tail, including when LCL is hidden.
        Assert.AreEqual(-2 * Math.Log(0.025), Values(chart, "spc-panel-1", "ucl")(0), 0.00000001)
        options.SubgroupColumn = 4
        Dim subgroup = Range({{0.0, 1.0, "II", "A"}, {2.0, 3.0, "II", "A"},
                              {1.0, 0.0, "II", "B"}, {3.0, 2.0, "II", "B"}})
        Dim grouped = SpcWorksheetApplicationService.Run(subgroup, options)
        CollectionAssert.AreEqual({10.0, 10.0}, Values(grouped, "spc-panel-1", "statistic"))
        Assert.AreEqual(-2 * Math.Log(0.05), Values(grouped, "spc-panel-1", "ucl")(0), 0.00000001)
        options.SubgroupColumn = 0
        options.HistoricalCovariance = {New Double() {1, 1}, New Double() {1, 1}}
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() SpcWorksheetApplicationService.Run(data, options))
    End Sub

    <TestMethod>
    Public Sub SpcWorksheetFittedHotellingHasDistinctPhaseThresholds()
        Dim input = Range({{0, 0}, {1, 0}, {0, 1}, {1, 1}, {2, 0}, {0, 2}, {2, 1}, {1, 2}, {3, 3}})
        Dim options As New SpcWorksheetOptions(True) With {.LastPhaseIPoint = 8, .ControlAlpha = 0.2}
        Dim output = SpcWorksheetApplicationService.Run(input, options)
        Dim upper = Values(output, "spc-panel-1", "ucl")
        ' With n=8 and p=2, Beta(1, 2.5) and F(2, 6) each have an elementary inverse CDF.
        Dim phaseOne = 49.0 / 8 * (1 - 0.1 ^ (1 / 2.5))
        Dim phaseTwo = 2.625 * 3 * (0.1 ^ (-1.0 / 3) - 1)
        For point = 0 To 7
            Assert.AreEqual(phaseOne, upper(point), 0.00000001)
        Next
        Assert.AreEqual(phaseTwo, upper(8), 0.00000001)
    End Sub
End Class
