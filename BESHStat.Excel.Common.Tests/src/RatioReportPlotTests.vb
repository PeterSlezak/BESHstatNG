Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class RatioReportPlotTests
    <DataTestMethod> <DataRow(True,False)> <DataRow(False,True)> <DataRow(True,True)>
    Public Sub ActualProducerUsesExactStoredIntervalsAndOriginalColumnRisk(odds As Boolean,risk As Boolean)
        For Each alpha In {.05,.01}
            Dim input=ContingencyInputPolicy.FromDialog(12,8,6,14).Data
            Dim report=ContingencyReportPolicy.TwoByTwo(input,New TwoByTwoReportOptions With {.Alpha=alpha,.OddsRatio=odds,.RiskRatio=risk})
            Assert.IsTrue(report.Success) : Assert.AreSame(input,report.Input)
            Assert.AreEqual(If(odds,2,0)+If(risk,1,0),report.Intervals.Count)
            For Each interval In report.Intervals
                Assert.AreEqual(alpha,interval.Alpha)
                Assert.AreEqual(report.Metrics.Single(Function(m) m.Name=interval.Id & ".estimate").Value,interval.Estimate)
                Assert.AreEqual(report.Metrics.Single(Function(m) m.Name=interval.Id & ".lower").Value,interval.LowerLimit)
                Assert.AreEqual(report.Metrics.Single(Function(m) m.Name=interval.Id & ".upper").Value,interval.UpperLimit)
                Dim plot=If(interval.Id="rr",ContingencyForestPlot.BuildRiskRatio(report.Intervals),ContingencyForestPlot.BuildOddsRatio(report.Intervals))
                Assert.IsTrue(plot.Available,plot.Diagnostic) : Assert.IsTrue(plot.Logarithmic)
                Assert.IsTrue(plot.Series.Any(Function(s) s.XValues.Contains(interval.LowerLimit) AndAlso s.XValues.Contains(interval.UpperLimit)))
                Assert.IsTrue(plot.Series.Any(Function(s) s.Markers AndAlso s.XValues.Contains(interval.Estimate)))
                If interval.Id="rr" Then Assert.AreEqual(11.0/6,interval.Estimate)
            Next
        Next
    End Sub
    <TestMethod>
    Public Sub WorksheetCountProvenanceAndUnselectedOldConstructorRemainIntact()
        Dim snapshot=ContingencyInputPolicy.NumericSnapshot(New Double(,){{12,8},{6,14}})
        snapshot.StartRow=21 : snapshot.StartColumn=4 : snapshot.WorkbookId="synthetic-book" : snapshot.WorksheetId="sheet-id" : snapshot.WorksheetName="Counts"
        Dim input=ContingencyInputPolicy.Parse(snapshot,New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders=False,.HasRowLabels=False},True).Data
        Dim report=ContingencyReportPolicy.TwoByTwo(input,New TwoByTwoReportOptions With {.ChiSquare=True})
        Assert.AreEqual(0,report.Intervals.Count) : Assert.AreEqual(4,report.Input.Sources.Count)
        Assert.AreEqual(21,report.Input.Sources(0).WorksheetRow) : Assert.AreEqual(4,report.Input.Sources(0).WorksheetColumn)
        Dim old=New ContingencyReportResult(report.Tables,report.Validation.Issues,report.Metrics)
        Assert.AreEqual(0,old.Intervals.Count) : Assert.IsNull(old.Input)
        CollectionAssert.AreEqual(report.ToLegacyTables()(0).returnSelf(),old.ToLegacyTables()(0).returnSelf())
    End Sub
    <TestMethod>
    Public Sub ZeroCellReportSurvivesUnavailableLogBarsWithoutContinuityCorrection()
        Dim report=ContingencyReportPolicy.TwoByTwo(ContingencyInputPolicy.FromDialog(0,8,6,14).Data,New TwoByTwoReportOptions With {.OddsRatio=True,.RiskRatio=True})
        Assert.IsTrue(report.Success) : Assert.AreEqual(0.0,report.Intervals(0).Estimate)
        Assert.IsFalse(ContingencyForestPlot.BuildOddsRatio(report.Intervals).Available)
        Assert.IsFalse(ContingencyForestPlot.BuildRiskRatio(report.Intervals).Available)
        Assert.AreEqual(3,report.Tables.Count)
    End Sub
End Class
