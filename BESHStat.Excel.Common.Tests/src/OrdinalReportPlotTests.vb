Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class OrdinalReportPlotTests
    <TestMethod>
    Public Sub ActualReportAndFourPlotsShareOriginalRawMeasureAndStoredLevel()
        Dim input=ContingencyInputPolicy.Parse(ContingencyInputPolicy.NumericSnapshot(New Double(,){{12,4,1,0},{3,10,4,1},{0,2,8,14}}),New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders=False,.HasRowLabels=False}).Data
        For Each alpha In {.05,.01}
            Dim report=ContingencyReportPolicy.RxC(input,New RxCReportOptions With {.Alpha=alpha,.Ordinal=True,.Nominal=True})
            Assert.IsTrue(report.Success) : Assert.AreSame(input,report.Input)
            Assert.AreEqual(4,report.Intervals.Count)
            Dim plots=OrdinalAssociationPlot.Build(report.Intervals),table=report.Tables.Last().Body
            For index=0 To 3
                Dim stored=report.Intervals(index),plot=plots(index)
                Assert.AreEqual(CDbl(table(index*4,1)),stored.Estimate)
                Assert.AreEqual(CDbl(table(index*4+1,1)),stored.StandardError.Value)
                Assert.AreEqual(alpha,stored.Alpha) : Assert.AreEqual(stored.Id,plot.Key)
                Assert.IsTrue(plot.Available,plot.Diagnostic) : Assert.IsFalse(plot.Logarithmic)
                Assert.IsTrue(plot.Series.Any(Function(s) s.XValues.Contains(stored.LowerLimit) AndAlso s.XValues.Contains(stored.UpperLimit)))
            Next
        Next
    End Sub
    <TestMethod>
    Public Sub DegenerateAllTiedStatisticsRetainTablesButNoInventedPoints()
        Dim input=ContingencyInputPolicy.FromDialog(5,0,0,0).Data
        Dim report=ContingencyReportPolicy.RxC(input,New RxCReportOptions With {.Ordinal=True})
        Assert.IsTrue(report.Success) : Assert.AreEqual(4,report.Intervals.Count)
        Dim plots=OrdinalAssociationPlot.Build(report.Intervals)
        Assert.IsTrue(plots.All(Function(p) Not p.Available AndAlso p.Series.Count=0 AndAlso p.Diagnostic.Length>0))
        Assert.AreEqual(3,report.Tables.Count)
    End Sub
    <TestMethod>
    Public Sub UnselectedOrdinalDoesNotAddIntervalsOrChangeOtherMethodTables()
        Dim input=ContingencyInputPolicy.FromDialog(12,8,6,14).Data
        Dim report=ContingencyReportPolicy.RxC(input,New RxCReportOptions With {.Nominal=True})
        Assert.IsTrue(report.Success) : Assert.AreEqual(0,report.Intervals.Count)
        Assert.AreEqual(3,report.Tables.Count)
    End Sub
End Class
