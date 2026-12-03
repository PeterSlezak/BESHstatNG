Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.contingencytable
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class CornfieldReportTests
    <DataTestMethod>
    <DataRow(12, 8, 5, 15, 0.05R, 1.132554665354169R, 18.284424322570073R)>
    <DataRow(99, 32, 60, 42, 0.05R, 1.232093077165249R, 3.807037762040269R)>
    <DataRow(12, 5, 7, 16, 0.999999999999R, 5.154239760378324R, 5.154239760387535R)>
    Public Sub ActualReportAndForestShareCorrectedNumericEndpoints(a As Integer, b As Integer, c As Integer, d As Integer,
                                                                  alpha As Double, lower As Double, upper As Double)
        Dim input = ContingencyInputPolicy.FromDialog(a, b, c, d).Data
        Dim result = ContingencyReportPolicy.TwoByTwo(input, New TwoByTwoReportOptions With {.OddsRatio = True, .Alpha = alpha})
        Assert.IsTrue(result.Success)
        Dim interval = result.Intervals.Single(Function(i) i.Id = "or.cornfield")
        Assert.IsTrue(interval.Available) : Assert.IsTrue(interval.LowerLimit < interval.UpperLimit)
        If lower > 0.0R Then
            Assert.IsTrue(Math.Abs(interval.LowerLimit / lower - 1.0R) < 0.0000000000002R)
            Assert.IsTrue(Math.Abs(interval.UpperLimit / upper - 1.0R) < 0.0000000000002R)
        End If
        Dim core = ContingencyTable.OddsRatio(input.CoreCounts, alpha)
        Assert.AreEqual(CDbl(a) * d / (CDbl(b) * c), interval.Estimate)
        Assert.AreEqual(core.Item2.LowerLimit, interval.LowerLimit)
        Assert.AreEqual(core.Item2.UpperLimit, interval.UpperLimit)
        Assert.AreEqual(interval.LowerLimit, result.Metrics.Single(Function(m) m.Name = "or.cornfield.lower").Value)
        Dim model = result.Tables.Single(Function(t) t.Header(0) = "Odds Ratio").ToCoreTable().ToOutputModel()
        Assert.AreEqual(core.Item2.strConfidenceInterval(CIformat.LL_to_UL), CStr(model.Values(3, 1)))
        Dim plot = ContingencyForestPlot.BuildOddsRatio(result.Intervals)
        Assert.IsTrue(plot.Available) : Assert.IsTrue(plot.Logarithmic)
        Dim line = plot.Series.Single(Function(s) s.Name = "Conditional mid-p (Cornfield) interval")
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(interval.LowerLimit), BitConverter.DoubleToInt64Bits(line.XValues(0)))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(interval.UpperLimit), BitConverter.DoubleToInt64Bits(line.XValues(3)))
        Assert.IsTrue(plot.Series.Any(Function(s) s.Name = "Null ratio = 1"))
        Console.WriteLine("CORNFIELD_REPORT a={0} b={1} c={2} d={3} alpha={4:R} lower={5:R} upper={6:R} lowerBits={7} upperBits={8} display={9}",
                          a, b, c, d, alpha, interval.LowerLimit, interval.UpperLimit, BitConverter.DoubleToInt64Bits(interval.LowerLimit), BitConverter.DoubleToInt64Bits(interval.UpperLimit), model.Values(3, 1))
    End Sub
End Class
