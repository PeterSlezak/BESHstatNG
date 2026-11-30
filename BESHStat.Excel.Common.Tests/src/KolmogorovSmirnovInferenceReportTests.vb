Option Strict On
Imports System
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class KolmogorovSmirnovInferenceReportTests
    <TestMethod>
    Public Sub GenuineFixedResultReportKeepsNumericValuesAndNoDf()
        Dim prepared=FixedKolmogorovSmirnovPreparation.Prepare({0.1,0.3,0.8},"sample",New FixedUniformCdf(0,1),0.05)
        Assert.IsTrue(prepared.Result.CalibrationAvailable)
        Assert.AreEqual(0.6871111111111111,prepared.Result.PValue.Value,1.0E-10)
        Dim table=prepared.Table.ToLegacyTable().ToOutputModel()
        Assert.AreEqual(3,table.Values(1,1))
        Assert.AreEqual(11.0/30,CDbl(table.Values(6,1)),2.0E-13)
        Assert.AreEqual(prepared.Result.PValue.Value,CDbl(table.Values(9,1)))
        Assert.AreEqual(1,table.PvalueCells.Count)
        For row=0 To table.RowCount-1
            Assert.IsFalse(Text.RegularExpressions.Regex.IsMatch(Convert.ToString(table.Values(row,0)),"\bdf\b",Text.RegularExpressions.RegexOptions.IgnoreCase))
        Next
    End Sub
    <TestMethod>
    Public Sub TiedFixedNormalKeepsNumericApproximateProbabilityAndMetadata()
        Dim prepared=FixedKolmogorovSmirnovPreparation.Prepare({1.0,1.0,1.0},"constant",New FixedNormalCdf(0,1),0.01)
        Assert.IsTrue(prepared.Result.StatisticAvailable)
        Assert.IsTrue(prepared.Result.CalibrationAvailable)
        Dim table=prepared.Table.ToLegacyTable().ToOutputModel()
        Assert.AreEqual(1,table.PvalueCells.Count)
        Assert.IsInstanceOfType(table.Values(9,1),GetType(Double))
        Assert.IsInstanceOfType(table.Values(12,1),GetType(Boolean))
        Assert.AreEqual(prepared.Result.PValue.Value,CDbl(table.Values(9,1)))
        StringAssert.Contains(CStr(table.Values(10,1)),"Approximate")
        StringAssert.Contains(CStr(table.Values(14,1)),"unrounded continuous reference")
    End Sub
End Class
