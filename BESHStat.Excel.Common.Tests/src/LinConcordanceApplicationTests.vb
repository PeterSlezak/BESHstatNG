Option Explicit On
Option Strict On

Imports System.Threading
Imports BESHStatNG.Core.Agreement
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class LinConcordanceApplicationTests
    <TestMethod>
    Public Sub IndependentMomentsAndNonzeroNullUseThePairedReport()
        Dim input = ContingencyInputPolicy.NumericSnapshot({{3R, 4R}, {5R, 4R}, {8R, 9R}, {9R, 12R}, {13R, 10R}, {16R, 19R}})
        Dim result = LinApplicationService.RunRange(input, New LinAnalysisOptions(nullConcordance:=0.5), CancellationToken.None)
        Dim coefficients = result.Tables(1).Model.Values
        Assert.AreEqual(0.893514811849, CDbl(coefficients(2, 1)), 0.000000000001)
        Assert.AreEqual(0.910060593807, CDbl(coefficients(3, 1)), 0.000000000001)
        Assert.AreEqual(0.981819032633, CDbl(coefficients(4, 1)), 0.000000000001)
        Assert.AreEqual(0.5, CDbl(result.Tables(3).Model.Values(2, 0)))
        Assert.IsNull(result.WriteBlockReason)
        Assert.AreEqual(2, result.PlotArtifact.Data.ScatterGeometry.Series.Count)
    End Sub

    <TestMethod>
    Public Sub IncompleteBcaOmitsOnlyTheUnsupportedInterval()
        Dim input = ContingencyInputPolicy.NumericSnapshot({{1R, 2R}, {3R, 2R}, {7R, 8R}})
        Dim result = LinApplicationService.RunRange(input,
            New LinAnalysisOptions(AgreementCiMethod.BootstrapBCa, bootstrapReplicates:=200), CancellationToken.None)
        Assert.IsNull(result.WriteBlockReason)
        Dim report = result.Tables(1).Model.Values
        Assert.IsInstanceOfType(report(2, 1), GetType(Double))
        Assert.IsNull(report(2, 2))
        Assert.IsNull(report(2, 3))
        Assert.IsInstanceOfType(report(2, 4), GetType(Double))
        StringAssert.Contains(CStr(report(2, 6)), "0 valid, 3 failed")
    End Sub

    <TestMethod>
    Public Sub ShiftedMeasurementsHaveIndependentAccuracyAndPrecision()
        Dim input = ContingencyInputPolicy.NumericSnapshot({{1R, 2R}, {2R, 3R}, {3R, 4R}, {4R, 5R}})
        Dim result = LinApplicationService.RunRange(input, Nothing, CancellationToken.None)
        Dim report = result.Tables(1).Model.Values
        Assert.AreEqual(10.0 / 13.0, CDbl(report(2, 1)), 0.000000000001)
        Assert.AreEqual(1.0, CDbl(report(3, 1)), 0.000000000001)
        Assert.AreEqual(10.0 / 13.0, CDbl(report(4, 1)), 0.000000000001)
    End Sub

    <TestMethod>
    Public Sub SaturatedButNonzeroWaldTailIsUnavailable()
        Dim input = ContingencyInputPolicy.NumericSnapshot({{1R, 1R}, {2R, 2R}, {3R, 3R}, {4R, 4R}, {5R, 5R}, {6R, 7.15R}})
        Dim result = LinApplicationService.RunRange(input, New LinAnalysisOptions(nullConcordance:=-0.99R), CancellationToken.None)
        Dim hypothesis = result.Tables(3).Model.Values
        Assert.AreEqual(8.1910483415174884, CDbl(hypothesis(2, 1)), 0.000000001)
        Assert.AreEqual(1.0R, CDbl(hypothesis(2, 2)) / 2.5896054425518014E-16R, 0.000000000005R)
        Assert.IsNotNull(result.Tables(1).Model.Values(2, 1))
        Assert.IsNull(result.WriteBlockReason)
        CollectionAssert.AreEqual({3}, result.Tables(3).Model.PvalueColumns.ToArray())
    End Sub
End Class
