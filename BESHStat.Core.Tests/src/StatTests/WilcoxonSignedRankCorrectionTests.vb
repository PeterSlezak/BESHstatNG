Option Strict On
Option Explicit On
Imports BESHStatNG.Core

Imports System.Globalization
Imports System.Linq
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core.nonparametric

<TestClass>
Public Class WilcoxonSignedRankCorrectionTests

    ' Independent exhaustive sign enumeration, retained in the 04A.48 v2 review
    ' evidence, supplies these exact tails. Approximation values deliberately
    ' preserve the existing fixed -0.5 continuity correction on W+.
    <DataTestMethod>
    <DataRow("1,2,-3,4,-5,6,7", 0.375, 0.8515625, 0.1875, 0.9296696802013682, 0.352542137499713)>
    <DataRow("-1,-2,3,-4,5,-6,-7", 0.375, 0.1875, 0.8515625, -1.0987005311470714, 0.2718987108196485)>
    <DataRow("1,-1,2,-2,3", 0.6875, 0.8125, 0.34375, 0.5443310539518174, 0.5862136810731401)>
    <DataRow("0,1,-2,0,3,-4", 0.875, 0.4375, 0.6875, -0.5477225575051661, 0.5838824207703652)>
    <DataRow("1,-2,3,-4", 0.875, 0.4375, 0.6875, -0.5477225575051661, 0.5838824207703652)>
    <DataRow("1,2,3", 0.25, 1.0, 0.125, 1.3363062095621219, 0.18144920772142037)>
    <DataRow("-1,-2,-3", 0.25, 0.125, 1.0, -1.8708286933869707, 0.0613688291394022)>
    <DataRow("1,-1,1,-2", 1.0, 0.5, 0.75, -0.5669467095138409, 0.570750388058174)>
    <DataRow("2,-2,2,-2", 1.0, 0.6875, 0.6875, -0.2, 0.8414805811217939)>
    <DataRow("1,-2,-3,-4,-5", 0.125, 0.0625, 0.96875, -1.8877596148970779, 0.059058229090536735)>
    Public Sub SignedRanks_MatchIndependentExactTailsAndPreserveApproximation(
        encodedDifferences As String, expectedTwoSided As Double,
        expectedLower As Double, expectedUpper As Double,
        expectedZ As Double, expectedApproximateP As Double)

        Dim differences = encodedDifferences.Split(","c).
            Select(Function(value) Double.Parse(value, CultureInfo.InvariantCulture)).ToArray()
        Dim test = CreateTest(differences)
        Dim result = test.Compute()

        Assert.IsTrue(result.bExactAvailable)
        Assert.AreEqual(expectedTwoSided, result.PvalueExact, 0.000000000001)
        Assert.AreEqual(expectedLower, result.pValueExactLowerSide, 0.000000000001)
        Assert.AreEqual(expectedUpper, result.pValueExactUpperSide, 0.000000000001)
        Assert.AreEqual(expectedZ, result.TestStatistics1, 0.000000000001)
        Assert.AreEqual(expectedApproximateP, result.Pvalue, 0.000000000001)
        CollectionAssert.AreEqual(differences, test.Differences,
                                  "Ranking must not replace the signed paired differences.")
    End Sub

    <TestMethod>
    Public Sub OriginalWILC01_PublicReportContainsCorrectPositiveRankSum()
        Dim test = CreateTest({1.0, 2.0, -3.0, 4.0, -5.0, 6.0, 7.0})
        test.Compute()
        test.ComputeShift(0.05)
        Dim report = test.wrapResults()(0).ToOutputModel().Values
        For row = 0 To report.GetLength(0) - 1
            If String.Equals(Convert.ToString(report(row, 0), CultureInfo.InvariantCulture),
                             "Sum of ranks (positive differences)", StringComparison.Ordinal) Then
                Assert.AreEqual(20.0, Convert.ToDouble(report(row, 1), CultureInfo.InvariantCulture), 0.0)
                Return
            End If
        Next
        Assert.Fail("Public Wilcoxon report did not expose the positive rank sum.")
    End Sub

    <TestMethod>
    Public Sub AllZeroDifferences_PreserveExistingEarlyReturnContract()
        Dim result = CreateTest({0.0, 0.0, 0.0}).Compute()
        Assert.AreEqual(0.0, result.TestStatistics1, 0.0)
        Assert.AreEqual(1.0, result.Pvalue, 0.0)
        Assert.AreEqual(1.0, result.PvalueExact, 0.0)
        ' The existing early return does not populate one-sided tails or mark
        ' exact availability. Their semantics are outside this rank correction.
        Assert.IsFalse(result.bExactAvailable)
    End Sub

    <TestMethod>
    Public Sub ExactInference_StillIncludesSixtyNonzeroDifferences()
        Dim result = CreateTest(Enumerable.Range(1, 60).
            Select(Function(value) -CDbl(value)).ToArray()).Compute()
        Assert.IsTrue(result.bExactAvailable)
        Assert.AreEqual(1.7347234759768071E-18, result.PvalueExact, 1.0E-30)
        Assert.AreEqual(8.6736173798840355E-19, result.pValueExactLowerSide, 1.0E-30)
        Assert.AreEqual(1.0, result.pValueExactUpperSide, 0.0)
    End Sub

    <TestMethod>
    Public Sub ApproximateInference_StillAppliesAboveSixtyNonzeroDifferences()
        Dim result = CreateTest(Enumerable.Range(1, 61).
            Select(Function(value) CDbl(value)).ToArray()).Compute()
        Assert.IsFalse(result.bExactAvailable)
        Assert.IsTrue(result.TestStatistics1 > 0.0)
        Assert.IsFalse(Double.IsNaN(result.Pvalue))
        Assert.IsTrue(result.Pvalue >= 0.0 AndAlso result.Pvalue <= 1.0)
    End Sub

    Private Shared Function CreateTest(differences As Double()) As WilcoxonTest
        Dim pairs(differences.Length - 1, 1) As Double
        For row = 0 To differences.Length - 1
            ' Nonzero, varying second-column values exercise the paired input
            ' contract; the target difference remains the independently fixed d.
            pairs(row, 1) = 10.0 + row
            pairs(row, 0) = pairs(row, 1) + differences(row)
        Next
        Return New WilcoxonTest(pairs, "First", "Second")
    End Function
End Class
