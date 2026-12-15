Option Explicit On
Option Strict On

Imports BESHStatNG.Core.SampleSizeCalc
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class TSampleSizeCorrectionTests
    <TestMethod>
    <TestCategory("SampleSize")>
    <DataRow(1.0R, 0.01R, 0.05R, 0.2R, 2)>
    <DataRow(5.0R, 1.0R, 0.05R, 0.2R, 3)>
    <DataRow(5.0R, 10.0R, 0.9R, 0.9R, 7)>
    <DataRow(-50.0R, 100.0R, 0.01R, 0.1R, 63)>
    <DataRow(2.8015852209145544R, 1.0R, 0.05R, 0.2R, 4)>
    <DataRow(2.8015852153113836R, 1.0R, 0.05R, 0.2R, 4)>
    <DataRow(1.981019907780693R, 1.0R, 0.05R, 0.2R, 5)>
    <DataRow(1.9810199038186531R, 1.0R, 0.05R, 0.2R, 5)>
    Public Sub PairedFirstEligiblePairCount(diff As Double, sd As Double, alpha As Double, beta As Double, expected As Integer)
        Assert.AreEqual(expected, SampleSizeCalculator.CalculatePairedTTest(diff, sd, alpha, beta).NumberOfPairs)
    End Sub

    <TestMethod>
    <TestCategory("SampleSize")>
    <DataRow(5.0R, 1.0R, 1.0R, 0.05R, 0.2R, 3, 3)>
    <DataRow(5.0R, 1.0R, 2.0R, 0.05R, 0.2R, 4, 2)>
    <DataRow(500.0R, 1.0R, 2.0R, 0.05R, 0.2R, 2, 1)>
    <DataRow(5.0R, 1.0R, 0.63R, 0.01R, 0.1R, 2, 4)>
    <DataRow(5.0R, 1.0R, 1.73R, 0.01R, 0.1R, 5, 3)>
    <DataRow(5.0R, 1.0R, 0.01R, 0.05R, 0.2R, 1, 100)>
    <DataRow(5.0R, 10.0R, 1.0R, 0.9R, 0.9R, 12, 12)>
    <DataRow(0.000121R, 1.0R, 1.0R, 0.05R, 0.2R, 1072178095, 1072178095)>
    Public Sub PooledDesignFirstCountAndControlFloor(diff As Double, sd As Double, ratio As Double, alpha As Double, beta As Double,
                                                    controls As Integer, experimental As Integer)
        Dim result = SampleSizeCalculator.CalculateUnpairedTTest(diff, sd, ratio, alpha, beta)
        Assert.AreEqual(controls, result.NumberOfControls)
        Assert.AreEqual(experimental, result.NumberOfExperimental)
    End Sub

    <TestMethod>
    <TestCategory("SampleSize")>
    Public Sub MarginComponentsRefineIndependentlyAndPreservePerArmMaxima()
        Dim noninferiority = SampleSizeCalculator.CalculateNonInferiorityUnpairedTTest(0.0R, -5.0R, 1.0R, 1.0R, 0.05R, 0.2R)
        Assert.AreEqual(2, noninferiority.NumberOfControls)
        Assert.AreEqual(2, noninferiority.NumberOfExperimental)

        Dim symmetric = SampleSizeCalculator.CalculateEquivalenceUnpairedTTest(0.0R, -5.0R, 5.0R, 1.0R, 1.0R, 0.05R, 0.2R)
        Assert.AreEqual(2, symmetric.LowerBoundNumberOfControls)
        Assert.AreEqual(2, symmetric.LowerBoundNumberOfExperimental)
        Assert.AreEqual(2, symmetric.UpperBoundNumberOfControls)
        Assert.AreEqual(2, symmetric.UpperBoundNumberOfExperimental)
        Assert.AreEqual(2, symmetric.NumberOfControls)
        Assert.AreEqual(2, symmetric.NumberOfExperimental)

        Dim asymmetric = SampleSizeCalculator.CalculateEquivalenceUnpairedTTest(2.0R, -5.0R, 4.0R, 4.0R, 0.67R, 0.01R, 0.1R)
        Assert.AreEqual(8, asymmetric.LowerBoundNumberOfControls)
        Assert.AreEqual(13, asymmetric.LowerBoundNumberOfExperimental)
        Assert.AreEqual(88, asymmetric.UpperBoundNumberOfControls)
        Assert.AreEqual(132, asymmetric.UpperBoundNumberOfExperimental)
        Assert.AreEqual(88, asymmetric.NumberOfControls)
        Assert.AreEqual(132, asymmetric.NumberOfExperimental)
    End Sub

    <TestMethod>
    <TestCategory("SampleSize")>
    <DataRow(&H4013F6FF5650EAE1L, 10.0R, 1.0R, 0.05R, 0.2R, 65)>
    <DataRow(&H4013F6FF5650EAE2L, 10.0R, 1.0R, 0.05R, 0.2R, 64)>
    <DataRow(&H3FDE65CD387434B7L, 1.0R, 1.125R, 0.01R, 0.1R, 127)>
    <DataRow(&H3FDE65CD387434B8L, 1.0R, 1.125R, 0.01R, 0.1R, 126)>
    <DataRow(&H3F1FB82C2BBE43C5L, 1.0R, 1.0R, 0.05R, 0.2R, 1072178096)>
    <DataRow(&H3F1FB82C2BBE43C6L, 1.0R, 1.0R, 0.05R, 0.2R, 1072178095)>
    Public Sub AdjacentBinaryInputsStraddleStrictIntegerBoundary(bits As Long, sd As Double, ratio As Double,
                                                                alpha As Double, beta As Double, expected As Integer)
        Dim diff = BitConverter.Int64BitsToDouble(bits)
        Assert.AreEqual(expected, SampleSizeCalculator.CalculateUnpairedTTest(diff, sd, ratio, alpha, beta).NumberOfExperimental)
    End Sub

    <TestMethod>
    <TestCategory("SampleSize")>
    Public Sub NearComplementaryTailsRetainTheirGapAndExactComplementsCancel()
        Dim adjacentAlpha = BitConverter.Int64BitsToDouble(&H3FCFFFFFFFFFFFFFL)
        Assert.AreEqual(48, SampleSizeCalculator.CalculatePairedTTest(1.0R, 1.0E17R, adjacentAlpha, 0.875R).NumberOfPairs)
        Assert.AreEqual(2, SampleSizeCalculator.CalculatePairedTTest(1.0R, 1.0E99R, 0.25R, 0.875R).NumberOfPairs)
    End Sub

    <TestMethod>
    <TestCategory("SampleSize")>
    Public Sub ExactCriterionEqualityRequiresTheNextPairCount()
        ' At df=1, q(1/8)+q(3/8)=2*sqrt(2). With SD/effect=1/2, the RHS is exactly two.
        Assert.AreEqual(3, SampleSizeCalculator.CalculatePairedTTest(2.0R, 1.0R, 0.25R, 0.375R).NumberOfPairs)
        Dim above = BitConverter.Int64BitsToDouble(&H4000000000000001L)
        Assert.AreEqual(2, SampleSizeCalculator.CalculatePairedTTest(above, 1.0R, 0.25R, 0.375R).NumberOfPairs)
    End Sub

    <TestMethod>
    <TestCategory("SampleSize")>
    Public Sub SubnormalAlphaRetainsItsRepresentableDesign()
        ' The upper-tail decimal oracle evaluates alpha/2=2^-1075 directly.
        Dim result = SampleSizeCalculator.CalculateUnpairedTTest(250000.0R, 1.0R, 1.0R, Double.Epsilon, 0.2R)
        Assert.AreEqual(33, result.NumberOfControls)
        Assert.AreEqual(33, result.NumberOfExperimental)
    End Sub

    <TestMethod>
    <TestCategory("SampleSize")>
    <DataRow(0.0001R, 1.25R, 669.64931790727103R)>
    <DataRow(0.8R, 12.75R, -0.87072871038015087R)>
    <DataRow(0.025R, 2144356188.0R, 1.95996398564634021R)>
    <DataRow(0.2R, 2144356188.0R, 0.841621233740536R)>
    <DataRow(1.0E-100R, 1000000.0R, 21.275865985490619R)>
    Public Sub LocalCriticalValuesMatchIndependentIntegration(p As Double, df As Double, expected As Double)
        Dim actual = TSampleSizeCriterion.CriticalValue(p, df)
        Assert.AreEqual(expected, actual, 4.0E-15R * Math.Abs(expected))
    End Sub

    <TestMethod>
    <TestCategory("SampleSize")>
    <DataRow(&H3FDFFFFFFFFFFFFFL, 1.25R, 1.6756533281150554E-16R)>
    <DataRow(&H3FE0000000000001L, 1.25R, -3.351306656230111E-16R)>
    <DataRow(&H3FDFFFFFFFFFFFFFL, 2144356188.0R, 1.3914582124981068E-16R)>
    <DataRow(&H3FE0000000000001L, 2144356188.0R, -2.7829164249962135E-16R)>
    Public Sub CriticalValuesAdjacentToHalfPreserveSignAndScale(bits As Long, df As Double, expected As Double)
        Dim actual = TSampleSizeCriterion.CriticalValue(BitConverter.Int64BitsToDouble(bits), df)
        Assert.AreEqual(expected, actual, 4.0E-15R * Math.Abs(expected))
    End Sub

    <TestMethod>
    <TestCategory("SampleSize")>
    Public Sub RejectsInvalidParametersAndUnrepresentableEnrollment()
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() SampleSizeCalculator.CalculatePairedTTest(0.0R, 1.0R, 0.05R, 0.2R))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() SampleSizeCalculator.CalculatePairedTTest(1.0R, 0.0R, 0.05R, 0.2R))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() SampleSizeCalculator.CalculatePairedTTest(1.0R, 1.0R, Double.NaN, 0.2R))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() SampleSizeCalculator.CalculateUnpairedTTest(1.0R, 1.0R, -1.0R, 0.05R, 0.2R))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() SampleSizeCalculator.CalculateNonInferiorityUnpairedTTest(-5.0R, -5.0R, 1.0R, 1.0R, 0.05R, 0.2R))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() SampleSizeCalculator.CalculateNonInferiorityUnpairedTTest(0.0R, -5.0R, 1.0R, 1.0R, 0.5R, 0.2R))
        Assert.ThrowsException(Of OverflowException)(Sub() SampleSizeCalculator.CalculateUnpairedTTest(0.00012R, 1.0R, 1.0R, 0.05R, 0.2R))
        Assert.ThrowsException(Of OverflowException)(Sub() SampleSizeCalculator.CalculateUnpairedTTest(5.0R, 1.0R, 2147483648.0R, 0.05R, 0.2R))
        Assert.ThrowsException(Of OverflowException)(Sub() SampleSizeCalculator.CalculateUnpairedTTest(5.0R, 1.0R, 1.0E-10R, 0.05R, 0.2R))
    End Sub
End Class
