Option Explicit On
Option Strict On
Imports System
Imports BESHStatNG.Core.contingencytable
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class CornfieldNumericalTests
    'Exact choose-product Decimal80/120 inversion, independently checked in base R.
    'Closed-form quadratic/Fraction cases provide a third reference on small tables.
    <DataTestMethod>
    <DataRow(12, 8, 5, 15, 0.050000000000000003R, 1.1325546653541689R, 18.284424322570072R)>
    <DataRow(8, 5, 4, 9, 0.050000000000000003R, 0.67294482204804063R, 19.619895919473617R)>
    <DataRow(99, 32, 60, 42, 0.050000000000000003R, 1.232093077165249R, 3.8070377620402693R)>
    <DataRow(12, 8, 6, 14, 0.050000000000000003R, 0.91669402089063701R, 13.498577828685967R)>
    <DataRow(10, 10, 10, 10, 0.050000000000000003R, 0.28071780870782514R, 3.5622962597318271R)>
    <DataRow(1, 1, 1, 1, 0.050000000000000003R, 0.013070231485625973R, 76.509739027939403R)>
    <DataRow(1, 50, 25, 2, 0.050000000000000003R, 7.6839985370020185e-05R, 0.01772111245675418R)>
    <DataRow(1, 1000, 1000, 1, 0.050000000000000003R, 5.1174927421097341e-08R, 1.5077496513309982e-05R)>
    <DataRow(1000, 1, 1, 1000, 0.050000000000000003R, 66324.008041867477R, 19540819.115802802R)>
    <DataRow(0, 5, 7, 19, 0.050000000000000003R, 0R, 2.7980200406378124R)>
    <DataRow(12, 0, 7, 19, 0.050000000000000003R, 6.9851861603645435R, Double.PositiveInfinity)>
    <DataRow(12, 5, 0, 19, 0.050000000000000003R, 9.0258762502571273R, Double.PositiveInfinity)>
    <DataRow(0, 0, 6, 14, 0.050000000000000003R, 0R, Double.PositiveInfinity)>
    <DataRow(12, 8, 5, 15, 0.01R, 0.75802699690806596R, 30.111345179199663R)>
    <DataRow(12, 8, 5, 15, 0.10000000000000001R, 1.3935301992836913R, 14.291354803229813R)>
    <DataRow(12, 5, 7, 16, 0.99999999999900002R, 5.1542397603783243R, 5.1542397603875347R)>
    <DataRow(12, 5, 7, 16, 9.9999999999999998e-13R, 0.043953436108073923R, 5673.9011316569295R)>
    <DataRow(2047, 1, 1, 2046, 0.050000000000000003R, 278084.65804044658R, 81758641.933689967R)>
    <DataRow(2047, 2048, 2048, 2047, 0.99999999999900002R, 0.99902383476336931R, 0.99902383476348R)>
    <DataRow(2047, 2048, 2047, 2048, 0.99999999999900002R, 0.9999999999999446R, 1.0000000000000553R)>
    <DataRow(2047, 2048, 2048, 2047, 9.9999999999999998e-13R, 0.72881471261908015R, 1.3694078432066163R)>
    <DataRow(0, 4095, 4095, 0, 0.050000000000000003R, 0R, 3.2283667834733864e-07R)>
    Public Sub ConditionalMidTailEndpointsMatchIndependentReference(a As Integer, b As Integer, c As Integer, d As Integer,
                                                                   alpha As Double, lower As Double, upper As Double)
        Dim result = ConditionalOddsIntervalCandidate.Compute(New Integer(,) {{a, b}, {c, d}}, alpha)
        Assert.IsTrue(result.Available, result.Status)
        CompareEndpoint(lower, result.Lower) : CompareEndpoint(upper, result.Upper)
        Assert.IsTrue(result.Lower < result.Upper)
        Assert.IsTrue(result.Work <= 2000000L)
        If result.Lower > 0.0R Then Assert.IsTrue(Math.Abs(result.LowerTailResidual) <= (alpha / 2.0R) * 0.00000000001R)
        If Not Double.IsInfinity(result.Upper) Then Assert.IsTrue(Math.Abs(result.UpperTailResidual) <= (alpha / 2.0R) * 0.00000000001R)
    End Sub

    Private Shared Sub CompareEndpoint(expected As Double, actual As Double)
        If expected = 0.0R OrElse Double.IsInfinity(expected) Then
            Assert.AreEqual(expected, actual)
        Else
            Assert.IsTrue(actual > 0.0R AndAlso Not Double.IsInfinity(actual))
            Assert.IsTrue(Math.Abs(Math.Log(actual / expected)) <= 0.0000000000002R,
                          "Relative endpoint/log-odds budget: expected=" & expected.ToString("R") & " actual=" & actual.ToString("R"))
        End If
    End Sub

    <TestMethod>
    Public Sub OrientationReciprocityAndConfidenceNesting()
        For Each alpha In New Double() {0.01R, 0.05R, 0.1R, 0.999999999999R}
            Dim original = ConditionalOddsIntervalCandidate.Compute(New Integer(,) {{99, 32}, {60, 42}}, alpha)
            Dim transpose = ConditionalOddsIntervalCandidate.Compute(New Integer(,) {{99, 60}, {32, 42}}, alpha)
            Dim rowSwap = ConditionalOddsIntervalCandidate.Compute(New Integer(,) {{60, 42}, {99, 32}}, alpha)
            Dim columnSwap = ConditionalOddsIntervalCandidate.Compute(New Integer(,) {{32, 99}, {42, 60}}, alpha)
            Assert.IsTrue(original.Available AndAlso transpose.Available AndAlso rowSwap.Available AndAlso columnSwap.Available)
            CompareEndpoint(original.Lower, transpose.Lower) : CompareEndpoint(original.Upper, transpose.Upper)
            For Each reversed In {rowSwap, columnSwap}
                CompareEndpoint(1.0R / original.Upper, reversed.Lower)
                CompareEndpoint(1.0R / original.Lower, reversed.Upper)
            Next
        Next
        Dim widest = ConditionalOddsIntervalCandidate.Compute(New Integer(,) {{12, 8}, {5, 15}}, 0.01R)
        Dim middle = ConditionalOddsIntervalCandidate.Compute(New Integer(,) {{12, 8}, {5, 15}}, 0.05R)
        Dim narrow = ConditionalOddsIntervalCandidate.Compute(New Integer(,) {{12, 8}, {5, 15}}, 0.1R)
        Assert.IsTrue(widest.Lower < middle.Lower AndAlso middle.Lower < narrow.Lower)
        Assert.IsTrue(widest.Upper > middle.Upper AndAlso middle.Upper > narrow.Upper)
    End Sub

    <DataTestMethod>
    <DataRow(50000, 100000, 150000, 200000)>
    <DataRow(2048, 2048, 2048, 2048)>
    <DataRow(2147483647, 1000000, 50000, 17)>
    <DataRow(2147483647, 1, 1, 2147483647)>
    Public Sub EstablishedLargeSupportAvailabilityRemainsExplicit(a As Integer, b As Integer, c As Integer, d As Integer)
        Dim result = ConditionalOddsIntervalCandidate.Compute(New Integer(,) {{a, b}, {c, d}}, 0.05R)
        Assert.IsFalse(result.Available)
        Assert.AreEqual("UNAVAILABLE_SUPPORT_LIMIT_4096", result.Status)
        Assert.IsTrue(Double.IsNaN(result.Lower) AndAlso Double.IsNaN(result.Upper))
        Assert.AreEqual(0L, result.Work)
    End Sub
End Class
