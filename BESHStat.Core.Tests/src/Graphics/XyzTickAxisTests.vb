Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Core
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class XyzTickAxisTests
    <TestMethod>
    Public Sub PcaUnscaledSpanKeepsOrderedMajorTicks()
        Dim tick = XyzGeometryCore.TickAxis(-100, 200, 1)
        Assert.AreEqual(40.0, tick(0))
        Assert.AreEqual(-80.0, tick(1))
        Assert.AreEqual(4.0, tick(2))
        Assert.AreEqual(-0.4, tick(3), 1.0E-15)
        Assert.AreEqual(0.2, tick(4), 1.0E-15)
        CollectionAssert.AreEqual({-80.0, -40, 0, 40, 80}, Values(tick))
        Console.WriteLine("Unscaled PCA span 200: " & String.Join(", ", Values(tick)))
    End Sub

    <TestMethod>
    Public Sub PcaScaledSpanKeepsEstablishedMajorTicks()
        Dim tick = XyzGeometryCore.TickAxis(-2, 4, 1)
        Assert.AreEqual(0.8, tick(0))
        Assert.AreEqual(-1.6, tick(1))
        Assert.AreEqual(4.0, tick(2))
        Assert.AreEqual(-0.4, tick(3), 1.0E-15)
        Assert.AreEqual(0.2, tick(4), 1.0E-15)
        Console.WriteLine("Scaled PCA span 4: " & String.Join(", ", Values(tick)))
    End Sub

    <TestMethod>
    Public Sub LargeAndTinyAxesKeepDistinctTicksAndTheirDirection()
        For Each scale In {1.0E-20, 1.0E+307}
            Dim expected = {-0.8, -0.4, 0.0, 0.4, 0.8}
            Dim forward = XyzGeometryCore.TickAxis(-scale, 2 * scale, 1)
            Dim reversed = XyzGeometryCore.TickAxis(-scale, 2 * scale, -1)
            Assert.AreEqual(0.4, forward(0) / scale, 2.0E-15)
            CollectionAssert.AreEqual(forward.Take(3).ToArray(), reversed.Take(3).ToArray())
            Assert.AreEqual(-forward(3), reversed(3))
            Assert.AreEqual(-forward(4), reversed(4))
            Dim tickValues = Values(forward)
            Assert.AreEqual(expected.Length, tickValues.Distinct().Count())
            Assert.AreEqual(0.0, tickValues(2), "Include the origin in raw coordinates.")
            For i As Integer = 0 To expected.Length - 1
                Assert.AreEqual(expected(i), tickValues(i) / scale, 2.0E-15)
                Assert.AreEqual(expected(i) / 2, forward(3) + i * forward(4), 2.0E-15)
            Next
            Console.WriteLine("Ticks at scale " & scale & ": " & String.Join(", ", tickValues))
        Next
    End Sub

    <TestMethod>
    Public Sub NegativeAndRoundedEndpointAxesStayOnTheirDomain()
        Dim negative = XyzGeometryCore.TickAxis(-95, 50, -1)
        CollectionAssert.AreEqual({-90.0, -80.0, -70.0, -60.0, -50.0}, Values(negative))
        Assert.AreEqual(0.4, negative(3), 1.0E-15)
        Assert.AreEqual(-0.2, negative(4), 1.0E-15)

        Dim nearEndpoint = Values(XyzGeometryCore.TickAxis(0.1, 0.5, 1))
        Assert.AreEqual(4, nearEndpoint.Length)
        For i As Integer = 0 To nearEndpoint.Length - 1
            Assert.AreEqual((i + 2) / 10.0, nearEndpoint(i), 1.0E-15)
            Assert.IsTrue(nearEndpoint(i) <= 0.6)
        Next
    End Sub

    <TestMethod>
    Public Sub OffsetAndSubnormalAxesCanFallBackToRepresentableEndpoints()
        Dim offset = 1.0E+16
        Dim narrow = XyzGeometryCore.TickAxis(offset, 2, 1)
        CollectionAssert.AreEqual({offset, offset + 2}, Values(narrow))
        Assert.AreEqual(-0.5, narrow(3))
        Assert.AreEqual(1.0, narrow(4))
        Dim belowResolution = XyzGeometryCore.TickAxis(offset, 0.5, 1)
        CollectionAssert.AreEqual({offset}, Values(belowResolution))
        Assert.AreEqual(-0.5, belowResolution(3))
        Assert.AreEqual(0.0, belowResolution(4))

        Dim subnormal = XyzGeometryCore.TickAxis(-Double.Epsilon, Double.Epsilon * 2, -1)
        CollectionAssert.AreEqual({-Double.Epsilon, Double.Epsilon}, Values(subnormal))
        Assert.AreEqual(0.5, subnormal(3))
        Assert.AreEqual(-1.0, subnormal(4))
    End Sub

    <TestMethod>
    Public Sub InvalidAxesReturnAnEmptyFiniteGrid()
        For Each axisInput As Double() In {New Double() {0, 0, 1}, New Double() {2, -1, 1},
                           New Double() {Double.NaN, 1, 1}, New Double() {0, Double.PositiveInfinity, 1},
                           New Double() {Double.MaxValue, Double.MaxValue, 1}, New Double() {0, 1, 0}}
            Dim ticks = XyzGeometryCore.TickAxis(axisInput(0), axisInput(1), axisInput(2))
            CollectionAssert.AreEqual({0.0, 0.0, -1.0, 0.0, 0.0}, ticks)
            Assert.AreEqual(0, Values(ticks).Length)
        Next
    End Sub

    Private Shared Function Values(tick As Double()) As Double()
        Return Enumerable.Range(0, CInt(tick(2)) + 1).Select(Function(i) tick(1) + i * tick(0)).ToArray()
    End Function
End Class
