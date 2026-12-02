Option Explicit On
Option Strict On
Imports System
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ChartPaletteTests
    <DataTestMethod>
    <DataRow(3, 0, 128, 0)> <DataRow(5, 128, 112, 0)> <DataRow(6, 0, 128, 144)>
    <DataRow(7, 128, 122, 68)> <DataRow(8, 192, 96, 0)> <DataRow(14, 145, 145, 145)> <DataRow(15, 130, 130, 130)>
    Public Sub OnlyMeasuredLowContrastSwatchesHaveTheAuthorizedSubstitution(index As Integer, red As Integer, green As Integer, blue As Integer)
        Assert.AreEqual(red Or (green << 8) Or (blue << 16), graphics.GetColor(index))
        Assert.AreEqual(255, graphics.GetColor(1))
        Assert.AreEqual(255 << 16, graphics.GetColor(2))
        Assert.AreEqual(255 Or (255 << 16), graphics.GetColor(4))
        Assert.AreEqual(210 Or (105 << 8) Or (30 << 16), graphics.GetColor(9))
        Assert.AreEqual(238 Or (92 << 8) Or (66 << 16), graphics.GetColor(10))
        Assert.AreEqual(128 << 16, graphics.GetColor(11))
        Assert.AreEqual(50 Or (50 << 8) Or (50 << 16), graphics.GetColor(12))
        Assert.AreEqual(100 Or (100 << 8) Or (100 << 16), graphics.GetColor(13))
        Assert.AreEqual(0, graphics.GetColor(16))
    End Sub

    <DataTestMethod> <DataRow(0,16)> <DataRow(17,1)> <DataRow(Integer.MinValue,16)> <DataRow(Integer.MaxValue,15)>
    Public Sub RepeatedFallbackUsesStableColorWithoutClockOrOverflow(index As Integer, expectedOrdinal As Integer)
        For repetition = 1 To 3
            Assert.AreEqual(graphics.GetColor(expectedOrdinal), graphics.GetColor(index))
        Next
    End Sub

    <TestMethod>
    Public Sub ImportantGraphicsHaveAtLeastThreeToOneAnalyticalContrastOnWhite()
        For index = 1 To 16
            Dim color = graphics.GetColor(index)
            Dim luminance = 0.2126 * Linear(color And 255) + 0.7152 * Linear((color >> 8) And 255) + 0.0722 * Linear((color >> 16) And 255)
            Assert.IsTrue(1.05 / (luminance + 0.05) >= 3, "Default-white graphic contrast at palette ordinal " & index)
        Next
    End Sub

    Private Shared Function Linear(value As Integer) As Double
        Dim channel = value / 255.0R
        Return If(channel <= 0.04045R, channel / 12.92R, Math.Pow((channel + 0.055R) / 1.055R, 2.4R))
    End Function
End Class
