Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Globalization
Imports System.Linq
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG

''' <summary>Framework API forwarding tests; no Excel process or chart required.</summary>
<TestClass>
Public Class PolarPlotFacadeTests
    <DataTestMethod>
    <DataRow("en-US", "number", "1.0000000000000002")>
    <DataRow("sk-SK", "číslo", "1,0000000000000002")>
    Public Sub EditableLegendSeriesUsesResolvedTypedCaptions(displayLanguage As String, qualifier As String, precise As String)
        Dim originalCulture = CultureInfo.CurrentCulture
        Dim originalUiCulture = CultureInfo.CurrentUICulture
        Try
            Dim displayCulture = CultureInfo.GetCultureInfo(displayLanguage)
            CultureInfo.CurrentCulture = displayCulture
            CultureInfo.CurrentUICulture = displayCulture
            Dim literal = $"1 ({qualifier})"
            Dim nextOne = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(1.0R) + 1L)
            Dim result = PolarPlot.CreateGrouped({2, 2, 2, 2, 2, 2}, {0, 90, 180, 270, 45, 135},
                New Object() {1.0R, "1", literal, nextOne, "A", "a"},
                New PolarPlotOptions With {.ConnectPoints = False, .RadialTickInterval = 0.5R}).Compute()
            Dim mock As New LegacyInteropChartCommandTests.NativeCommands
            PolarPlotExcel.AddChart(mock.Native(Of Microsoft.Office.Interop.Excel.Worksheet)(), result,
                                    New PolarPlotAppearance(), 20, 20, 560, 560)
            Dim observations = mock.Series.Skip(mock.Series.Count - result.GroupCount).ToArray()
            Dim expected As String() = {literal & " [2]", "1 (text)", literal, $"{precise} ({qualifier})", "A", "a"}
            CollectionAssert.AreEqual(expected, observations.Select(Function(series) series.Name).ToArray())
            CollectionAssert.AreEqual(New Integer() {8, 1, 3, 2, -4168, 9},
                                      observations.Select(Function(series) series.Marker).ToArray())
            For i = 0 To observations.Length - 1
                Dim group = result.GroupSeries(i)
                CollectionAssert.AreEqual(New Integer() {i}, group.SourceIndices)
                LegacyInteropChartCommandTests.Bits(group.MarkerSeries.XValues, observations(i).X)
                LegacyInteropChartCommandTests.Bits(group.MarkerSeries.YValues, observations(i).Y)
            Next
            Assert.AreEqual(2.0R, result.RadialMaximum)
            Assert.AreEqual(4, result.GridCircles.Length)
            Assert.AreEqual(8, result.Spokes.Length)
            Assert.AreEqual(0, mock.Deletes)
            Console.WriteLine(displayLanguage & ": " & String.Join(" | ", observations.Select(Function(series) series.Name)))
        Finally
            CultureInfo.CurrentCulture = originalCulture
            CultureInfo.CurrentUICulture = originalUiCulture
        End Try
    End Sub

    <TestMethod>
    <TestCategory("Polar-Compatibility")>
    Public Sub ConstructorAndCompute_ForwardToPortableEngine()
        Dim radii As Double() = {2, Double.NaN, 5}
        Dim angles As Double() = {0, 90, 180}
        Dim options As New PolarPlotOptions With {
            .RadialMinimum = 0, .RadialMaximum = 10,
            .ZeroAngle = PolarZeroAngle.North,
            .Rotation = PolarRotation.Clockwise}
        Dim actual As PolarPlotResult = New PolarPlot(radii, angles, options).Compute()
        Dim expected As PolarPlotResult = New PolarPlotCore(radii, angles, options).Compute()
        Assert.AreEqual(expected.ValidPointCount, actual.ValidPointCount)
        Assert.AreEqual(expected.MissingPointCount, actual.MissingPointCount)
        Assert.AreEqual(expected.GroupCount, actual.GroupCount)
        Assert.AreEqual(expected.Spokes.Length, actual.Spokes.Length)
        For i As Integer = 0 To radii.Length - 1
            Assert.AreEqual(expected.Points(i).IsMissing, actual.Points(i).IsMissing)
            If actual.Points(i).IsPlottable Then
                Assert.AreEqual(expected.Points(i).X, actual.Points(i).X, 0.0000000001R)
                Assert.AreEqual(expected.Points(i).Y, actual.Points(i).Y, 0.0000000001R)
            End If
        Next
    End Sub

    <TestMethod>
    <TestCategory("Polar-Compatibility")>
    Public Sub CreateGrouped_PreservesReturnTypeAndGroupGeometry()
        Dim radius As Double() = {1, 2, 3, 4}
        Dim angle As Double() = {0, 90, 180, 270}
        Dim groups As Object() = {"B", "A", "B", "A"}
        Dim actualModel As PolarPlot = PolarPlot.CreateGrouped(radius, angle, groups)
        Dim expectedModel As PolarPlotCore = PolarPlotCore.CreateGrouped(radius, angle, groups)
        Dim actual As PolarPlotResult = actualModel.Compute()
        Dim expected As PolarPlotResult = expectedModel.Compute()
        Assert.AreEqual(2, actual.GroupCount)
        Assert.AreEqual(expected.GroupCount, actual.GroupCount)
        For i As Integer = 0 To 1
            Assert.AreEqual(expected.GroupSeries(i).Name, actual.GroupSeries(i).Name)
            CollectionAssert.AreEqual(expected.GroupSeries(i).SourceIndices,
                                      actual.GroupSeries(i).SourceIndices)
        Next
        Assert.ThrowsException(Of ArgumentNullException)(
            Sub() PolarPlot.CreateGrouped(radius, angle, Nothing))
    End Sub
End Class
