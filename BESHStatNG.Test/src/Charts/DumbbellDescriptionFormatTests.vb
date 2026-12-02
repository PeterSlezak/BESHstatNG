Option Explicit On
Option Strict On
Option Infer On
Imports System
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass><DoNotParallelize>
Public Class DumbbellDescriptionFormatTests
    <DataTestMethod><DataRow("")><DataRow("sk-SK")>
    Public Sub ActualNativeDescriptionUsesExistingDateDisplayWithoutChangingStoredCoordinates(culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim first = New DateTime(2026, 1, 1), second = New DateTime(2026, 1, 3)
            Dim result = DumbbellPlotCore.Compute(New String(){"Observation Ω"}, New DateTime(){first}, New DateTime(){second})
            Assert.AreEqual(DumbbellAxisValueKind.DateValue, result.AxisValueKind)
            Dim before = result.Categories.SelectMany(Function(c) New Long(){BitConverter.DoubleToInt64Bits(c.FirstValue), BitConverter.DoubleToInt64Bits(c.SecondValue)}).ToArray()
            Dim appearance As New DumbbellPlotAppearance With {.ChartTitle="", .FirstSeriesName="Before", .SecondSeriesName="After", .EndpointValueDisplayFormat="yyyy-MM-dd"}
            Dim text = DumbbellPlotExcel.DescribeDumbbell(result, appearance)
            StringAssert.Contains(text, "Dumbbell plot")
            StringAssert.Contains(text, "Observation Ω: Before=2026-01-01; After=2026-01-03")
            CollectionAssert.AreEqual(before, result.Categories.SelectMany(Function(c) New Long(){BitConverter.DoubleToInt64Bits(c.FirstValue), BitConverter.DoubleToInt64Bits(c.SecondValue)}).ToArray())
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub NumericDescriptionUsesRequestedDisplayFormatWithoutRoundingGeometry()
        Dim result = DumbbellPlotCore.Compute(New String(){"Observation"}, New Double(){1.234567}, New Double(){2.345678})
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.InvariantCulture
            Dim before = result.Categories.SelectMany(Function(c) New Long(){BitConverter.DoubleToInt64Bits(c.FirstValue), BitConverter.DoubleToInt64Bits(c.SecondValue)}).ToArray()
            Dim text = DumbbellPlotExcel.DescribeDumbbell(result, New DumbbellPlotAppearance With {.FirstSeriesName="Before", .SecondSeriesName="After", .EndpointValueDisplayFormat="0.00"})
            StringAssert.Contains(text, "Observation: Before=1.23; After=2.35")
            CollectionAssert.AreEqual(before, result.Categories.SelectMany(Function(c) New Long(){BitConverter.DoubleToInt64Bits(c.FirstValue), BitConverter.DoubleToInt64Bits(c.SecondValue)}).ToArray())
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub
End Class
