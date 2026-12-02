Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel=Microsoft.Office.Interop.Excel

<TestClass><DoNotParallelize>
Public Class SpecialtySeriesIdentityCommandTests
    <TestMethod>
    Public Sub ManagedRecorderRejectsZeroSeriesIndexWithoutNativeActivation()
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands
        Dim series=commands.Native(Of InteropExcel.SeriesCollection)()
        series.NewSeries()
        Dim failure=Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() series.Item(0))
        StringAssert.Contains(failure.Message,"index=0")
        CollectionAssert.AreEqual(New Integer(){0},commands.SeriesLookups)
        Assert.AreEqual(1,commands.Series.Count)
        Assert.IsNull(AppGlobals.app)
    End Sub

    'Direct Interop.Item is one based. The actual VB collection(expression) route
    'uses IEnumerable selection with a zero-based ordinal. The real managed enumerator
    'must select the exact most recently created Series identity, preserving geometry.
    <DataTestMethod><DataRow("")><DataRow("annotation")><DataRow("NewSeries")><DataRow("Values")>
    Public Sub ActualKiteUsesEachReturnedSeriesIdentityAndRetiresOnlyOwnedChartOnFailure(fault As String)
        Dim values=New Double(,){{4,100},{Double.NaN,25},{16,0}}
        Dim options As New KiteChartOptions With {.ScaleMode=KiteScaleMode.PerSeriesMaximum,.ValueTransform=KiteValueTransform.SquareRoot,.MissingValueMode=KiteMissingValueMode.Zero}
        Dim prepared=KiteChartCore.Compute(values,{"first","second"},New String(){"A","B","C"},options)
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands With {
            .FailAlternativeText=fault="annotation",.FailNewSeriesAt=If(fault="NewSeries",3,0),.FailValuesSeriesOrdinal=If(fault="Values",3,0)}
        Dim prior As New LegacyInteropChartCommandTests.NativeCommands
        Dim run As Action=Sub()
            Try
                KiteChartExcel.AddChart(commands.Native(Of InteropExcel.Worksheet)(),prepared,New KiteChartAppearance With {.ChartTitle="Synthetic kite"})
            Finally
                LegacyInteropChartCommandTests.Capture("kite-native-attempt-" & If(fault="","success",fault) & "-" & DateTime.UtcNow.Ticks & ".txt",commands)
            End Try
        End Sub
        If fault<>"" Then
            Dim failure=Assert.ThrowsException(Of InvalidOperationException)(run)
            StringAssert.Contains(failure.Message,If(fault="annotation","annotation",fault))
            Assert.AreEqual(1,commands.Deletes)
            Assert.AreEqual(If(fault="annotation",1,0),commands.AlternativeWrites)
        Else
            run()
            Assert.AreEqual(10,commands.Series.Count,"Each stored kite has exactly area, mask, lower outline, center and label series.")
            Assert.AreEqual(10,commands.NewSeriesAttempts)
            Assert.AreEqual(0,commands.SeriesLookups.Count,"VB Enumerable selection must not request direct Interop.Item(0).")
            CollectionAssert.AreEqual(Enumerable.Range(1,10).ToArray(),commands.NamedSeriesOrdinals,"The actual Name setters target the exact last-created series, independently of visited LINQ enumeration items.")
            For group=0 To 1
                Dim original=prepared.Series(group),offset=group*5
                Assert.AreEqual(original.Name,commands.Series(offset).Name)
                Assert.AreEqual(original.Name & " mask",commands.Series(offset+1).Name)
                Assert.AreEqual(original.Name & " lower outline",commands.Series(offset+2).Name)
                Assert.AreEqual(original.Name & " centre line",commands.Series(offset+3).Name)
                Assert.AreEqual(original.Name & " label",commands.Series(offset+4).Name)
                For role=0 To 3
                    CollectionAssert.AreEqual(prepared.Categories,commands.Series(offset+role).X)
                Next
                LegacyInteropChartCommandTests.Bits(original.UpperBoundary,commands.Series(offset).Y)
                LegacyInteropChartCommandTests.Bits(original.LowerBoundary,commands.Series(offset+1).Y)
                LegacyInteropChartCommandTests.Bits(original.LowerBoundary,commands.Series(offset+2).Y)
                LegacyInteropChartCommandTests.Bits(original.CenterLineValues,commands.Series(offset+3).Y)
                Assert.AreEqual(original.Name,commands.Series(offset+4).Labels(1))
            Next
            StringAssert.Contains(commands.Description,"Per-series maximum width scaling")
            StringAssert.Contains(commands.Description,"magnitudes are not comparable across series")
            StringAssert.Contains(commands.Description,"Square-root transform")
            StringAssert.Contains(commands.Description,"missing observations at zero width")
            Assert.AreEqual(prepared.AxisMinimum,commands.AxisValues("-2:set_MinimumScale"))
            Assert.AreEqual(prepared.AxisMaximum,commands.AxisValues("-2:set_MaximumScale"))
            Assert.AreEqual(0,commands.Deletes)
            LegacyInteropChartCommandTests.Capture("kite-native-returned-series.txt",commands)
        End If
        Assert.AreEqual(1,commands.Allocations)
        Assert.AreEqual(0,prior.Deletes)
        Assert.AreEqual(4.0R,values(0,0)) : Assert.IsTrue(Double.IsNaN(values(1,0)))
        Assert.AreEqual(16.0R,values(2,0)) : Assert.AreEqual(100.0R,values(0,1))
        Assert.AreEqual(KiteScaleMode.PerSeriesMaximum,prepared.Options.ScaleMode)
        Assert.IsNull(AppGlobals.app)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualPolarCommandsKeepRadiansClockwiseNorthAndExactStoredCoordinates(annotationFault As Boolean)
        Dim radius=New Double(){1,2,3},angles=New Double(){0,Math.PI/2,Math.PI}
        Dim options As New PolarPlotOptions With {.AngleUnit=PolarAngleUnit.Radians,.Rotation=PolarRotation.Clockwise,.ZeroAngle=PolarZeroAngle.North,.ConnectPoints=False}
        Dim prepared=New PolarPlotCore(radius,angles,options).Compute()
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands With {.FailAlternativeText=annotationFault},prior As New LegacyInteropChartCommandTests.NativeCommands
        Dim run As Action=Sub() PolarPlotExcel.AddChart(commands.Native(Of InteropExcel.Worksheet)(),prepared,New PolarPlotAppearance With {.ChartTitle="Synthetic polar"},20,20,600,500)
        If annotationFault Then
            Assert.ThrowsException(Of InvalidOperationException)(run)
            Assert.AreEqual(1,commands.Deletes)
        Else
            run()
            Dim data=commands.Series.Single(Function(item) item.Name="Data")
            LegacyInteropChartCommandTests.Bits(prepared.GroupSeries(0).MarkerSeries.XValues,data.X)
            LegacyInteropChartCommandTests.Bits(prepared.GroupSeries(0).MarkerSeries.YValues,data.Y)
            StringAssert.Contains(commands.Description,"Angle unit: Radians")
            StringAssert.Contains(commands.Description,"zero angle points North")
            StringAssert.Contains(commands.Description,"positive angles run clockwise")
            StringAssert.Contains(commands.Description,"no confidence limits")
            For Each key In New String(){"-1","-2"}
                Assert.AreEqual(-prepared.CartesianExtent,commands.AxisValues(key & ":set_MinimumScale"))
                Assert.AreEqual(prepared.CartesianExtent,commands.AxisValues(key & ":set_MaximumScale"))
            Next
            Assert.IsTrue(commands.SeriesLookups.All(Function(index) index>=1))
            Assert.AreEqual(0,commands.Deletes)
            LegacyInteropChartCommandTests.Capture("polar-native-direction-unit.txt",commands)
        End If
        Assert.AreEqual(1,commands.Allocations)
        Assert.AreEqual(1,commands.AlternativeWrites)
        Assert.AreEqual(0,prior.Deletes)
        CollectionAssert.AreEqual(New Double(){1,2,3},radius)
        CollectionAssert.AreEqual(New Double(){0,Math.PI/2,Math.PI},angles)
        Assert.IsNull(AppGlobals.app)
    End Sub
End Class
