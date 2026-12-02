Option Explicit On
Option Strict On
Option Infer On
Imports System
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class DescriptiveChartDirectionTests
    <DataTestMethod><DataRow(0,0,0)><DataRow(1,1,1)><DataRow(0,2,1)>
    Public Sub KiteCapturesActualScalingTransformAndMissingPolicyWithoutChangingWidths(scale As Integer, transform As Integer, missing As Integer)
        Dim options As New KiteChartOptions With {.ScaleMode=CType(scale,KiteScaleMode), .ValueTransform=CType(transform,KiteValueTransform), .MissingValueMode=CType(missing,KiteMissingValueMode)}
        Dim result = KiteChartCore.Compute(New Double(,){{1,4},{9,16}},options:=options)
        Dim before = result.Series.SelectMany(Function(s) s.HalfWidths).Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray()
        options.ScaleMode = If(scale=0,KiteScaleMode.PerSeriesMaximum,KiteScaleMode.CommonMaximum)
        Dim text = LegacyChartDescriptions.KiteMeaning(result)
        StringAssert.Contains(text,If(scale=0,"Common-maximum","Per-series maximum"))
        If scale=1 Then StringAssert.Contains(text,"magnitudes are not comparable across series")
        StringAssert.Contains(text,If(transform=0,"no transform",If(transform=1,"Square-root","Log(1 + value)")))
        StringAssert.Contains(text,If(missing=0,"Missing observations remain gaps","zero width"))
        CollectionAssert.AreEqual(before,result.Series.SelectMany(Function(s) s.HalfWidths).Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray())
    End Sub

    <DataTestMethod><DataRow(1,1,1)><DataRow(0,0,0)><DataRow(2,1,3)><DataRow(1,0,2)>
    Public Sub PolarNamesActualUnitZeroAndRotationWithoutChangingPreparedCoordinates(unit As Integer, rotation As Integer, zero As Integer)
        Dim options As New PolarPlotOptions With {.AngleUnit=CType(unit,PolarAngleUnit), .Rotation=CType(rotation,PolarRotation), .ZeroAngle=CType(zero,PolarZeroAngle)}
        Dim result = New PolarPlotCore(New Double(){1,2},New Double(){0,1},options).Compute()
        Dim before = result.Points.SelectMany(Function(p) New Double(){p.X,p.Y}).Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray()
        options.ZeroAngle = If(zero=0,PolarZeroAngle.East,PolarZeroAngle.North)
        Dim text = LegacyChartDescriptions.PolarMeaning(result)
        StringAssert.Contains(text,"Angle unit: " & CType(unit,PolarAngleUnit).ToString())
        StringAssert.Contains(text,"zero angle points " & CType(zero,PolarZeroAngle).ToString())
        StringAssert.Contains(text,CType(rotation,PolarRotation).ToString().ToLowerInvariant())
        CollectionAssert.AreEqual(before,result.Points.SelectMany(Function(p) New Double(){p.X,p.Y}).Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray())
    End Sub
End Class
