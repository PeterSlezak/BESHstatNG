Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG.Core, BESHStatNG
Imports MultivariatePlotReferenceFixtures
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class MultivariatePlotDataAdapterTests
    Private Shared Sub EqualFields(old As Object, actual As Object, ParamArray names() As String)
        For Each name In names
            Dim a = XyzAndScatterGeometryCompatibilityTests.Field(Of Object)(old, name), b = XyzAndScatterGeometryCompatibilityTests.Field(Of Object)(actual, name)
            If TypeOf a Is Double() Then
                NormalAndRocGeometryCases.EqualBits(DirectCast(a, Double()), DirectCast(b, Double()))
            ElseIf TypeOf a Is Double(,) Then
                NormalAndRocGeometryCases.EqualBits(DirectCast(a, Double(,)).Cast(Of Double)().ToArray(), DirectCast(b, Double(,)).Cast(Of Double)().ToArray())
            ElseIf TypeOf a Is String() Then
                CollectionAssert.AreEqual(DirectCast(a, String()), DirectCast(b, String()))
            ElseIf TypeOf a Is Integer() Then
                CollectionAssert.AreEqual(DirectCast(a, Integer()), DirectCast(b, Integer()))
            Else
                Assert.AreEqual(a, b, name)
            End If
        Next
    End Sub
    <DataTestMethod><DataRow(0)><DataRow(1)><DataRow(2)><DataRow(3)><DataRow(4)><DataRow(5)><DataRow(6)><DataRow(7)><DataRow(8)><DataRow(9)>
    Public Sub ActualXyzNumericsAndPartialState(fixture As Integer)
        For flip As Integer = 0 To 7
            Dim raw = XyzAndScatterGeometryCompatibilityTests.Inputs(fixture), old As New XyzPlotGeometryReference, actual As New graphics.XYZscatter
            For Each obj As Object In New Object() {old, actual}
                XyzAndScatterGeometryCompatibilityTests.Invoke(obj, "dataInputs", raw, raw.Reverse().ToArray(), raw.Select(Function(v) 2 * v).ToArray())
                XyzAndScatterGeometryCompatibilityTests.Invoke(obj, "AxisDirectionInputs", (flip And 1) <> 0, (flip And 2) <> 0, (flip And 4) <> 0)
                XyzAndScatterGeometryCompatibilityTests.Invoke(obj, "ScaleAxis", flip Mod 2 = 0)
            Next
            Dim legacyTickFailed As Boolean = False
            For repeat As Integer = 0 To 2
                For Each obj As Object In New Object() {old, actual}
                    XyzAndScatterGeometryCompatibilityTests.Invoke(obj, "rotationAndZoomInputs", CDbl(repeat * 25), CDbl(50 - repeat * 40), CDbl(50 + repeat * 30), CDbl(repeat * 90), CDbl(repeat * 45))
                Next
                For Each method In {"get_rotations", "cut_planes", "cage_data", "tick_marks_data", "get_gridlines", "normalizedData"}
                    Dim e = GraphicsFoundationsCompatibilityTests.ExceptionType(Sub() XyzAndScatterGeometryCompatibilityTests.Invoke(old, method))
                    Dim a = GraphicsFoundationsCompatibilityTests.ExceptionType(Sub() XyzAndScatterGeometryCompatibilityTests.Invoke(actual, method))
                    EqualFields(old, actual, "raw_mins_", "raw_ranges_", "rot_1", "rot_2", "x_norm", "y_norm", "z_norm",
                                "xs_norm_data", "ys_norm_data", "error_bars", "xs_cage", "ys_cage",
                                "xs_cutplane_x", "ys_cutplane_x", "xs_cutplane_y", "ys_cutplane_y", "xs_cutplane_z", "ys_cutplane_z")
                    If method = "tick_marks_data" AndAlso e IsNot Nothing Then
                        Assert.IsNull(a)
                        XyzAndScatterGeometryCompatibilityTests.AssertCorrectedLegacyTickFailure(fixture, e,
                            XyzAndScatterGeometryCompatibilityTests.Field(Of Double())(actual, "ftn"),
                            XyzAndScatterGeometryCompatibilityTests.Field(Of Double())(actual, "tsn"),
                            XyzAndScatterGeometryCompatibilityTests.Field(Of Double())(actual, "tx"),
                            XyzAndScatterGeometryCompatibilityTests.Field(Of Double())(actual, "axis_dir_"))
                        legacyTickFailed = True
                        Exit For
                    End If
                    Assert.AreEqual(e, a, method)
                    If Not legacyTickFailed Then
                        EqualFields(old, actual, "ts", "ft", "tx", "ftn", "tsn", "xs_x_axisticks", "ys_x_axisticks",
                                    "xs_y_axisticks", "ys_y_axisticks", "xs_z_axisticks", "ys_z_axisticks",
                                    "x_tick_labels", "y_tick_labels", "z_tick_labels",
                                    "xs_xy_x_gridline", "ys_xy_x_gridline", "xs_xy_y_gridline", "ys_xy_y_gridline",
                                    "xs_xz_x_gridline", "ys_xz_x_gridline", "xs_xz_z_gridline", "ys_xz_z_gridline",
                                    "xs_yz_y_gridline", "ys_yz_y_gridline", "xs_yz_z_gridline", "ys_yz_z_gridline")
                    End If
                    If e IsNot Nothing Then Exit For
                Next
            Next
        Next
    End Sub
    <TestMethod>
    Public Sub ActualXyzObjectBoundsManualLimitsMutationAndGroups()
        Dim old As New XyzPlotGeometryReference, actual As New graphics.XYZscatter, raw = {-1.0, 0, 2}, labels = {"z", "a", "z"}
        Dim legacySphere As New SphereWireGeometryReference(2, 3, 4, 8), sphere As New graphics.WireSphere3D(2, 3, 4, 8)
        Dim legacyEllipsoid As New EllipsoidWireGeometryReference(-5, -3, 0, 2, 8, 4), ellipsoid As New graphics.WireEllipsoid3D(-5, -3, 0, 2, 8, 4)
        old.AddObject(legacySphere) : old.AddObject(legacyEllipsoid)
        XyzAndScatterGeometryCompatibilityTests.Invoke(actual, "AddObject", sphere) : XyzAndScatterGeometryCompatibilityTests.Invoke(actual, "AddObject", ellipsoid)
        For repeat As Integer = 0 To 2
            legacySphere.Diameter += 1 : sphere.Diameter += 1
            For Each obj As Object In New Object() {old, actual}
                XyzAndScatterGeometryCompatibilityTests.Invoke(obj, "dataInputs", raw, raw, raw)
                XyzAndScatterGeometryCompatibilityTests.Invoke(obj, "ScaleAxis", True)
                XyzAndScatterGeometryCompatibilityTests.Invoke(obj, "SetGroups", DirectCast(labels, Object))
                XyzAndScatterGeometryCompatibilityTests.Invoke(obj, "SetDataLabels", DirectCast(labels, Object))
                XyzAndScatterGeometryCompatibilityTests.Invoke(obj, "SetAxisLimitsX", -10.0, 10.0)
                XyzAndScatterGeometryCompatibilityTests.Invoke(obj, "get_rotations")
            Next
            EqualFields(old, actual, "raw_mins_", "raw_ranges_", "x_scale_ratio", "y_scale_ratio", "z_scale_ratio", "DataLabels_", "Groups", "pgrpIds", "pgrpCounts", "bGroups")
            raw(0) -= 1
            Dim a() As Object = {0.0, 0.0, 0.0, 0.0, 0.0, 0.0}, b = DirectCast(a.Clone(), Object())
            XyzAndScatterGeometryCompatibilityTests.Invoke(sphere, "GetRawBounds", a) : XyzAndScatterGeometryCompatibilityTests.Invoke(legacySphere, "GetRawBounds", b)
            CollectionAssert.AreEqual(a, b)
        Next
        old.ClearObjects() : actual.ClearObjects() : old.ClearAllAxisLimits() : actual.ClearAllAxisLimits()
        For Each obj As Object In New Object() {old, actual}
            XyzAndScatterGeometryCompatibilityTests.Invoke(obj, "RecomputeAxisBoundsIncludingObjects")
        Next
        EqualFields(old, actual, "raw_mins_", "raw_ranges_")
        Assert.AreEqual(GraphicsFoundationsCompatibilityTests.ExceptionType(Sub() old.SetAxisLimitsX(2, 1)), GraphicsFoundationsCompatibilityTests.ExceptionType(Sub() actual.SetAxisLimitsX(2, 1)))
        For Each x As Double() In New Double()() {Nothing, New Double() {1, 2}}
            Dim e = GraphicsFoundationsCompatibilityTests.ExceptionType(Sub()
                                                     old.dataInputs(x, {1.0}, {1.0}) : old.normalizedData()
                                                 End Sub)
            Dim a = GraphicsFoundationsCompatibilityTests.ExceptionType(Sub()
                                                     actual.dataInputs(x, {1.0}, {1.0}) : actual.normalizedData()
                                                 End Sub)
            Assert.AreEqual(e, a)
        Next
    End Sub
    <DataTestMethod><DataRow(1)><DataRow(2)><DataRow(3)><DataRow(4)>
    Public Sub ActualScatterForcedMarginAndFeatureState(p As Integer)
        Dim data(4, p - 1) As Double
        For i As Integer = 0 To 4
            For j As Integer = 0 To p - 1
                data(i, j) = i * i - j * i
            Next
        Next
        Dim names = Enumerable.Repeat("same", p).ToArray(), old As New ScatterPlotGeometryReference(data, names, Nothing, 0.37)
        ' Change only this comparison instance's obsolete forced margin; keep the frozen helper immutable.
        GetType(ScatterPlotGeometryReference).GetField("pMargin", BindingFlags.Instance Or BindingFlags.NonPublic).SetValue(old, 0.37)
        Dim actual = Activator.CreateInstance(GetType(graphics.ScatterPlotMatrix), BindingFlags.Instance Or BindingFlags.Public Or BindingFlags.NonPublic, Nothing, New Object() {data, names, Nothing, 0.37}, Nothing)
        For Each corr In {True, False, True}
            For Each showRegression As Boolean In {True, False}
                For Each obj As Object In New Object() {old, actual}
                    XyzAndScatterGeometryCompatibilityTests.Invoke(obj, "settingInputs", corr, showRegression)
                    XyzAndScatterGeometryCompatibilityTests.Invoke(obj, "transformData")
                Next
                EqualFields(old, actual, "pMargin", "ScaledData", "CorrMatrix", "x_var_labels", "x_corr_labels", "y_corr_labels", "x_regline", "y_regline")
                EqualFields(old, actual, "pbDisplayCorrCoef", "pbDisplayRegLines")
                AssertScatterCoordinates(data, actual, 0.37, showRegression)
            Next
        Next
        Assert.AreEqual(0.37, XyzAndScatterGeometryCompatibilityTests.Field(Of Double)(actual, "pMargin"))
        ' Existing constructor accepts these margins; verify normalization without adding admission policy.
        For Each margin In {-0.2, 0.0, 0.5}
            Dim boundary = Activator.CreateInstance(GetType(graphics.ScatterPlotMatrix), BindingFlags.Instance Or BindingFlags.Public Or BindingFlags.NonPublic, Nothing, New Object() {data, names, Nothing, margin}, Nothing)
            XyzAndScatterGeometryCompatibilityTests.Invoke(boundary, "settingInputs", False, False)
            XyzAndScatterGeometryCompatibilityTests.Invoke(boundary, "transformData")
            Assert.AreEqual(margin, XyzAndScatterGeometryCompatibilityTests.Field(Of Double)(boundary, "pMargin"))
            AssertScatterCoordinates(data, boundary, margin, False)
        Next
    End Sub

    Private Shared Sub AssertScatterCoordinates(data As Double(,), actual As Object, margin As Double, regression As Boolean)
        Dim n = data.GetLength(0), p = data.GetLength(1), expected(n - 1, p - 1) As Double
        Dim scaled = XyzAndScatterGeometryCompatibilityTests.Field(Of Double(,))(actual, "ScaledData")
        For j = 0 To p - 1
            Dim jj As Integer = j
            Dim column = Enumerable.Range(0, n).Select(Function(i) data(i, jj)).ToArray(), minimum = column.Min(), span = column.Max() - minimum
            For i = 0 To n - 1
                expected(i, j) = j / CDbl(p) + margin / p + (data(i, j) - minimum) / span * (1 - 2 * margin) / p
                Assert.AreEqual(expected(i, j), scaled(i, j), 0.000000000002, "Independent affine normalization preserves row/variable identity")
            Next
        Next
        If Not regression Then Return
        Dim xs = XyzAndScatterGeometryCompatibilityTests.Field(Of Double())(actual, "x_regline"), ys = XyzAndScatterGeometryCompatibilityTests.Field(Of Double())(actual, "y_regline"), index = 0
        For i = 0 To p - 1
            Dim ii As Integer = i
            For j = 0 To p - 1
                Dim jj As Integer = j
                If i = j Then Continue For
                Dim meanX = Enumerable.Range(0, n).Average(Function(r) expected(r, ii)), meanY = Enumerable.Range(0, n).Average(Function(r) expected(r, jj))
                Dim cross = Enumerable.Range(0, n).Sum(Function(r) (expected(r, ii) - meanX) * (expected(r, jj) - meanY))
                Dim variance = Enumerable.Range(0, n).Sum(Function(r) (expected(r, ii) - meanX) ^ 2)
                Dim slope = cross / variance, intercept = meanY - slope * meanX
                For Each x In New Double() {(i + margin) / p, (i + 1 - margin) / p}
                    Assert.AreEqual(x, xs(index), 0.000000000002)
                    Assert.AreEqual(intercept + slope * x, ys(index), 0.000000000002)
                    index += 1
                Next
                Assert.AreEqual(-100.0, xs(index)) : Assert.AreEqual(-100.0, ys(index)) : index += 1
            Next
        Next
        Assert.AreEqual(index, xs.Length) : Assert.AreEqual(index, ys.Length)
    End Sub
End Class
