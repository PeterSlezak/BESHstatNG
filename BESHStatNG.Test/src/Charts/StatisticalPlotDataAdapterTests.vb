Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports System.Reflection
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG
Imports StatisticalPlotReferenceFixtures

<TestClass>
Public Class StatisticalPlotDataAdapterTests
    Private Shared Function Value(Of T)(instance As Object, name As String) As T
        Dim flags = BindingFlags.NonPublic Or BindingFlags.Instance Or BindingFlags.Public
        Dim field = instance.GetType().GetField(name, flags)
        If field IsNot Nothing Then Return DirectCast(field.GetValue(instance), T)
        Return DirectCast(instance.GetType().GetProperty(name, flags).GetValue(instance), T)
    End Function
    <TestMethod>
    Public Sub RocWindowsAdapterRetainsFirstAndRepeatedStateAndReportShape()
        Dim groups As Double()() = {New Double() {5, 1, 3, 3}, New Double() {0, 2, 3}}
        Dim old As New RocDataReference(groups, {"a", "b"}), actual As New graphics.ROC(groups, {"a", "b"})
        For Each alpha In {0.05, 0.1}
            old = New RocDataReference(groups, {"a", "b"}) ' Fresh first-call oracle; the shipping accumulator is per calculation.
            old.compute(alpha) : actual.compute(alpha)
            GraphicsFoundationsCompatibilityTests.EqualValues({old.pAUC, old.pseAUC, old.pPvalue, old.pdelongSE},
                {Value(Of Double)(actual, "pAUC"), Value(Of Double)(actual, "pseAUC"), Value(Of Double)(actual, "pPvalue"), Value(Of Double)(actual, "pdelongSE")})
            For Each name In {"parCutOff", "parSensitivity", "parSpecificity", "par1minusSpec"}
                GraphicsFoundationsCompatibilityTests.EqualValues(Value(Of Double())(old, name), Value(Of Double())(actual, name))
            Next
            Assert.AreEqual(2, actual.wrapResults().Count)
            Assert.AreEqual(4604930618986332160L, BitConverter.DoubleToInt64Bits(Value(Of Double)(actual, "pAUC")), "Independent9/12 pair-count AUC")
            GraphicsFoundationsCompatibilityTests.Record("WINDOWS-ROC-" & alpha, {old.pAUC, old.pseAUC, old.pPvalue, old.pdelongSE}, {Value(Of Double)(actual, "pAUC"), Value(Of Double)(actual, "pseAUC"), Value(Of Double)(actual, "pPvalue"), Value(Of Double)(actual, "pdelongSE")})
        Next
        Dim invalid As Double()() = {New Double() {1}, New Double() {2, 3}}
        Dim oldError As New RocDataReference(invalid, Nothing), newError As New graphics.ROC(invalid, Nothing)
        Assert.AreEqual(GraphicsFoundationsCompatibilityTests.ExceptionType(Sub() oldError.compute()), GraphicsFoundationsCompatibilityTests.ExceptionType(Sub() newError.compute()))
        Assert.AreEqual(oldError.pAUC, Value(Of Double)(newError, "pAUC")) 'Partial state survives DeLong failure.
    End Sub

    <TestMethod>
    Public Sub NormalWindowsAdapterMatchesSourceWithIntentionalCopyBoundary()
        For Each line In {"SPSS", "OLS", "R", "unknown"}
            Dim legacy As New NormalPlotDataReference({3, 1, 2}, Nothing), wrapper As New graphics.NormalPlot({3, 1, 2}, Nothing)
            Assert.AreEqual(GraphicsFoundationsCompatibilityTests.ExceptionType(Sub() legacy.computeRefLIne(line)), GraphicsFoundationsCompatibilityTests.ExceptionType(Sub() wrapper.computeRefLIne(line)))
        Next
        For Each method In {"Blom", "Rankit", "Van Der Waerden"}
            For Each line In {"SPSS", "OLS", "R"}
                Dim values = {9.0, 1, 3, 3, 5, 2}, before = DirectCast(values.Clone(), Double())
                Dim old As New NormalPlotDataReference(DirectCast(values.Clone(), Double()), " A "), actual As New graphics.NormalPlot(values, " A ")
                GraphicsFoundationsCompatibilityTests.EqualValues(old.compute(method), actual.compute(method))
                GraphicsFoundationsCompatibilityTests.EqualValues(GraphicsFoundationsCompatibilityTests.Flat(old.computeRefLIne(line)), GraphicsFoundationsCompatibilityTests.Flat(actual.computeRefLIne(line)))
                GraphicsFoundationsCompatibilityTests.EqualValues(before, values)
                Assert.AreEqual(" A ", Value(Of String)(actual, "pvarName"))
                GraphicsFoundationsCompatibilityTests.Record("WINDOWS-QQ-" & method & "-" & line, GraphicsFoundationsCompatibilityTests.Flat(old.computeRefLIne(line)), GraphicsFoundationsCompatibilityTests.Flat(actual.computeRefLIne(line)))
                'Retain the Windows returned-vector alias contract while Core snapshots are immutable.
                Dim oldScores = old.compute(method), newScores = actual.compute(method)
                oldScores(0) = 7 : newScores(0) = 7
                GraphicsFoundationsCompatibilityTests.EqualValues(GraphicsFoundationsCompatibilityTests.Flat(old.computeRefLIne(line)), GraphicsFoundationsCompatibilityTests.Flat(actual.computeRefLIne(line)))
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub BoxHistogramAndLabelWindowsConsumers()
        Dim groups As Double()() = {New Double() {-5, -1, 0, 4}, New Double() {1, 2, 7}}
        Dim labels = {"same ", "same "}
        Dim box = DirectCast(Activator.CreateInstance(GetType(graphics.BoxPlot), BindingFlags.Instance Or BindingFlags.Public Or BindingFlags.NonPublic,
            Nothing, New Object() {groups, labels, Nothing, ""}, Nothing), graphics.BoxPlot)
        box.Calculate() : box.CalcForPlotting()
        CollectionAssert.AreEqual(labels, Value(Of String())(box, "pGroupNames"))
        labels(0) = "latest label"
        Dim snapshot = DirectCast(box.GetType().GetMethod("SnapshotGroupNames", BindingFlags.NonPublic Or BindingFlags.Instance).Invoke(box, Nothing), String())
        Assert.AreEqual("latest label", snapshot(0))
        snapshot(0) = "changed copy"
        Assert.AreEqual("latest label", Value(Of String())(box, "pGroupNames")(0))
        Assert.IsNotNull(box.wrapResults())
        For i As Integer = 0 To groups.Length - 1
            Dim segment = BoxSegmentsCore.Compute(box.Q1(i), box.Medians(i), box.Q3(i))
            GraphicsFoundationsCompatibilityTests.EqualValues({segment.Blank, segment.Median, segment.Q3, segment.Q3Minus, segment.MedianMinus},
                {Value(Of Double())(box, "pPlotBlank")(i), Value(Of Double())(box, "pPlotMedian")(i), Value(Of Double())(box, "pPlotQ3")(i), Value(Of Double())(box, "pPlotQ3Minus")(i), Value(Of Double())(box, "pPlotMedianMinus")(i)})
        Next
        Dim values = {8.0, 1, 4, 2, 9, 3, 6, 5}, before = DirectCast(values.Clone(), Double())
        Dim hist As New graphics.Histogram(values)
        CollectionAssert.AreEqual(HistogramDataCore.BinsCopy(values, "(Freedman-Diaconis)"), hist.compute(True, "(Freedman-Diaconis)", True))
        GraphicsFoundationsCompatibilityTests.EqualValues(before, values)
        hist.compute(True, "(Sturges)", False) : GraphicsFoundationsCompatibilityTests.EqualValues(before, values)
    End Sub

    <TestMethod>
    Public Sub ScatterXyzAndAxisWindowsConsumers()
        Dim data As Double(,) = {{3, 9}, {1, 4}, {7, 3}}
        Dim scatter = DirectCast(Activator.CreateInstance(GetType(graphics.ScatterPlotMatrix), BindingFlags.Instance Or BindingFlags.Public Or BindingFlags.NonPublic,
            Nothing, New Object() {data, New String() {"a", "a"}, Nothing, 0.4}, Nothing), graphics.ScatterPlotMatrix)
        scatter.settingInputs(False, True) : scatter.transformData()
        Dim old As New ScatterNormalizationReference With {.pData = data, .n = 3, .p = 2, .pMargin = 0.4, .pbDisplayRegLines = True}
        old.transformData()
        Assert.AreEqual(0.4, Value(Of Double)(scatter, "pMargin"))
        Dim independent As Double(,) = {{0.23333333333333334, 0.8}, {0.2, 0.7166666666666667}, {0.3, 0.7}}
        Dim scaled = Value(Of Double(,))(scatter, "ScaledData")
        For i = 0 To 2
            For j = 0 To 1
                Assert.AreEqual(independent(i, j), scaled(i, j), 2.0E-12, "Caller margin affine normalization retains source order")
            Next
        Next
        GraphicsFoundationsCompatibilityTests.EqualValues(GraphicsFoundationsCompatibilityTests.Flat(old.ScaledData), GraphicsFoundationsCompatibilityTests.Flat(Value(Of Double(,))(scatter, "ScaledData")))
        GraphicsFoundationsCompatibilityTests.EqualValues(old.x_regline, Value(Of Double())(scatter, "x_regline"))
        GraphicsFoundationsCompatibilityTests.EqualValues(old.y_regline, Value(Of Double())(scatter, "y_regline"))
        Dim xyz As New graphics.XYZscatter()
        Dim empty As New graphics.XYZscatter()
        empty.normalizedData()
        Assert.AreEqual(0, Value(Of Double())(empty, "x_norm").Length)
        xyz.dataInputs({1, 3, 5}, {0, 4, 8}, {-3, 1, 5})
        xyz.SetAxisLimitsX(-1, 7) : xyz.AxisDirectionInputs(True, False, True)
        xyz.GetType().GetMethod("getnorm", BindingFlags.NonPublic Or BindingFlags.Instance).Invoke(xyz, Nothing)
        Dim mins = Value(Of Double())(xyz, "raw_mins_"), spans = Value(Of Double())(xyz, "raw_ranges_"), directions = Value(Of Double())(xyz, "axis_dir_")
        GraphicsFoundationsCompatibilityTests.EqualValues(XyzDataCore.NormalizeAxis({1, 3, 5}, mins(0), spans(0), directions(0), 3), Value(Of Double())(xyz, "x_norm"))
        For Each bounds In New Double()() {New Double() {0, 0}, New Double() {-3, 8}, New Double() {8, -3}, New Double() {0.000001, 0.000009}, New Double() {1.0E+12, 9.0E+12}, New Double() {-0.0, 0.0}}
            Dim expected = ChartAxisScalingCore.Compute(bounds(0), bounds(1)), adapter = graphics.ChartingFunc.ChartScaling(bounds(0), bounds(1))
            GraphicsFoundationsCompatibilityTests.EqualValues({expected.Min, expected.Max, expected.Scale}, {adapter.Min, adapter.Max, adapter.Scale})
        Next
    End Sub
End Class
