Option Explicit On
Option Strict On
Option Infer On
Imports BESHStatNG.Core.Multivariate
Imports System
Imports System.Linq
Imports System.Threading.Tasks
Imports BESHStatNG, BESHStatNG.Core
Imports FrozenMultivariateChart
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class MultivariateGeometryTests
    <DataTestMethod><DataRow(0.0)><DataRow(0.25)><DataRow(0.5)><DataRow(0.75)><DataRow(1.0)><DataRow(Double.NaN)>
    Public Sub BiplotUsesOriginalEigenvalueScaling(c As Double)
        Dim model = MultivariateGeometryCases.PcaModel(3)
        Dim expected = DirectCast(MultivariateGeometryReference.PcaBiplot(model, c, Nothing, Nothing), Object())
        Dim actual = MultivariatePlotGeometry.Biplot(model.ReducedDataset, model.GetLoadings, model.Eigenvalues, model.ObservationCount, model.VariableCount, c)
        Assert.AreEqual(MultivariateGeometryCases.Snapshot(expected.Take(4).ToArray()), MultivariateGeometryCases.Snapshot(New Object(){actual.ScoreX, actual.ScoreY, actual.LoadingX, actual.LoadingY}))
        Dim axes = MultivariatePlotGeometry.CombinedAxes(actual.ScoreX, actual.ScoreY, actual.LoadingX, actual.LoadingY)
        Assert.AreEqual(MultivariateGeometryCases.Snapshot(expected.Skip(8).ToArray()), MultivariateGeometryCases.Snapshot(New Object(){axes.X.Min, axes.X.Max, axes.X.Scale, axes.Y.Min, axes.Y.Max, axes.Y.Scale}))
    End Sub

    <TestMethod>
    Public Sub FactorPercentRetainsPatternTimesStructureAndTrace()
        Dim model = MultivariateGeometryCases.FactorModel(2)
        Dim expected = DirectCast(MultivariateGeometryReference.FactorLoadingPlot2D(model), Object())
        Assert.AreEqual(MultivariateGeometryCases.Snapshot(expected(3)), MultivariateGeometryCases.Snapshot(MultivariatePlotGeometry.FactorPercent(model.PatternMatrix, model.StructureMatrix, model.WorkingMatrix)))
        Dim scree = DirectCast(MultivariateGeometryReference.FactorScreePlot(model), Object())
        Assert.AreEqual(MultivariateGeometryCases.Snapshot(scree), MultivariateGeometryCases.Snapshot(New Object(){MultivariatePlotGeometry.ComponentAxis(model.InitialEigenvalues.Length), MultivariatePlotGeometry.InitialFactorPercent(model.InitialEigenvalues, model.WorkingMatrix)}))
    End Sub

    <DataTestMethod><DataRow(0)><DataRow(1)>
    Public Sub DendrogramBoundsUseExistingPathsCutsAndPadding(source As Integer)
        For id As Integer = 0 To 127
            Dim layout = If(source = 0, MultivariateGeometryCases.Layout(id), MultivariateSeriesReference.FittedLayout(id))
            Dim geometry As New DendrogramChartGeometry(layout)
            Try
                Dim expected = MultivariateGeometryReference.DendrogramBounds(layout)
                Dim actual = geometry.Bounds()
                Assert.AreEqual(MultivariateGeometryCases.Snapshot(expected), MultivariateGeometryCases.Snapshot(New Object(){actual.XMin, actual.XMax, actual.YMin, actual.YMax}), "case " & id)
            Catch ex As InvalidOperationException
                Assert.ThrowsException(Of InvalidOperationException)(Function() geometry.Bounds())
            End Try
        Next
    End Sub

    <TestMethod>
    Public Sub DetachedVectorsAndNestedLayoutArraysAreRepeatableAndConcurrent()
        Dim model = MultivariateGeometryCases.PcaModel(3), before = MultivariateGeometryCases.Snapshot(model.ReducedDataset), layout = MultivariateGeometryCases.Layout(3)
        Dim geometry As New DendrogramChartGeometry(layout), expected = MultivariateGeometryCases.Snapshot(geometry.PolylineX)
        Dim segment = geometry.ClusterPolylineX : segment(0)(0) = 999 : segment.Clear()
        Dim labels = geometry.LeafLabels : labels(0) = "mutated"
        layout.PolylineX(0) = 999
        Parallel.For(0, 16, Sub(i)
            Dim b = MultivariatePlotGeometry.Biplot(model.ReducedDataset, model.GetLoadings, model.Eigenvalues, model.ObservationCount, model.VariableCount, 0.5)
            Dim a = b.ScoreX : a(0) = 999
            Assert.AreNotEqual(999.0, b.ScoreX(0))
            Dim x = geometry.PolylineX : x(0) = 999
            Assert.AreEqual(expected, MultivariateGeometryCases.Snapshot(geometry.PolylineX))
            Assert.AreNotEqual(999.0, geometry.ClusterPolylineX(0)(0))
            Assert.AreNotEqual("mutated", geometry.LeafLabels(0))
        End Sub)
        Assert.AreEqual(before, MultivariateGeometryCases.Snapshot(model.ReducedDataset))
        Dim column = MultivariatePlotGeometry.Column(model.ReducedDataset, 0) : column(0) = 999
        Assert.AreEqual(before, MultivariateGeometryCases.Snapshot(model.ReducedDataset))
    End Sub

    <TestMethod>
    Public Sub ArrowAndZeroReferenceTypesAndSignedZerosArePreserved()
        Dim minusZero = BitConverter.Int64BitsToDouble(Long.MinValue)
        Assert.AreEqual("System.Double[0:2]{D0000000000000000|D8000000000000000}", MultivariateGeometryCases.Snapshot(MultivariatePlotGeometry.LoadingVector(minusZero)))
        Assert.IsInstanceOfType(MultivariatePlotGeometry.ZeroPair(), GetType(Integer()))
        Dim axes = MultivariatePlotGeometry.SymmetricAxes({-0.2, 0.7}, {-0.8, 0.1})
        Assert.AreEqual(MultivariateGeometryCases.Snapshot(ChartAxisScalingCore.Compute(-0.7, 0.7).Min), MultivariateGeometryCases.Snapshot(axes.X.Min))
        Assert.AreEqual(MultivariateGeometryCases.Snapshot(ChartAxisScalingCore.Compute(-0.8, 0.8).Max), MultivariateGeometryCases.Snapshot(axes.Y.Max))
    End Sub
End Class
