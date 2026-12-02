Option Explicit On
Option Strict On
Imports BESHStatNG.Core.assumptions

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class GrubbsPlotTests
    <DataTestMethod>
    <DataRow(0, True)> <DataRow(1, True)> <DataRow(2, True)> <DataRow(3, True)> <DataRow(4, True)>
    <DataRow(0, False)> <DataRow(1, False)> <DataRow(2, False)> <DataRow(3, False)> <DataRow(4, False)>
    Public Sub UniqueExtremeAtEveryPositionUsesStoredIdentityAndCriticalThresholds(position As Integer, high As Boolean)
        Dim values As New List(Of Double) From {10, 12, 11, 13}
        values.Insert(position, If(high, 50.0, -50.0))
        Dim result = Global.BESHStatNG.Core.assumptions.GrubbsDetailed(values.ToArray(), 0.05)
        Dim prepared = GrubbsPlotSpec.Build(result, "sample", "synthetic")
        Assert.IsTrue(prepared.Available, prepared.Diagnostic)
        Assert.AreSame(result, prepared.Result)
        Assert.IsTrue(result.Rejected)
        Assert.AreEqual(position, result.SelectedIndex.Value)
        CollectionAssert.AreEqual(Enumerable.Range(0, values.Count).ToArray(), result.ConsideredIndices)
        Dim flagged = prepared.Plot.Series.Single(Function(item) item.Emphasis AndAlso item.Markers)
        CollectionAssert.AreEqual(New Double() {values(position)}, flagged.XValues)
        CollectionAssert.AreEqual(New Double() {position + 1.0}, flagged.YValues)
        StringAssert.Contains(flagged.Labels(0), "admitted ordinal=" & (position + 1).ToString(Globalization.CultureInfo.InvariantCulture))
        StringAssert.Contains(flagged.Labels(0), "physical source unavailable")
        Dim observations = prepared.Plot.Series.Where(Function(item) item.Markers).ToArray()
        Assert.AreEqual(values.Count, observations.Sum(Function(item) item.XValues.Length))
        CollectionAssert.AreEquivalent(Enumerable.Range(1, values.Count).Select(Function(value) CDbl(value)).ToArray(), observations.SelectMany(Function(item) item.YValues).ToArray())
        Assert.IsTrue(observations.All(Function(item) Not item.Connect))
        Dim mean = prepared.Plot.Series.Single(Function(item) item.Name = "Mean")
        Dim lower = prepared.Plot.Series.Single(Function(item) item.Name = "Grubbs lower critical threshold")
        Dim upper = prepared.Plot.Series.Single(Function(item) item.Name = "Grubbs upper critical threshold")
        CollectionAssert.AreEqual(New Double() {result.Mean, result.Mean}, mean.XValues)
        Assert.AreEqual(result.Mean - result.CriticalStatistic * result.StandardDeviation, lower.XValues(0))
        Assert.AreEqual(result.Mean + result.CriticalStatistic * result.StandardDeviation, upper.XValues(0))
        Assert.IsTrue(prepared.Plot.XMinimum <= values.Min() AndAlso prepared.Plot.XMaximum >= values.Max())
        Assert.IsTrue(prepared.Plot.XMinimum <= lower.XValues(0) AndAlso prepared.Plot.XMaximum >= upper.XValues(0))
        Assert.IsTrue(prepared.Plot.XMajorUnit > 0)
        Assert.AreEqual("Admitted observation ordinal (original order)", prepared.Plot.YAxisTitle)
    End Sub

    <TestMethod>
    Public Sub MissingRowsAndReorderedSidecarMatchObservationIndexRatherThanOffset()
        Dim values As Double() = {50, 10, 12, 11, 13}
        Dim result = Global.BESHStatNG.Core.assumptions.GrubbsDetailed(values)
        Dim rows As Integer() = {19, 23, 28, 31, 40}
        Dim sources = Enumerable.Range(0, values.Length).Reverse().Select(Function(index) New UnivariateObservationSource(2, index, index + 1, 1, rows(index), 3, "source-book", "source-sheet", "Measured", "C19:C40")).ToList()
        Dim prepared = GrubbsPlotSpec.Build(result, "group", "source sample", sources)
        Assert.IsTrue(prepared.Available, prepared.Diagnostic)
        Dim flagged = prepared.Plot.Series.Single(Function(item) item.Emphasis AndAlso item.Markers)
        StringAssert.Contains(flagged.Labels(0), "row=19")
        StringAssert.Contains(flagged.Labels(0), "column=3")
        StringAssert.Contains(flagged.Labels(0), "sheet=Measured")
        StringAssert.Contains(flagged.Labels(0), "workbook identity=source-book")
        Assert.IsFalse(flagged.Labels(0).Contains("row=40"))
        sources.Clear()
        Assert.AreEqual(values.Length, prepared.Sources.Count)
        Assert.AreEqual(0, prepared.Sources.Last().ObservationIndex)
        Assert.AreEqual(19, prepared.Sources.Last().WorksheetRow)
    End Sub

    <TestMethod>
    Public Sub PartialUnknownAndDuplicateSourcesDoNotManufactureIdentity()
        Dim result = Global.BESHStatNG.Core.assumptions.GrubbsDetailed({50.0, 10, 12, 11, 13})
        Dim source As New UnivariateObservationSource(0, 2, 3, 1, 28, 4, "book", "sheet", "Measured", "D19:D40")
        Dim incomplete = GrubbsPlotSpec.Build(result, "group", "partial", {source})
        Assert.IsTrue(incomplete.Available, incomplete.Diagnostic)
        StringAssert.Contains(incomplete.Diagnostic, "ordinals")
        Dim flagged = incomplete.Plot.Series.Single(Function(item) item.Emphasis AndAlso item.Markers)
        StringAssert.Contains(flagged.Labels(0), "physical source unavailable")
        Assert.IsFalse(flagged.Labels(0).Contains("row=28"))
        Dim duplicate = GrubbsPlotSpec.Build(result, "group", "duplicate", {source, source})
        Assert.IsFalse(duplicate.Available)
        StringAssert.Contains(duplicate.Diagnostic, "duplicate")
        Assert.AreEqual(0, duplicate.Plot.Series.Count)
        Dim outside As New UnivariateObservationSource(0, result.N, 1, 1, 10, 1, "book", "sheet", "Measured", "A10")
        Assert.IsFalse(GrubbsPlotSpec.Build(result, "group", "outside", {outside}).Available)
    End Sub

    <TestMethod>
    Public Sub NonrejectionNeverFlagsTheMostExtremeObservation()
        Dim result = Global.BESHStatNG.Core.assumptions.GrubbsDetailed({4.0, 0, 1, 1, 2})
        Dim prepared = GrubbsPlotSpec.Build(result, "group", "no rejection")
        Assert.IsTrue(prepared.Available, prepared.Diagnostic)
        Assert.IsFalse(result.Rejected)
        StringAssert.Contains(prepared.Plot.Title, "no rejected outlier")
        Assert.IsFalse(prepared.Plot.Series.Any(Function(item) item.Name.StartsWith("Flagged observation",StringComparison.Ordinal)))
        Assert.AreEqual(result.N,prepared.Plot.Series.Where(Function(item) item.Markers).Sum(Function(item) item.XValues.Length))
        Dim candidates=prepared.Plot.Series.Single(Function(item) item.Name="Stored extreme candidates (not flagged)")
        Assert.IsTrue(candidates.Emphasis)
        CollectionAssert.AreEqual(result.MaximumCandidateIndices.Select(Function(index) CDbl(index+1)).ToArray(),candidates.YValues)
        StringAssert.Contains(prepared.Diagnostic, "does not reject")
    End Sub

    <TestMethod>
    Public Sub SignificantDuplicateExtremeIsDrawnWithoutAFabricatedUniqueFlag()
        Dim values = Enumerable.Repeat(0.0, 18).Concat({10.0, 10.0}).ToArray()
        Dim result = Global.BESHStatNG.Core.assumptions.GrubbsDetailed(values)
        Dim prepared = GrubbsPlotSpec.Build(result, "group", "ambiguous")
        Assert.IsTrue(result.Rejected)
        Assert.AreEqual(2, result.MaximumCandidateIndices.Length)
        Assert.IsFalse(result.SelectedIndex.HasValue)
        Assert.IsTrue(prepared.Available, prepared.Diagnostic)
        Assert.IsFalse(prepared.Plot.Series.Any(Function(item) item.Name.StartsWith("Flagged observation",StringComparison.Ordinal)))
        Assert.AreEqual(values.Length,prepared.Plot.Series.Where(Function(item) item.Markers).Sum(Function(item) item.XValues.Length))
        Dim candidates=prepared.Plot.Series.Single(Function(item) item.Name="Stored extreme candidates (not flagged)")
        Assert.IsTrue(candidates.Emphasis)
        CollectionAssert.AreEqual(New Double(){19,20},candidates.YValues)
        StringAssert.Contains(prepared.Diagnostic, "Multiple observations")
        StringAssert.Contains(prepared.Plot.Title, "ambiguous extreme identity")
    End Sub

    <TestMethod>
    Public Sub LargeAdmittedSnapshotRetainsOrdinalsWithoutPerPointLabelClutter()
        Dim values = Enumerable.Range(1, 10000).Select(Function(value) CDbl(value)).ToArray()
        Dim result = Global.BESHStatNG.Core.assumptions.GrubbsDetailed(values)
        Dim prepared = GrubbsPlotSpec.Build(result, "group", "large synthetic")
        Assert.IsTrue(prepared.Available, prepared.Diagnostic)
        Assert.IsFalse(result.Rejected)
        Dim markerSeries=prepared.Plot.Series.Where(Function(item) item.Markers).ToArray()
        Dim points=markerSeries.SelectMany(Function(item) item.XValues.Zip(item.YValues,Function(x,y) New With {.X=x,.Y=y})).OrderBy(Function(point) point.Y).ToArray()
        CollectionAssert.AreEqual(values,points.Select(Function(point) point.X).ToArray())
        Assert.AreEqual(10000.0,points.Last().Y)
        Assert.IsTrue(markerSeries.All(Function(item) item.Labels.Length=0))
        Assert.IsTrue(prepared.Plot.YMajorUnit >= 1 AndAlso prepared.Plot.YMajorUnit <= 1000)
    End Sub

    <TestMethod>
    Public Sub UnavailableStoredResultsKeepReasonAndNoPartialPlot()
        Dim absent = GrubbsPlotSpec.Build(Nothing, "group", "missing")
        Assert.IsFalse(absent.Available)
        Assert.AreEqual(0, absent.Plot.Series.Count)
        Dim constant = Global.BESHStatNG.Core.assumptions.GrubbsDetailed({7.0, 7, 7, 7, 7})
        Dim prepared = GrubbsPlotSpec.Build(constant, "group", "constant")
        Assert.IsFalse(prepared.Available)
        Assert.AreSame(constant, prepared.Result)
        StringAssert.Contains(prepared.Diagnostic, "unavailable")
        Assert.AreEqual(0, prepared.Plot.Series.Count)
    End Sub
End Class
