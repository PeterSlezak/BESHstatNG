Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class GrubbsCandidateSemanticTests
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub StoredUnflaggedCandidateAtEitherEndKeepsRawValueOrdinalAndPhysicalSource(last As Boolean)
        Dim values=If(last,New Double(){0,1,1,2,4},New Double(){4,0,1,1,2}),expected=If(last,4,0)
        Dim result=Global.BESHStatNG.Core.assumptions.GrubbsDetailed(values,.05)
        Dim sources=Enumerable.Range(0,values.Length).Select(Function(index) New UnivariateObservationSource(0,index,index+1,1,101+index*3,2,"synthetic-book","synthetic-sheet","Measured","B101:B113")).ToArray()
        Dim prepared=GrubbsPlotSpec.Build(result,"g","sample",sources)
        Assert.IsTrue(prepared.Available,prepared.Diagnostic)
        Assert.IsFalse(result.Rejected)
        CollectionAssert.AreEqual(New Integer(){expected},result.MaximumCandidateIndices)
        Assert.IsFalse(result.SelectedIndex.HasValue)
        Dim candidate=prepared.Plot.Series.Single(Function(item) item.Name="Stored extreme candidates (not flagged)")
        Assert.IsTrue(candidate.Emphasis AndAlso candidate.Markers AndAlso Not candidate.Connect)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(4.0R),BitConverter.DoubleToInt64Bits(candidate.XValues(0)))
        Assert.AreEqual(expected+1.0R,candidate.YValues(0))
        StringAssert.Contains(candidate.Labels(0),"not flagged")
        StringAssert.Contains(candidate.Labels(0),"admitted ordinal=" & (expected+1))
        StringAssert.Contains(candidate.Labels(0),"row=" & (101+expected*3))
        Assert.IsFalse(prepared.Plot.Series.Any(Function(item) item.Name.StartsWith("Flagged observation",StringComparison.Ordinal)))
        StringAssert.Contains(prepared.Diagnostic,"not flagged: admitted ordinal(s) " & (expected+1))
        Dim ordinary=prepared.Plot.Series.Single(Function(item) item.Markers AndAlso Not item.Emphasis)
        Assert.IsFalse(ordinary.YValues.Contains(expected+1.0R))
        Dim allPoints=prepared.Plot.Series.Where(Function(item) item.Markers).SelectMany(Function(item) item.XValues.Zip(item.YValues,Function(x,y) New With {.X=x,.Y=y})).OrderBy(Function(point) point.Y).ToArray()
        CollectionAssert.AreEqual(values.Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray(),allPoints.Select(Function(point) BitConverter.DoubleToInt64Bits(point.X)).ToArray())
        CollectionAssert.AreEqual(Enumerable.Range(1,values.Length).Select(Function(index) CDbl(index)).ToArray(),allPoints.Select(Function(point) point.Y).ToArray())
        Assert.AreSame(result,prepared.Result)
    End Sub

    <TestMethod>
    Public Sub RejectedDuplicateCandidatesRemainExplicitlyUnflaggedWithoutInventingIdentity()
        Dim values=Enumerable.Repeat(0.0R,18).Concat({10.0R,10.0R}).ToArray()
        Dim result=Global.BESHStatNG.Core.assumptions.GrubbsDetailed(values,.05),prepared=GrubbsPlotSpec.Build(result,"g","ties")
        Assert.IsTrue(result.Rejected)
        Assert.IsFalse(result.SelectedIndex.HasValue)
        CollectionAssert.AreEqual(New Integer(){18,19},result.MaximumCandidateIndices)
        Dim candidates=prepared.Plot.Series.Single(Function(item) item.Name="Stored extreme candidates (not flagged)")
        CollectionAssert.AreEqual(New Double(){10,10},candidates.XValues)
        CollectionAssert.AreEqual(New Double(){19,20},candidates.YValues)
        StringAssert.Contains(prepared.Diagnostic,"admitted ordinal(s) 19-20")
        StringAssert.Contains(prepared.Diagnostic,"no unique observation is flagged")
        Assert.IsFalse(prepared.Plot.Series.Any(Function(item) item.Name.StartsWith("Flagged observation",StringComparison.Ordinal)))
        Assert.AreEqual(values.Length,prepared.Plot.Series.Where(Function(item) item.Markers).Sum(Function(item) item.XValues.Length))
    End Sub

    <TestMethod>
    Public Sub EveryObservationMayBeACandidateWithoutAnEmptyOrdinarySeries()
        Dim values=New Double(){-1,-1,1,1},result=Global.BESHStatNG.Core.assumptions.GrubbsDetailed(values,.05)
        Dim prepared=GrubbsPlotSpec.Build(result,"g","all candidates")
        Assert.IsTrue(prepared.Available,prepared.Diagnostic)
        CollectionAssert.AreEqual(New Integer(){0,1,2,3},result.MaximumCandidateIndices)
        Assert.AreEqual(1,prepared.Plot.Series.Where(Function(item) item.Markers).Count())
        Assert.IsTrue(prepared.Plot.Series.All(Function(item) item.XValues.Length>0))
        CollectionAssert.AreEqual(values,prepared.Plot.Series.Single(Function(item) item.Markers).XValues)
        StringAssert.Contains(prepared.Diagnostic,"admitted ordinal(s) 1-4")
        Assert.IsTrue(prepared.Plot.Series.Where(Function(item) item.Markers).Sum(Function(item) item.Labels.Count(Function(label) Not String.IsNullOrEmpty(label)))<=8)
    End Sub

    <TestMethod>
    Public Sub UniquelyFlaggedStoredDecisionKeepsExistingFlagLayer()
        Dim result=Global.BESHStatNG.Core.assumptions.GrubbsDetailed({50.0,10,12,11,13},.05)
        Dim prepared=GrubbsPlotSpec.Build(result,"g","flagged")
        Assert.IsTrue(result.Rejected)
        Assert.AreEqual(0,result.SelectedIndex.Value)
        Assert.IsFalse(prepared.Plot.Series.Any(Function(item) item.Name="Stored extreme candidates (not flagged)"))
        Dim flag=prepared.Plot.Series.Single(Function(item) item.Name="Flagged observation (stored Grubbs decision)")
        Assert.IsTrue(flag.Markers AndAlso flag.Emphasis)
        CollectionAssert.AreEqual(New Double(){50},flag.XValues)
        CollectionAssert.AreEqual(New Double(){1},flag.YValues)
    End Sub
End Class
