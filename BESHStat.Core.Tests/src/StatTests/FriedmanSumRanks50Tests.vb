Option Explicit On
Option Strict On
Imports BESHStatNG.Core

Imports System
Imports System.Linq
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.TestSupport
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class FriedmanSumRanks50Tests
    <DataTestMethod>
    <DataRow("worked")> <DataRow("untied")> <DataRow("missing")> <DataRow("identical")> <DataRow("one")>
    Public Sub SumsMatchIndependentAscendingAverageRanksAndIdentities(key As String)
        Dim x = MatrixFor(key), model As New Friedman(x, {"A", "B", "C"})
        model.compute()
        CollectionAssert.AreEqual(ReferenceSums(x), model.SumRanks)
        Dim means = model.wrapResults()(1).returnSelf()
        For j = 0 To 2
            Assert.AreEqual(model.SumRanks(j), x.GetLength(0) * CDbl(means(j + 1, 1)))
        Next
        Assert.AreEqual(x.GetLength(0) * 6.0, model.SumRanks.Sum())
        If key = "worked" Then
            CollectionAssert.AreEqual(New Double() {8.5, 8, 7.5}, model.SumRanks)
            CollectionAssert.AreEqual(New Double() {2.125, 2, 1.875}, Enumerable.Range(1, 3).Select(Function(i) CDbl(means(i, 1))).ToArray())
        End If
    End Sub

    <TestMethod>
    Public Sub ReorderedTreatmentsRetainLabelsAndFractionalTotals()
        Dim x = MatrixFor("worked"), order = {2, 0, 1}, reordered(3, 2) As Double
        For i = 0 To 3
            For j = 0 To 2
                reordered(i, j) = x(i, order(j))
            Next
        Next
        Dim model As New Friedman(reordered, {"C", "A", "B"})
        model.compute()
        CollectionAssert.AreEqual(New Double() {7.5, 8.5, 8}, model.SumRanks)
        Dim table = model.wrapResults()(1).returnSelf()
        CollectionAssert.AreEqual(New String() {"C", "A", "B"}, Enumerable.Range(1, 3).Select(Function(i) CStr(table(i, 0))).ToArray())
    End Sub

    <TestMethod>
    Public Sub CopySafetyRepeatedComputeAndMcpDoNotAccumulateOrLeakState()
        Dim model As New Friedman(MatrixFor("worked"), {"A", "B", "C"})
        Assert.IsNull(model.SumRanks)
        Dim first = model.compute()
        Dim copy = model.SumRanks
        copy(0) = -999
        Assert.AreEqual(8.5, model.SumRanks(0))
        model.MCP(0.01)
        Dim second = model.compute()
        Assert.AreEqual(Token(first.TestStatistics1), Token(second.TestStatistics1))
        CollectionAssert.AreEqual(New Double() {8.5, 8, 7.5}, model.SumRanks)
        Dim table = model.wrapResults()(1).returnSelf()
        table(1, 2) = -1.0
        Assert.AreEqual(8.5, model.SumRanks(0))
    End Sub

    <DataTestMethod> <DataRow("empty")> <DataRow("nan")>
    Public Sub UnsupportedDirectMatricesHaveNoFabricatedSumRanks(key As String)
        Dim model As New Friedman(MatrixFor(key), {"A", "B", "C"})
        model.compute() ' Retain legacy inference, including its existing NaNs/nonfinite-input behavior.
        Assert.IsNull(model.SumRanks)
        Dim table = model.wrapResults()(1).returnSelf()
        For row = 1 To 3
            Assert.IsNull(table(row, 2))
        Next
    End Sub

    <TestMethod>
    Public Sub InvalidReuseClearsSnapshotAndValidRecomputeRestoresIt()
        Dim x = MatrixFor("worked"), model As New Friedman(x, {"A", "B", "C"})
        model.compute()
        x(0, 0) = Double.PositiveInfinity
        model.compute()
        Assert.IsNull(model.SumRanks)
        x(0, 0) = 1
        model.compute()
        CollectionAssert.AreEqual(New Double() {8.5, 8, 7.5}, model.SumRanks)
    End Sub
End Class
