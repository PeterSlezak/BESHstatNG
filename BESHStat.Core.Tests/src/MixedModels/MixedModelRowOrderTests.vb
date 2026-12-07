Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class MixedModelRowOrderTests
    ' Balanced two-visit blocks give the hand-calculated means at each visit,
    ' independently of a common Identity/RandomIntercept covariance estimate.
    ' Deliberately unsorted subjects/visits distinguish block order from input order.
    <DataTestMethod>
    <DataRow(False, "default")><DataRow(False, "zero")><DataRow(False, "one")>
    <DataRow(False, "reverse-zero")><DataRow(False, "reverse-one")><DataRow(False, "sparse")>
    <DataRow(False, "extreme")>
    <DataRow(True, "default")><DataRow(True, "zero")><DataRow(True, "one")>
    <DataRow(True, "reverse-zero")><DataRow(True, "reverse-one")><DataRow(True, "sparse")>
    <DataRow(True, "extreme")>
    Public Sub FittedAndResidualRowsFollowTheDeclaredPositionBasis(lmm As Boolean, mapping As String)
        Dim y = New Double() {5.2R, 2.1R, 5.6R, 1.8R, 5.0R, 2.3R}
        Dim visit = New Double() {1, 0, 1, 0, 1, 0}
        Dim subjects = New Object() {"S3", "S3", "S1", "S1", "S2", "S2"}
        Dim x(5, 1) As Double, z(,) As Double = Nothing
        If lmm Then ReDim z(5, 0)
        For i = 0 To 5
            x(i, 0) = 1
            x(i, 1) = visit(i)
            If lmm Then z(i, 0) = 1
        Next
        Dim positions As Integer() = Nothing
        Select Case mapping
            Case "default"
            Case "zero" : positions = Enumerable.Range(0, 6).ToArray()
            Case "one" : positions = Enumerable.Range(1, 6).ToArray()
            Case "reverse-zero" : positions = Enumerable.Range(0, 6).Reverse().ToArray()
            Case "reverse-one" : positions = Enumerable.Range(1, 6).Reverse().ToArray()
            Case "sparse" : positions = Enumerable.Range(0, 6).Select(Function(i) 101 + 3 * i).ToArray()
            Case "extreme" : positions = {Integer.MaxValue, 104, 107, Integer.MinValue, 113, 116}
            Case Else : Throw New ArgumentOutOfRangeException(NameOf(mapping))
        End Select
        Dim data = MixedModelBlockData.FromArrays(y, x, subjects, z, visit, rowNumbers:=positions)
        Dim request = If(lmm,
            MixedModelFitRequest.CreateLMM(data, New IdentityR(), New RandomIntercept(), MixedModelFitMethod.REML),
            MixedModelFitRequest.CreateMMRM(data, New IdentityR(), MixedModelFitMethod.REML))
        request.Control = MixedModelControl.CreateDefault()
        Dim control = request.Control
        control.MaxIter = 120
        control.Epsilon = 0.000001R
        control.StepTolerance = 0.0000001R
        control.FunctionTolerance = 0.0000001R
        request.Control = control
        request.StartThetaR = {Math.Log(0.1R)}
        If lmm Then request.StartThetaG = {Math.Log(0.05R)}
        Dim result = New MixedModelEngine(request).Fit()
        Assert.AreEqual(2, result.Beta.Length)
        Assert.AreEqual(2.0666666666666667R, result.Beta(0), 0.000001R)
        Assert.AreEqual(3.2R, result.Beta(1), 0.000001R)
        Assert.AreEqual(6, result.FittedMarginal.Length)
        Assert.AreEqual(6, result.ResidualRaw.Length)
        Dim expectedRows = If(positions, Enumerable.Range(1, 6).ToArray())
        Dim blockRows = data.Blocks.SelectMany(Function(b) b.RowIndices).ToArray()
        CollectionAssert.AreEquivalent(expectedRows, blockRows, "Row-ID metadata must not be renumbered to repair numeric output order.")
        For inputIndex = 0 To 5
            Dim target As Integer
            Select Case mapping
                Case "default", "one" : target = inputIndex
                Case "zero", "reverse-zero" : target = positions(inputIndex)
                Case "reverse-one" : target = positions(inputIndex) - 1
                Case "sparse", "extreme" : target = Array.IndexOf(blockRows, positions(inputIndex))
                Case Else : Throw New ArgumentOutOfRangeException(NameOf(mapping))
            End Select
            Dim mean = result.Beta(0) + result.Beta(1) * visit(inputIndex)
            Assert.AreEqual(mean, result.FittedMarginal(target), 0.0000000001R, mapping & " fitted input row " & inputIndex)
            Assert.AreEqual(y(inputIndex) - mean, result.ResidualRaw(target), 0.0000000001R, mapping & " residual input row " & inputIndex)
            Assert.AreEqual(y(inputIndex), result.FittedMarginal(target) + result.ResidualRaw(target), 0.0000000001R, mapping & " observed response identity")
        Next
    End Sub
End Class
