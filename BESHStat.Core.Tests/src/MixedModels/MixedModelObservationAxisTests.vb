Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class MixedModelObservationAxisTests
    Private Shared Function Request(lmm As Boolean, rows() As Integer) As MixedModelFitRequest
        Dim y = New Double() {5.2R, 2.1R, 5.6R, 1.8R, 5.0R, 2.3R}
        Dim visits = New Double() {1, 0, 1, 0, 1, 0}
        Dim subjects = New Object() {"S3", "S3", "S1", "S1", "S2", "S2"}
        Dim x(5, 1) As Double, z(,) As Double = Nothing
        If lmm Then ReDim z(5, 0)
        For i = 0 To 5
            x(i, 0) = 1 : x(i, 1) = visits(i)
            If lmm Then z(i, 0) = 1
        Next
        Dim data = MixedModelBlockData.FromArrays(y, x, subjects, z, visits, rowNumbers:=rows)
        Dim req = If(lmm, MixedModelFitRequest.CreateLMM(data, New IdentityR(), New RandomIntercept(), MixedModelFitMethod.REML),
            MixedModelFitRequest.CreateMMRM(data, New IdentityR(), MixedModelFitMethod.REML))
        Dim control = MixedModelControl.CreateDefault()
        control.MaxIter = 120 : control.Epsilon = 0.000001R
        control.StepTolerance = 0.0000001R : control.FunctionTolerance = 0.0000001R
        req.Control = control : req.StartThetaR = {Math.Log(0.1R)}
        If lmm Then req.StartThetaG = {Math.Log(0.05R)}
        Return req
    End Function

    <DataTestMethod>
    <DataRow(False, "omitted")><DataRow(True, "omitted")>
    <DataRow(False, "zero")><DataRow(True, "zero")>
    <DataRow(False, "one")><DataRow(True, "one")>
    <DataRow(False, "reverse-zero")><DataRow(True, "reverse-zero")>
    <DataRow(False, "reverse-one")><DataRow(True, "reverse-one")>
    <DataRow(False, "offset")><DataRow(True, "offset")>
    <DataRow(False, "sparse")><DataRow(True, "sparse")>
    <DataRow(False, "extreme")><DataRow(True, "extreme")>
    Public Sub ProducedAxisBindsEachCurrentValueWithoutChangingLegacyOrder(lmm As Boolean, mode As String)
        Dim rows As Integer() = Nothing
        Select Case mode
            Case "omitted"
            Case "zero" : rows = Enumerable.Range(0, 6).ToArray()
            Case "one" : rows = Enumerable.Range(1, 6).ToArray()
            Case "reverse-zero" : rows = Enumerable.Range(0, 6).Reverse().ToArray()
            Case "reverse-one" : rows = Enumerable.Range(1, 6).Reverse().ToArray()
            Case "offset" : rows = Enumerable.Range(17, 6).ToArray()
            Case "sparse" : rows = {101, 109, 112, 137, 155, 201}
            Case "extreme" : rows = {Integer.MaxValue, 109, 112, Integer.MinValue, 155, 201}
            Case Else : Throw New ArgumentOutOfRangeException(NameOf(mode))
        End Select
        Dim request = MixedModelObservationAxisTests.Request(lmm, rows), result = New MixedModelEngine(request).Fit()
        Dim originalRows = If(rows, Enumerable.Range(1, 6).ToArray()), axis = result.ObservationRowIds
        Assert.AreEqual(6, axis.Length)
        CollectionAssert.AreEquivalent(originalRows, axis)
        Assert.IsTrue(result.ObservationRowsBelongTo(request.Data))
        Assert.IsFalse(result.ObservationRowsBelongTo(MixedModelObservationAxisTests.Request(lmm, rows).Data), "Equal values/IDs do not identify the same captured request.")
        Assert.AreEqual(2.0666666666666667R, result.Beta(0), 0.000001R)
        Assert.AreEqual(3.2R, result.Beta(1), 0.000001R)
        Dim y = New Double() {5.2R, 2.1R, 5.6R, 1.8R, 5.0R, 2.3R}, visits = New Double() {1, 0, 1, 0, 1, 0}
        For output = 0 To 5
            Dim input = Array.IndexOf(originalRows, axis(output))
            Assert.IsTrue(input >= 0)
            Dim mean = result.Beta(0) + result.Beta(1) * visits(input)
            Assert.AreEqual(mean, result.FittedMarginal(output), 0.0000000001R)
            Assert.AreEqual(y(input) - mean, result.ResidualRaw(output), 0.0000000001R)
        Next
        If mode = "offset" OrElse mode = "sparse" OrElse mode = "extreme" Then
            CollectionAssert.AreEqual(request.Data.Blocks.SelectMany(Function(b) b.RowIndices).ToArray(), axis, "Intentional block fallback is preserved.")
        Else
            CollectionAssert.AreEqual(Enumerable.Range(If(mode.Contains("zero"), 0, 1), 6).ToArray(), axis, "Existing positional semantics are preserved, including reversed requests.")
        End If
        axis(0) = -987
        CollectionAssert.AreEquivalent(originalRows, result.ObservationRowIds, "A returned axis is a defensive copy.")
        result.ReleaseLargePostEstimationWorkspaces()
        Assert.IsTrue(result.ObservationRowsBelongTo(request.Data))
        CollectionAssert.AreEquivalent(originalRows, result.ObservationRowIds)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub CancelledGenerationHasNoPublishedAxisAndSuccessfulRetryOwnsItsRows(lmm As Boolean)
        Dim request = MixedModelObservationAxisTests.Request(lmm, {101, 109, 112, 137, 155, 201})
        Dim original = New MixedModelEngine(request).Fit(), engine As New MixedModelEngine(request)
        Dim callback As Func(Of Boolean) = Function() True
        request.CancellationRequested = callback
        Try
            Dim cancelled = engine.Fit()
            Assert.IsTrue(cancelled.Cancelled)
            Assert.AreEqual(0, cancelled.ObservationRowIds.Length)
            Assert.IsFalse(cancelled.ObservationRowsBelongTo(request.Data))
            Assert.IsTrue(cancelled.FittedMarginal Is Nothing OrElse cancelled.FittedMarginal.Length = 0)
            Assert.AreSame(callback, request.CancellationRequested, "The caller owns callback cleanup.")
        Finally
            request.CancellationRequested = Nothing
        End Try
        Dim retry = engine.Fit()
        Assert.IsFalse(retry.Cancelled)
        Assert.IsTrue(retry.ObservationRowsBelongTo(request.Data))
        CollectionAssert.AreEqual(original.ObservationRowIds, retry.ObservationRowIds)
        CollectionAssert.AreEqual(original.FittedMarginal, retry.FittedMarginal)
        CollectionAssert.AreEqual(original.ResidualRaw, retry.ResidualRaw)
    End Sub

    <TestMethod>
    Public Sub UnpopulatedResultsCannotClaimAnObservationOwner()
        Dim result As New MixedModelResult(), request = MixedModelObservationAxisTests.Request(False, Nothing)
        Assert.AreEqual(0, result.ObservationRowIds.Length)
        Assert.IsFalse(result.ObservationRowsBelongTo(request.Data))
        Assert.IsFalse(result.ObservationRowsBelongTo(Nothing))
    End Sub
End Class
