Option Explicit On
Option Strict On

Imports System
Imports System.Threading
Imports BESHStatNG.Core.Multivariate
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class FactorRegressionSystemTests
    <DataTestMethod>
    <DataRow(1.0)>
    <DataRow(1.0E-200)>
    <DataRow(1.0E200)>
    Public Sub SingularSolutionUsesOriginalMetricAndIsOrthogonalToNullSpace(scale As Double)
        Dim matrix(,) As Double = {{scale, 2 * scale, 0}, {2 * scale, 4 * scale, 0}, {0, 0, scale}}
        Dim target(,) As Double = {{scale, 0}, {2 * scale, 0}, {0, 0}}
        Dim system As FactorRegressionSystem = Nothing
        Dim reason As String = Nothing
        Assert.IsTrue(FactorRegressionSystem.TryCreate(matrix, CancellationToken.None, system, reason), reason)
        Assert.AreEqual(2, system.Rank)
        Dim coefficients(,) As Double = Nothing
        Assert.IsTrue(system.TrySolve(target, CancellationToken.None, coefficients, reason), reason)
        Const tolerance As Double = 2.0E-12
        Assert.AreEqual(0.2, coefficients(0, 0), tolerance)
        Assert.AreEqual(0.4, coefficients(1, 0), tolerance)
        Assert.AreEqual(0.0, coefficients(2, 0))
        Assert.AreEqual(0.0, 2 * coefficients(0, 0) - coefficients(1, 0), tolerance)
        For i = 0 To 2
            Assert.AreEqual(0.0, coefficients(i, 1))
            Dim residual = -target(i, 0) / scale
            For j = 0 To 2
                residual += matrix(i, j) / scale * coefficients(j, 0)
            Next
            Assert.AreEqual(0.0, residual, tolerance)
        Next
        Console.WriteLine($"scale={scale:R}; rank={system.Rank}; normalized floor={system.Resolution:R}; weights={coefficients(0, 0):R},{coefficients(1, 0):R},{coefficients(2, 0):R}")
    End Sub

    <TestMethod>
    Public Sub SmallResolvableDirectionKeepsFullRankAcrossMultipleRightHandSides()
        ' The symmetric and antisymmetric directions are exact eigenvectors.
        Const gap As Double = 1.0 / 1073741824.0
        Dim matrix(,) As Double = {{1, 1 - gap}, {1 - gap, 1}}
        Dim target(,) As Double = {{gap / 2, (2 - gap) / 4}, {-gap / 2, (2 - gap) / 4}}
        Dim system As FactorRegressionSystem = Nothing
        Dim reason As String = Nothing
        Assert.IsTrue(FactorRegressionSystem.TryCreate(matrix, CancellationToken.None, system, reason), reason)
        Assert.AreEqual(2, system.Rank)
        Dim coefficients(,) As Double = Nothing
        Assert.IsTrue(system.TrySolve(target, CancellationToken.None, coefficients, reason), reason)
        ' A conservative forward bound agrees with the 2/gap condition scale.
        Const conditionedTolerance As Double = 5.0E-7
        Assert.AreEqual(0.5, coefficients(0, 0), conditionedTolerance)
        Assert.AreEqual(-0.5, coefficients(1, 0), conditionedTolerance)
        Assert.AreEqual(0.25, coefficients(0, 1), conditionedTolerance)
        Assert.AreEqual(0.25, coefficients(1, 1), conditionedTolerance)
        Console.WriteLine($"gap={gap:R}; rank={system.Rank}; normalized floor={system.Resolution:R}; antisymmetric weights={coefficients(0, 0):R},{coefficients(1, 0):R}")
    End Sub

    <TestMethod>
    Public Sub IncompatibleAndNonfiniteRightHandSidesClearTheWholeSolution()
        Dim system As FactorRegressionSystem = Nothing
        Dim reason As String = Nothing
        Assert.IsTrue(FactorRegressionSystem.TryCreate(New Double(,) {{1, 1}, {1, 1}}, CancellationToken.None, system, reason), reason)
        Dim coefficients(,) As Double = {{42}}
        Assert.IsFalse(system.TrySolve(New Double(,) {{1, 1}, {1, -1}}, CancellationToken.None, coefficients, reason))
        Assert.AreEqual("rhs", reason)
        Assert.IsNull(coefficients)
        Assert.IsFalse(system.TrySolve(New Double(,) {{Double.PositiveInfinity}, {1}}, CancellationToken.None, coefficients, reason))
        Assert.AreEqual("nonfinite", reason)
        Assert.IsNull(coefficients)
        Assert.IsFalse(FactorRegressionSystem.TryCreate(New Double(,) {{1, 1.01}, {1.01, 1}}, CancellationToken.None, system, reason))
        Assert.AreEqual("domain", reason)
        Assert.IsNull(system)
        Assert.IsFalse(FactorRegressionSystem.TryCreate(New Double(,) {{1, 1}, {0.5, 1}}, CancellationToken.None, system, reason))
        Assert.AreEqual("domain", reason)
        Assert.ThrowsException(Of OperationCanceledException)(
            Sub() FactorRegressionSystem.TryCreate(New Double(,) {{1}}, New CancellationToken(True), system, reason))
    End Sub
End Class
