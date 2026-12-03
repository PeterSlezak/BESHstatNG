Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.assumptions
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ConstantDescriptiveTests
    <DataTestMethod>
    <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(9)>
    <DataRow(4999)> <DataRow(5000)> <DataRow(5001)>
    Public Sub ConstantFieldsHaveExplicitMathematicalAvailability(n As Integer)
        For Each value In {0.0R, 7.0R, -7.0R, 0.1R, 1.0E+300R}
            For Each enabled In {False, True}
                Dim sample = Enumerable.Repeat(value, n).ToArray(), ds As New DescriptiveStat(sample)
                ds.compute(enabled)
                Dim table = ds.wrapSelf(True)
                Assert.AreEqual(n, CInt(table(0, 1)))
                For Each row In {1, 2, 9, 10, 12, 13}
                    Assert.AreEqual(value, CDbl(table(row, 1)), "defined field " & CStr(table(row, 0)))
                Next
                For Each row In {11, 14} : Assert.AreEqual(0.0R, CDbl(table(row, 1))) : Next
                For Each row In {3, 4, 5}
                    If n > 1 Then
                        Assert.AreEqual(0.0R, CDbl(table(row, 1)))
                    Else
                        Assert.IsTrue(Double.IsNaN(CDbl(table(row, 1))), "Singleton sample spread is undefined.")
                    End If
                Next
                If n > 1 AndAlso value <> 0.0R Then
                    Assert.AreEqual(0.0R, CDbl(table(6, 1)))
                Else
                    Assert.IsTrue(Double.IsNaN(CDbl(table(6, 1))))
                End If
                For Each row In {7, 8, 15, 16}
                    Assert.IsTrue(Double.IsNaN(CDbl(table(row, 1))), "Undefined field " & CStr(table(row, 0)))
                Next
                CollectionAssert.AreEqual(Enumerable.Repeat(value, n).ToArray(), sample)
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub NonconstantZeroMeanCvAndOrdinaryArithmeticRemainProtected()
        Dim ds As New DescriptiveStat(New Double() {-2, -1, 0, 1, 2})
        ds.compute(False)
        Dim table = ds.wrapSelf(True)
        Assert.AreEqual(0.0R, CDbl(table(6, 1)), "Separate general zero-mean CV issue remains open.")
        Assert.AreEqual(2.5R, CDbl(table(5, 1)))
        Assert.AreEqual(Math.Sqrt(2.5R), CDbl(table(3, 1)))
        Assert.IsTrue(Double.IsNaN(CDbl(table(16, 1))))
    End Sub

    <TestMethod>
    Public Sub NearlyConstantAndNonfiniteShapiroDoNotInventInference()
        Dim errorText As String = ""
        Dim near = Enumerable.Range(0, 12).Select(Function(i) 1.0R + Math.Pow(2.0R, -40) * i).ToArray()
        Dim result = Assumptions.ShapiroWilk(near, errorText)
        Assert.IsNotNull(result) : Assert.IsTrue(result.Pvalue > 0.0R AndAlso result.Pvalue <= 1.0R)
        Dim tiny = Enumerable.Range(0, 12).Select(Function(i) i * 1.0E-25R).ToArray()
        Assert.IsNull(Assumptions.ShapiroWilk(tiny, errorText), "Retain the existing AS R94 range gate.")
        Dim ds As New DescriptiveStat(tiny)
        ds.compute()
        Assert.IsTrue(Double.IsNaN(CDbl(ds.wrapSelf(True)(16, 1))))
        Assert.IsTrue(ds.Mean > 0.0R)
        For Each value In {Double.NaN, Double.PositiveInfinity, Double.NegativeInfinity}
            result = Assumptions.ShapiroWilk(New Double() {1, 2, 3, value}, errorText)
            Assert.IsTrue(result Is Nothing OrElse Double.IsNaN(result.Pvalue) OrElse Double.IsInfinity(result.Pvalue))
        Next
    End Sub
End Class
