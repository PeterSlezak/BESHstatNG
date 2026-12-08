Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class GeeWeightedWorkingSolvePrecisionTests
    Public Property TestContext As TestContext
    Private Shared Function Parse(text As String) As Double()
        Return text.Split(","c).Select(Function(value) Double.Parse(value, CultureInfo.InvariantCulture)).ToArray()
    End Function
    <DataTestMethod, DataRow(0), DataRow(1), DataRow(2), DataRow(3)>
    Public Sub CovarianceWorkingBlockRefinementMatchesIndependentNinetyDigitSolve(index As Integer)
        Dim path As String = IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "GeeWeightedReferences", "covariance-working-solve-fields.tsv")
        Dim fields() As String = File.ReadLines(path).Skip(index).First().Split(Convert.ToChar(9)), size As Integer = Integer.Parse(fields(1), CultureInfo.InvariantCulture), columns As Integer = Integer.Parse(fields(2), CultureInfo.InvariantCulture)
        Dim matrixValues() As Double = Parse(fields(3)), rhsValues() As Double = Parse(fields(4)), expected() As Double = Parse(fields(5))
        Dim matrix(size - 1, size - 1) As Double, rhs(size - 1, columns - 1) As Double
        For row As Integer = 0 To size - 1
            For column As Integer = 0 To size - 1 : matrix(row, column) = matrixValues(row * size + column) : Next
            For column As Integer = 0 To columns - 1 : rhs(row, column) = rhsValues(row * columns + column) : Next
        Next
        Dim beforeMatrix(,) As Double = DirectCast(matrix.Clone(), Double(,)), beforeRhs(,) As Double = DirectCast(rhs.Clone(), Double(,))
        Dim actual(,) As Double = GEEcovStructUtils.SolveWeightedCovarianceWorkingBlock(matrix, rhs)
        Assert.AreNotSame(rhs, actual) : CollectionAssert.AreEqual(beforeMatrix, matrix) : CollectionAssert.AreEqual(beforeRhs, rhs)
        Dim absolute As Double = Double.Parse(fields(6), CultureInfo.InvariantCulture), relative As Double = Double.Parse(fields(7), CultureInfo.InvariantCulture)
        For row As Integer = 0 To size - 1
            For column As Integer = 0 To columns - 1
                Dim target As Double = expected(row * columns + column), errorValue As Double = Math.Abs(target - actual(row, column)), budget As Double = absolute + relative * Math.Abs(target)
                TestContext.WriteLine("WORKING_REFINE_FIELD|{0}|[{1},{2}]|expected={3:R}|actual={4:R}|error={5:R}|budget={6:R}", fields(0), row, column, target, actual(row, column), errorValue, budget)
                Assert.IsTrue(Not Double.IsNaN(actual(row, column)) AndAlso Not Double.IsInfinity(actual(row, column)) AndAlso errorValue <= budget, fields(0))
            Next
        Next
    End Sub
End Class
