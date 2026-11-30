Option Explicit On
Option Strict On
Imports BESHStatNG.Core.Matrix

Imports System
Imports System.Collections.Generic
Imports Microsoft.VisualStudio.TestTools.UnitTesting

' Baseline proposal: call the existing facade before removal. The lead's bound
' migration replaces only these calls/named arguments; assertions stay unchanged.
<TestClass>
Public Class DirectMatrixContractTests
    Private Const DivisionWarning As String = " WARNING: M_DIV Division by zero. mat2="

    Private Shared Sub AssertMatrixCells(expected(,) As Double, actual(,) As Double)
        Assert.AreEqual(expected.GetLength(0), actual.GetLength(0))
        Assert.AreEqual(expected.GetLength(1), actual.GetLength(1))
        For row = 0 To expected.GetLength(0) - 1
            For column = 0 To expected.GetLength(1) - 1
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(expected(row, column)),
                                BitConverter.DoubleToInt64Bits(actual(row, column)),
                                "Exact cell identity at " & row & "," & column)
            Next
        Next
    End Sub

    Private Shared Function ObserveMatrix(events As List(Of String), label As String, values(,) As Double) As Double(,)
        events.Add(label)
        Return values
    End Function

    Private Shared Function ObserveVector(events As List(Of String), label As String, values() As Double) As Double()
        events.Add(label)
        Return values
    End Function

    Private Shared Function ObserveScalar(events As List(Of String), label As String, value As Double) As Double
        events.Add(label)
        Return value
    End Function

    Private NotInheritable Class ByReferenceStorage
        Private storedTrace As String
        Private storedFault As Integer
        Friend ReadOnly Events As New List(Of String)
        Friend Sub New(trace As String, fault As Integer)
            storedTrace = trace : storedFault = fault
        End Sub
        Friend Property Trace As String
            Get
                Events.Add("trace.get") : Return storedTrace
            End Get
            Set(value As String)
                Events.Add("trace.set") : storedTrace = value
            End Set
        End Property
        Friend Property Fault As Integer
            Get
                Events.Add("fault.get") : Return storedFault
            End Get
            Set(value As Integer)
                Events.Add("fault.set") : storedFault = value
            End Set
        End Property
        Friend ReadOnly Property TraceValue As String
            Get
                Return storedTrace
            End Get
        End Property
        Friend ReadOnly Property FaultValue As Integer
            Get
                Return storedFault
            End Get
        End Property
    End Class

    <TestMethod>
    Public Sub MatrixProductsPreserveEveryRankOrderAndInputOwnership()
        Dim a(,) As Double = {{2, 1}, {1, 3}}, b(,) As Double = {{1, 2}, {3, 4}}
        Dim v() As Double = {1, 2}
        Dim originalA = DirectCast(a.Clone(), Double(,)), originalB = DirectCast(b.Clone(), Double(,))
        Dim events As New List(Of String)
        Dim product = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(
            ObserveMatrix(events, "left", a), ObserveMatrix(events, "right", b))
        CollectionAssert.AreEqual(New String() {"left", "right"}, events)
        AssertMatrixCells(New Double(,) {{5, 8}, {10, 14}}, product)
        Assert.AreNotSame(a, product) : Assert.AreNotSame(b, product)
        events.Clear()
        AssertMatrixCells(New Double(,) {{4, 7}}, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(
            ObserveVector(events, "vector", v), ObserveMatrix(events, "matrix", a)))
        CollectionAssert.AreEqual(New String() {"vector", "matrix"}, events)
        events.Clear()
        AssertMatrixCells(New Double(,) {{4}, {7}}, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(
            ObserveMatrix(events, "matrix", a), ObserveVector(events, "vector", v)))
        CollectionAssert.AreEqual(New String() {"matrix", "vector"}, events)
        events.Clear()
        AssertMatrixCells(New Double(,) {{4, 2}, {2, 6}}, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(
            ObserveMatrix(events, "matrix", a), ObserveScalar(events, "scalar", 2)))
        CollectionAssert.AreEqual(New String() {"matrix", "scalar"}, events)
        events.Clear()
        CollectionAssert.AreEqual(New Double() {2, 4}, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(
            ObserveVector(events, "vector", v), ObserveScalar(events, "scalar", 2)))
        CollectionAssert.AreEqual(New String() {"vector", "scalar"}, events)
        AssertMatrixCells(originalA, a) : AssertMatrixCells(originalB, b)
        CollectionAssert.AreEqual(New Double() {1, 2}, v)
    End Sub

    <TestMethod>
    Public Sub GenericOuterProductPreservesSupportedTypesAndExistingLongConversion()
        AssertMatrixCells(New Double(,) {{4.5, 6}, {-6, -8}},
            Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.OuterProduct(Of Double)({1.5, -2}, {3, 4}))
        CollectionAssert.AreEqual(New Integer(,) {{6, -8}},
            Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.OuterProduct(Of Integer)({2}, {3, -4}))
        CollectionAssert.AreEqual(New Single(,) {{6, -8}},
            Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.OuterProduct(Of Single)({2.0F}, {3.0F, -4.0F}))
        ' The existing algorithm intentionally converts through Double. Preserve
        ' that observable contract instead of improving integral precision here.
        CollectionAssert.AreEqual(New Long(,) {{9007199254740992L}},
            Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.OuterProduct(Of Long)({9007199254740993L}, {1L}))
        Dim empty = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.OuterProduct(Of Double)(Array.Empty(Of Double)(), {1, 2})
        Assert.AreEqual(0, empty.GetLength(0)) : Assert.AreEqual(2, empty.GetLength(1))
        Dim failure = Assert.ThrowsException(Of NotSupportedException)(Sub()
            Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.OuterProduct(Of Decimal)({1D}, {2D})
        End Sub)
        Assert.AreEqual("Type Decimal is not supported. Allowed types: Double, Integer, Single, Long.", failure.Message)
    End Sub

    <TestMethod>
    Public Sub DotProductAndMultiplyKeepNullDimensionAndEmptyContracts()
        Assert.AreEqual(0.0R, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.DotProduct(Array.Empty(Of Double)(), Array.Empty(Of Double)()))
        Assert.AreEqual(3.5R, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.DotProduct({1, 2, 3}, {4, -1, 0.5}))
        Dim missing = Assert.ThrowsException(Of ArgumentNullException)(Sub()
            Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.DotProduct(Nothing, New Double() {1})
        End Sub)
        Assert.AreEqual("a", missing.ParamName)
        Dim unequal = Assert.ThrowsException(Of ApplicationException)(Sub()
            Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.DotProduct(New Double() {1}, New Double() {1, 2})
        End Sub)
        Assert.AreEqual("DotProduct vectors must have the same length.", unequal.Message)
        Dim shape = Assert.ThrowsException(Of ArgumentException)(Sub()
            Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(New Double(,) {{1, 2}}, New Double(,) {{1, 2}})
        End Sub)
        Assert.AreEqual("Inapropriate matrix dimensions in input matrix.", shape.Message)
    End Sub

    <TestMethod>
    Public Sub EveryDivisionRankRetainsZeroCellsTraceAppendAndInputOwnership()
        Dim matrix(,) As Double = {{4, 8}, {12, 16}}, original = DirectCast(matrix.Clone(), Double(,))
        Dim denominator(,) As Double = {{2, 0}, {0, 4}}, denominatorOriginal = DirectCast(denominator.Clone(), Double(,))
        Dim trace = "prefix"
        AssertMatrixCells(New Double(,) {{2, 0}, {0, 4}}, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(matrix, denominator, trace))
        Assert.AreEqual("prefix" & DivisionWarning & DivisionWarning, trace)
        AssertMatrixCells(New Double(,) {{2, 0}, {0, 4}}, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(matrix, denominator))
        trace = "prefix"
        CollectionAssert.AreEqual(New Double() {0, 4}, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(New Double() {4, 8}, New Double() {0, 2}, trace))
        Assert.AreEqual("prefix" & DivisionWarning, trace)
        trace = "prefix"
        AssertMatrixCells(New Double(,) {{2, 4}, {0, 0}}, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(matrix, New Double() {2, 0}, trace))
        Assert.AreEqual("prefix" & DivisionWarning & DivisionWarning, trace)
        trace = "prefix"
        AssertMatrixCells(New Double(,) {{0, 0}, {0, 0}}, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(matrix, 0.0R, trace))
        Assert.AreEqual("prefix" & DivisionWarning & DivisionWarning & DivisionWarning & DivisionWarning, trace)
        trace = "prefix"
        CollectionAssert.AreEqual(New Double() {0, 0}, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(New Double() {4, 8}, 0.0R, trace))
        Assert.AreEqual("prefix" & DivisionWarning & DivisionWarning, trace)
        AssertMatrixCells(original, matrix) : AssertMatrixCells(denominatorOriginal, denominator)
    End Sub

    <TestMethod>
    Public Sub NamedDivisionPreservesOnePropertyCopyBackAndSingleArgumentEvaluation()
        Dim state As New ByReferenceStorage(Nothing, 0), events As New List(Of String)
        Dim numerator() As Double = {4, 8}, denominator() As Double = {0, 2}
        Dim result = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(
            mat1:=ObserveVector(events, "numerator", numerator),
            mat2:=ObserveVector(events, "denominator", denominator), trace:=state.Trace)
        CollectionAssert.AreEqual(New Double() {0, 4}, result)
        CollectionAssert.AreEqual(New String() {"numerator", "denominator"}, events)
        CollectionAssert.AreEqual(New String() {"trace.get", "trace.set"}, state.Events)
        Assert.AreEqual(DivisionWarning, state.TraceValue)
        CollectionAssert.AreEqual(New Double() {4, 8}, numerator)
        CollectionAssert.AreEqual(New Double() {0, 2}, denominator)
    End Sub

    <TestMethod>
    Public Sub CholeskyPreservesNamedFaultPropertyOmittedFaultAndPartialResult()
        Dim positive(,) As Double = {{4, 0}, {0, 9}}, original = DirectCast(positive.Clone(), Double(,))
        Dim fault = 7
        AssertMatrixCells(New Double(,) {{2, 0}, {0, 3}}, Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(positive, fault))
        Assert.AreEqual(7, fault, "Successful legacy Cholesky does not clear a supplied fault value.")
        AssertMatrixCells(New Double(,) {{2, 0}, {0, 3}}, Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(positive))
        Dim state As New ByReferenceStorage("", 7)
        Dim nonpositive(,) As Double = {{1, 2}, {2, 1}}
        Dim factor = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(a:=nonpositive, fault:=state.Fault, errorRaise:=False)
        AssertMatrixCells(New Double(,) {{1, 0}, {2, -3}}, factor)
        Assert.AreEqual(2, state.FaultValue)
        CollectionAssert.AreEqual(New String() {"fault.get", "fault.set"}, state.Events)
        Dim shortFault As Short = 7
        AssertMatrixCells(New Double(,) {{1, 0}, {2, -3}},
            Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(nonpositive, CInt(shortFault), False))
        Assert.AreEqual(CShort(7), shortFault, "CInt(expression) receives a temporary rather than copying back into Short.")
        AssertMatrixCells(original, positive)
        AssertMatrixCells(New Double(,) {{1, 2}, {2, 1}}, nonpositive)
    End Sub

    <TestMethod>
    Public Sub CholeskyErrorPreservesFaultAndExactExistingMessage()
        Dim nonpositive(,) As Double = {{1, 2}, {2, 1}}, fault = 0
        Dim failure = Assert.ThrowsException(Of ApplicationException)(Sub()
            Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(nonpositive, fault, True)
        End Sub)
        Assert.AreEqual(2, fault)
        Assert.AreEqual("MatrixType not positive-definite. [[1, 2]; [2, 1]]", failure.Message)
        AssertMatrixCells(New Double(,) {{1, 2}, {2, 1}}, nonpositive)
    End Sub

    <TestMethod>
    Public Sub InversePreservesDefaultLuNamedArgumentsFaultAliasAndNoMutation()
        Dim matrix(,) As Double = {{2, 0}, {0, 4}}, aliasMatrix = matrix
        Dim original = DirectCast(matrix.Clone(), Double(,)), fault = 7
        AssertMatrixCells(New Double(,) {{0.5, 0}, {0, 0.25}}, Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.InvertMatrix(matrix))
        AssertMatrixCells(New Double(,) {{0.5, 0}, {0, 0.25}}, Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.InvertMatrix(
            matrix:=aliasMatrix, method:="LU", errorCode:=fault, allowPseudoinverse:=False))
        Assert.AreEqual(7, fault, "Successful legacy LU inversion does not clear supplied errorCode.")
        Dim state As New ByReferenceStorage("", 7)
        AssertMatrixCells(New Double(,) {{0.5, 0}, {0, 0.25}}, Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.InvertMatrix(matrix, "LU", state.Fault, False))
        Assert.AreEqual(7, state.FaultValue)
        CollectionAssert.AreEqual(New String() {"fault.get", "fault.set"}, state.Events)
        Dim shortFault As Short = 7
        AssertMatrixCells(New Double(,) {{0.5, 0}, {0, 0.25}}, Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.InvertMatrix(
            matrix, "LU", CInt(shortFault), False))
        Assert.AreEqual(CShort(7), shortFault)
        AssertMatrixCells(original, matrix) : Assert.AreSame(matrix, aliasMatrix)
    End Sub

    <TestMethod>
    Public Sub InverseRetainsExistingFailurePrecedenceAndMessages()
        Dim nonpositive(,) As Double = {{1, 2}, {2, 1}}
        For Each allowPseudo In {True, False}
            Dim fault = 0
            Dim failure = Assert.ThrowsException(Of ApplicationException)(Sub()
                Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.InvertMatrix(nonpositive, "CHOL", fault, allowPseudo)
            End Sub)
            Assert.AreEqual(2, fault)
            Assert.AreEqual("MatrixType not positive-definite. [[1, 2]; [2, 1]]", failure.Message,
                "Existing raising Cholesky occurs before the nominal inverse fallback branch.")
        Next
        Dim singular(,) As Double = {{1, 2}, {0, 0}}, errorCode = 0
        Dim singularFailure = Assert.ThrowsException(Of ApplicationException)(Sub()
            Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.InvertMatrix(singular, "LU", errorCode)
        End Sub)
        Assert.AreEqual("Singular matrix.", singularFailure.Message) : Assert.AreEqual(2, errorCode)
        AssertMatrixCells(New Double(,) {{1, 2}, {0, 0}}, singular)
        Dim invalidShape = Assert.ThrowsException(Of ArgumentException)(Sub()
            Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.InvertMatrix(New Double(,) {{1, 2, 3}, {4, 5, 6}})
        End Sub)
        Assert.AreEqual("Wrong input matrices dimensions.", invalidShape.Message)
        Dim invalidMethod = Assert.ThrowsException(Of NotImplementedException)(Sub()
            Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.InvertMatrix(New Double(,) {{1, 0}, {0, 1}}, "bogus")
        End Sub)
        Assert.AreEqual("Not implemented error. method = bogus", invalidMethod.Message)
    End Sub

    <TestMethod>
    Public Sub IdentityArgumentsRetainHighestIndexRatherThanCardinality()
        AssertMatrixCells(New Double(,) {{1, 0}, {0, 1}}, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.IdentityMatrix(highestIndex:=1))
        CollectionAssert.AreEqual(New Double() {1, 1}, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.ConstantVector(highestIndex:=1))
        CollectionAssert.AreEqual(New Double() {3, 3}, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.ConstantVector(highestIndex:=1, value:=3))
    End Sub
End Class
