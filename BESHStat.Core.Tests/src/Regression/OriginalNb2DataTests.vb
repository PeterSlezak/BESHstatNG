Option Explicit On
Option Strict On
Imports System
Imports System.Globalization
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class OriginalNb2DataTests
    <DataTestMethod><DataRow("")><DataRow("en-US")><DataRow("sk-SK")>
    Public Sub ParsingUsesInvariantFieldsAndDetachedMatrices(culture As String)
        Dim prior = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim lines = {"id,y,x1,x2", "1,13,-0.5,1.25", "2,1,0.25,-2"}
            Dim first = OriginalNb2Data.ParseValues(lines), second = OriginalNb2Data.ParseValues(lines)
            Assert.AreEqual(2, first.GetLength(0)) : Assert.AreEqual(3, first.GetLength(1))
            Assert.AreEqual(13.0R, first(0, 0)) : Assert.AreEqual(-0.5R, first(0, 1))
            Assert.AreEqual(1.25R, first(0, 2)) : Assert.AreEqual(1.0R, first(1, 0))
            Assert.AreEqual(0.25R, first(1, 1)) : Assert.AreEqual(-2.0R, first(1, 2))
            first(0, 0) = -99 : lines(1) = "mutated"
            Assert.AreEqual(13.0R, second(0, 0))
        Finally
            CultureInfo.CurrentCulture = prior
        End Try
    End Sub

    <TestMethod>
    Public Sub OriginalInputReadsAreFreshAndKeepAllObservations()
        Dim first = OriginalNb2Data.ReadLines("Original input required."), second = OriginalNb2Data.ReadLines("Original input required.")
        Assert.AreEqual(81, first.Length) : CollectionAssert.AreEqual(first, second)
        first(1) = "local mutation"
        Assert.AreEqual("1,13,-1.8,1.0", second(1))
        Dim values = OriginalNb2Data.ParseValues(second)
        Assert.AreEqual(80, values.GetLength(0)) : Assert.AreEqual(3, values.GetLength(1))
        values(0, 0) = -99
        Assert.AreEqual(13.0R, OriginalNb2Data.ReadValues("Original input required.")(0, 0))
    End Sub

    <DataTestMethod><DataRow("1,broken,0,1")><DataRow("1,,0,1")>
    Public Sub InvalidNumericCellsRetainParseFailure(row As String)
        Assert.ThrowsException(Of FormatException)(Sub() OriginalNb2Data.ParseValues({"header", row}))
    End Sub

    <TestMethod>
    Public Sub MissingNumericColumnRetainsIndexFailure()
        Assert.ThrowsException(Of IndexOutOfRangeException)(Sub() OriginalNb2Data.ParseValues({"header", "1,2,3"}))
    End Sub
End Class
