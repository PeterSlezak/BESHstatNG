Option Explicit On
Option Strict On
Imports System
Imports System.Globalization
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class SurvivalReferenceParsingTests
    <DataTestMethod><DataRow("")><DataRow("en-US")><DataRow("sk-SK")>
    Public Sub SelectedValueUsesInvariantParsingWithoutParsingUnrelatedRows(culture As String)
        Dim prior = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim rows = {New String() {"unrelated"}, New String() {"other", "field", "invalid"}, New String() {"case", "field", "0.125"}}
            Assert.AreEqual(0.125R, SurvivalWorkflowReferenceTests.Reference(rows, "case", "field"))
            Assert.AreEqual("invalid", rows(1)(2))
        Finally
            CultureInfo.CurrentCulture = prior
        End Try
    End Sub

    <TestMethod>
    Public Sub MissingAndDuplicateMatchesRetainSingleFailures()
        Dim row = New String() {"case", "field", "0.125"}
        Assert.ThrowsException(Of InvalidOperationException)(Sub() SurvivalWorkflowReferenceTests.Reference({row}, "absent", "field"))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() SurvivalWorkflowReferenceTests.Reference({row, DirectCast(row.Clone(), String())}, "case", "field"))
    End Sub

    <TestMethod>
    Public Sub MatchingMalformedRowsRetainNamedFieldFailures()
        Assert.ThrowsException(Of IndexOutOfRangeException)(Sub() SurvivalWorkflowReferenceTests.Reference({New String() {"case"}}, "case", "field"))
        Assert.ThrowsException(Of IndexOutOfRangeException)(Sub() SurvivalWorkflowReferenceTests.Reference({New String() {"case", "field"}}, "case", "field"))
        Assert.ThrowsException(Of FormatException)(Sub() SurvivalWorkflowReferenceTests.Reference({New String() {"case", "field", "invalid"}}, "case", "field"))
    End Sub
End Class
