Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports System
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class NestedAnovaApprovedPolicyTests
    <TestMethod>
    Public Sub CommonRetainsActualNaNAndHistoricalNotApplicableWrapper()
        Dim data As Object(,) = {{"G1", "S1", 1.0}, {"G1", "S1", 1.0}, {"G1", "S2", 1.0}, {"G1", "S2", 1.0},
                                 {"G2", "S3", 1.0}, {"G2", "S3", 1.0}, {"G2", "S4", 1.0}, {"G2", "S4", 1.0}}
        Dim tables = UdfInferencePreparation38.BuildNestedAnovaTables(data, {"A", "B", "Y"})
        Assert.IsTrue(tables.Count > 0)
        Dim seenNaN As Boolean = False, seenSentinel As Boolean = False
        For Each table In tables
            For Each value As Object In table.returnSelf()
                If TypeOf value Is Double AndAlso Double.IsNaN(CDbl(value)) Then seenNaN = True
                If TypeOf value Is String AndAlso CStr(value).Contains("Not Applicable") Then seenSentinel = True
            Next
        Next
        Assert.IsTrue(seenNaN)
        Assert.IsTrue(seenSentinel)
    End Sub
End Class
