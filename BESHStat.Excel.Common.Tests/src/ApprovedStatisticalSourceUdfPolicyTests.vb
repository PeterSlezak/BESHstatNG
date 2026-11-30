Option Strict On
Option Explicit On
Imports BESHStatNG.Core

Imports System.Globalization
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ApprovedStatisticalSourceUdfPolicyTests
    Private Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function

    <DataTestMethod, DataRow("Invariant"), DataRow("sk-SK")>
    Public Sub ExistingPortableUdfPreparersConsumeApprovedCore(name As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = If(name = "Invariant", CultureInfo.InvariantCulture, CultureInfo.GetCultureInfo(name))
            Dim mw = UdfInferencePreparation.ComputeMannWhitney(New Double() {1, 2}, New Double() {3, 4})
            Assert.AreEqual(1.0R / 6.0R, mw.pValueExactLowerSide, 2.0E-15R)
            Assert.AreEqual(1.0R, mw.pValueExactUpperSide)
            Dim mh = UdfContingencyPreparation.MantelHaenszelBody(New Double(,) {{1, 2}, {1, 4}}, 0.05R, AddressOf Finite)
            Assert.AreEqual(5, mh.GetLength(0))
            Assert.AreEqual(2, mh.GetLength(1))
            Assert.AreEqual(0.0R, CDbl(mh(0, 1)))
            Assert.AreEqual(1.0R, CDbl(mh(2, 1)))
            Dim odds = UdfContingencyPreparation.OddsRatioBody(New Integer(,) {{50000, 100000}, {150000, 200000}}, 0.05R, AddressOf Finite)
            Assert.IsNotNull(odds)
            Assert.AreEqual(2.0R / 3.0R, CDbl(odds(0, 1)), 5.0E-15R)
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub
End Class
