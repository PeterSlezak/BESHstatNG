Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports System.Globalization
Imports System.Reflection
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common.ChartPreparation
Imports SpecialtyChartPolicyReferenceFixtures
Imports SpecialtyChartGeometryReferenceFixtures
<TestClass>
Public Class SpecialtyChartCompletionLegendTests
    <DataTestMethod><DataRow("")><DataRow("sk-SK")>
    Public Sub OrderedLegendPoliciesPreserveSourceSemantics(culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            For Each method In GetType(SpecialtyPlotPolicyReference).GetMethods(BindingFlags.Static Or BindingFlags.Public).Where(Function(m) m.Name <> "PolarSquare")
                Dim current = GetType(SpecialtyLegendPolicy).GetMethod(method.Name)
                For i As Integer = 0 To 79
                    Dim expectedError As String = Nothing, actualError As String = Nothing
                    Dim expected = SpecialtyPlotCases.Invoke(method, SpecialtyPlotPolicyCases.Arguments(method, i), expectedError)
                    Dim actual = SpecialtyPlotCases.Invoke(current, SpecialtyPlotPolicyCases.Arguments(method, i), actualError)
                    Assert.AreEqual(expectedError, actualError, method.Name & i)
                    If expectedError = "None" Then Assert.AreEqual(SpecialtyPlotCases.Snapshot(expected), SpecialtyPlotCases.Snapshot(actual))
                Next
            Next
            Dim keys As Integer() = {3, 1, 3, 0}
            Dim order = SpecialtyLegendPolicy.SankeyLegendOrder(keys)
            CollectionAssert.AreEqual(New Integer() {3, 1, 0, 2}, order)
            keys(0) = -999
            CollectionAssert.AreEqual(New Integer() {3, 1, 0, 2}, order)
            For mode As Integer = -1 To 3
                Dim choice = SpecialtyLegendPolicy.LadderLegendChoice(True, mode, 0)
                Assert.AreEqual(mode = 2, choice.RecordGroup)
                If mode <> 2 Then Assert.IsTrue(choice.Keep)
            Next
            Dim groupLegend = SpecialtyLegendPolicy.CdfLegendChoice(True, False, True, True)
            Assert.IsFalse(groupLegend.KeepEmpirical)
            Assert.IsTrue(groupLegend.KeepFitted)
            Assert.IsTrue(groupLegend.RenameRepresentative)
            Dim curveLegend = SpecialtyLegendPolicy.CdfLegendChoice(True, True, True, True)
            Assert.IsTrue(curveLegend.KeepEmpirical AndAlso curveLegend.KeepFitted)
            Assert.IsFalse(curveLegend.RenameRepresentative)
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub
End Class
