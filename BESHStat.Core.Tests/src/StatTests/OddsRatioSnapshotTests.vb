Option Strict On
Imports BESHStatNG.Core.contingencytable
Imports System
Imports System.Globalization
Imports System.Threading
Imports BESHStatNG, BESHStatNG.Core
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class OddsRatioSnapshotTests
    <DataTestMethod> <DataRow("en-US")> <DataRow("sk-SK")>
    Public Sub RawSnapshotPreservesIndependentArithmeticAndLazyLegacyFormatting(culture As String)
        Dim saved=Thread.CurrentThread.CurrentCulture
        Try
            Thread.CurrentThread.CurrentCulture=CultureInfo.GetCultureInfo(culture)
            For Each alpha In {.05,.01}
                Dim table As Integer(,)={{12,8},{6,14}}, before=DirectCast(table.Clone(),Integer(,))
                Dim detailed=Global.BESHStatNG.Core.contingencytable.OddsRatioDetailed(table,alpha),legacy=detailed.ToLegacyResults()
                Assert.AreEqual(3.5,detailed.Woolf.Estimate)
                Assert.AreEqual(legacy.Item1.LowerLimit,detailed.Woolf.LowerLimit)
                Assert.AreEqual(legacy.Item2.UpperLimit,detailed.Cornfield.UpperLimit)
                Assert.IsTrue(detailed.Woolf.Available) : Assert.IsTrue(detailed.Cornfield.Available)
                If alpha=.05 Then
                    Assert.AreEqual(.944789570471642,detailed.Woolf.LowerLimit,2E-13+1E-11)
                    Assert.AreEqual(12.9658501563314,detailed.Woolf.UpperLimit,2E-13+1E-11*13)
                End If
                'The first legacy getter still chooses its original formatting convention.
                Dim expected As New ConfidenceIntervalResult With {.alpha=alpha,.Estimate=3.5,.LowerLimit=detailed.Woolf.LowerLimit,.UpperLimit=detailed.Woolf.UpperLimit}
                Assert.AreEqual(expected.strConfidenceInterval(CIformat.LL_to_UL),legacy.Item1.strConfidenceInterval(CIformat.LL_to_UL))
                Dim again=detailed.ToLegacyResults()
                expected=New ConfidenceIntervalResult With {.alpha=alpha,.Estimate=3.5,.LowerLimit=detailed.Woolf.LowerLimit,.UpperLimit=detailed.Woolf.UpperLimit}
                Assert.AreEqual(expected.strConfidenceInterval(),again.Item1.strConfidenceInterval())
                legacy.Item1.Estimate=99 : Assert.AreEqual(3.5,detailed.Woolf.Estimate)
                CollectionAssert.AreEqual(before,table)
            Next
        Finally
            Thread.CurrentThread.CurrentCulture=saved
        End Try
    End Sub
    <TestMethod>
    Public Sub ZeroCellsAndDegenerateConditionalStatusAreNotRepaired()
        Dim zero=Global.BESHStatNG.Core.contingencytable.OddsRatioDetailed(New Integer(,){{0,8},{6,14}})
        Assert.IsFalse(zero.Woolf.Available) : Assert.IsTrue(Double.IsNaN(zero.Woolf.LowerLimit))
        Assert.AreEqual("Unavailable: Woolf interval requires positive cells.",zero.ToLegacyResults().Item1.strConfidenceInterval())
        Dim empty=Global.BESHStatNG.Core.contingencytable.OddsRatioDetailed(New Integer(,){{0,0},{6,14}})
        Assert.AreEqual(0.0,empty.Cornfield.LowerLimit)
        Assert.IsTrue(Double.IsPositiveInfinity(empty.Cornfield.UpperLimit))
        StringAssert.Contains(empty.ToLegacyResults().Item2.strConfidenceInterval(),"Uninformative")
    End Sub
    <TestMethod>
    Public Sub SwapsAndTransposeKeepActualRiskOrientationAndNoNewParameterPolicy()
        Dim table As Integer(,)={{12,8},{6,14}}
        Dim original=Global.BESHStatNG.Core.contingencytable.RiskRatio(table)
        Assert.AreEqual(11.0/6,original.Estimate)
        Assert.AreEqual(.964685823597378,original.LowerLimit,2E-13+1E-11)
        Assert.AreEqual(3.48415103538819,original.UpperLimit,2E-13+1E-11*4)
        Assert.AreEqual(2.0,Global.BESHStatNG.Core.contingencytable.RiskRatio(New Integer(,){{12,6},{8,14}}).Estimate)
        Assert.AreEqual(1/original.Estimate,Global.BESHStatNG.Core.contingencytable.RiskRatio(New Integer(,){{8,12},{14,6}}).Estimate)
        Assert.AreEqual(1/3.5,Global.BESHStatNG.Core.contingencytable.OddsRatioDetailed(New Integer(,){{6,14},{12,8}}).Woolf.Estimate)
        For Each alpha In {0.0,1.0,Double.NaN,Double.PositiveInfinity}
            Assert.ThrowsException(Of ArgumentException)(Sub() Global.BESHStatNG.Core.contingencytable.OddsRatioDetailed(table,alpha))
        Next
        Assert.ThrowsException(Of ArgumentException)(Sub() Global.BESHStatNG.Core.contingencytable.OddsRatioDetailed(New Integer(,){{-1,2},{3,4}}))
    End Sub
End Class
