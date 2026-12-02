Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG.Core.Agreement
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ComparisonSemanticDescriptionTests
    <DataTestMethod><DataRow(0.05)><DataRow(0.01)>
    Public Sub DunnettDescriptionUsesStoredFamilyControlDfAlphaAndOriginalStatuses(alpha As Double)
        Dim result=DunnettPlotTests.RetainedWorked(alpha).Result
        Dim text=ComparisonChartPolicy.DescribeDunnett(result)
        Assert.IsTrue(text.IndexOf("two-sided",StringComparison.OrdinalIgnoreCase)>=0)
        StringAssert.Contains(text,"Treatment minus control")
        StringAssert.Contains(text,"reference/no effect = 0")
        StringAssert.Contains(text,result.Control.Id)
        StringAssert.Contains(text,"pooled df = " & result.DegreesOfFreedom.ToString("R",Globalization.CultureInfo.InvariantCulture))
        For Each row In result.Comparisons
            StringAssert.Contains(text,row.Group.Id)
            StringAssert.Contains(text,If(row.BoundaryUnresolved,"Numerically unresolved",If(row.Reject,"Reject difference = 0","Do not reject difference = 0")))
        Next
    End Sub

    <DataTestMethod><DataRow(0.05)><DataRow(0.01)>
    Public Sub BlandLoaMeaningDoesNotTurnSelectedAlphaIntoLoaCoverage(alpha As Double)
        Dim model As New BlandAltmanAgreement({10.0,12,14,16,18},{10.5,11.5,14.4,15.7,18.2},"Reference","Test",New BlandAltmanOptions With {.Alpha=alpha})
        Dim result=model.Fit(),before={result.BiasCI.Estimate,result.LowerLoACI.Estimate,result.UpperLoACI.Estimate}
        Dim text=AgreementPlotPolicy.DescribeBland("Bland-Altman","Mean of methods","Test minus reference",result)
        StringAssert.Contains(text,"1.96 SD")
        StringAssert.Contains(text,"not confidence intervals")
        StringAssert.Contains(text,"captured alpha = " & alpha.ToString("R",Globalization.CultureInfo.InvariantCulture))
        Assert.IsFalse(text.Contains("99% limits of agreement"))
        CollectionAssert.AreEqual(before,New Double(){result.BiasCI.Estimate,result.LowerLoACI.Estimate,result.UpperLoACI.Estimate})
    End Sub
    <DataTestMethod><DataRow("")><DataRow("   ")>
    Public Sub BlankCustomAgreementTitlesUseKnownFamilyDescriptions(title As String)
        StringAssert.Contains(AgreementPlotPolicy.DescribeIdentity(title,"Reference","Test"),"Lin concordance plot")
        StringAssert.Contains(AgreementPlotPolicy.DescribeRegression(title,"Reference","Test"),"Method comparison regression")
        Assert.AreEqual("User custom title",AgreementPlotPolicy.DisplayTitle("User custom title","Known procedure"))
        Assert.AreEqual("Lin concordance plot",AgreementPlotPolicy.DisplayTitle(title,"Lin concordance plot"))
    End Sub
End Class
