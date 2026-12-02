Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ProspectiveChartSemanticTests
    'These tests call pre-existing shipping commands: compile with fixture-only
    'AlternativeText property to observe the pre-correction red assertions.
    <DataTestMethod><DataRow(0.05)><DataRow(0.01)>
    Public Sub StandardDunnettDisplaysOriginalDecisionAndDirection(alpha As Double)
        Dim result=DunnettPlotTests.RetainedWorked(alpha).Result, diagnostic=""
        Dim data=DunnettMcp.Prepare(result,diagnostic),shape As New DunnettMcpFollowupTests.DunnettPlotShape
        graphics.MultipleComparisonPlotExcel.RenderMcp(data,10,20,560,Function() shape)
        StringAssert.Contains(shape.Chart.ChartTitle.Text,"Treatment minus control")
        For index=0 To result.Comparisons.Length-1
            Dim row=result.Comparisons(index),label=shape.Chart.Collection.Items(0).Labels(index).DataLabel.Text
            StringAssert.Contains(label,If(row.BoundaryUnresolved,"Numerically unresolved",If(row.Reject,"Reject difference = 0","Do not reject difference = 0")))
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(row.Difference),BitConverter.DoubleToInt64Bits(DirectCast(shape.Chart.Collection.Items(0).XValues,Double())(index)))
        Next
        StringAssert.Contains(shape.AlternativeText,"alpha")
        StringAssert.Contains(shape.AlternativeText,"simultaneous")
        StringAssert.Contains(shape.AlternativeText,"reference")
    End Sub

    <DataTestMethod><DataRow(True,0.05)><DataRow(False,0.01)>
    Public Sub StandardHsuDisplaysWeakZeroMeaningInBothDirections(highest As Boolean,alpha As Double)
        Dim result=HsuMcbPlotTests.SmallFamily(0,alpha:=alpha,direction:=If(highest,BestDirection.HighestMean,BestDirection.LowestMean))
        Dim diagnostic="",data=HsuMcbMcp.Prepare(HsuMcbPlotTests.Prepared(result),diagnostic)
        Dim shape As New DunnettMcpFollowupTests.DunnettPlotShape
        graphics.MultipleComparisonPlotExcel.RenderMcp(data,10,20,560,Function() shape)
        StringAssert.Contains(shape.Chart.ChartTitle.Text,"Constrained zero bounds are not equivalence")
        StringAssert.Contains(shape.Chart.ChartTitle.Text,If(highest,"Highest mean is best","Lowest mean is best"))
        StringAssert.Contains(shape.AlternativeText,"weak bounds")
        For index=0 To result.Comparisons.Count-1
            Assert.AreEqual(result.Comparisons(index).Estimate,DirectCast(shape.Chart.Collection.Items(0).XValues,Double())(index))
            StringAssert.Contains(shape.Chart.Collection.Items(0).Labels(index).DataLabel.Text,"candidate")
        Next
    End Sub
End Class
