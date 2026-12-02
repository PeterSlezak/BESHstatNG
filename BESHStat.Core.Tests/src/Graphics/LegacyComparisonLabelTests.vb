Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG.Core.parametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class LegacyComparisonLabelTests
    Private Shared Function Project(names As String(),pairs As Integer(,),estimates As Double(),lower As Double(),upper As Double()) As MultipleComparisonPlotData
        Dim groups=names.Select(Function(name) New Double(){1,2}).ToArray()
        Dim model As New OneWayANOVA(groups,names),raw(pairs.GetLength(0)-1,7) As Object
        For row=0 To pairs.GetLength(0)-1
            raw(row,1)=estimates(row) : raw(row,3)=pairs(row,0) : raw(row,4)=pairs(row,1)
            raw(row,6)=lower(row) : raw(row,7)=upper(row)
        Next
        Dim before=raw.Cast(Of Object)().ToArray()
        Dim method=GetType(OneWayANOVA).GetMethod("BuildMcpPlotData",BindingFlags.Instance Or BindingFlags.NonPublic)
        Dim result=DirectCast(method.Invoke(model,{raw,pairs.GetLength(0),"Tukey-Kramer",.137}),MultipleComparisonPlotData)
        CollectionAssert.AreEqual(before,raw.Cast(Of Object)().ToArray(),"Label projection must not mutate authoritative contrast rows.")
        Return result
    End Function
    Private Shared Sub Exact(expected As Double(),actual As Double())
        CollectionAssert.AreEqual(expected.Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray(),actual.Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray())
    End Sub
    <DataTestMethod><DataRow("duplicate")><DataRow("unique")><DataRow("empty")><DataRow("tagged")>
    Public Sub StoredPairOrdinalsDisambiguateOnlyAmbiguousCaptionsAndKeepExactArrays(kind As String)
        Dim names=If(kind="unique",New String(){"Alpha","β","<第三>"},If(kind="empty",New String(){Nothing,"","C"},If(kind="tagged",New String(){"same","same","same [group 1]"},New String(){"same","same","same"})))
        Dim pairs As Integer(,)={{2,0},{1,2},{0,1}},estimates={1.125,-2.5,3.0E-80},lower={-4.0,-5,1.0E-80},upper={5.0,2,4.0E-80}
        Dim result=Project(names,pairs,estimates,lower,upper),expected As String()
        Select Case kind
            Case "unique" : expected={"<第三> vs. Alpha","β vs. <第三>","Alpha vs. β"}
            Case "empty" : expected={"C [group 3] vs.  [group 1]"," [group 2] vs. C [group 3]"," [group 1] vs.  [group 2]"}
            Case "tagged" : expected={"same [group 1] [group 3] vs. same [group 1]","same [group 2] vs. same [group 1] [group 3]","same [group 1] vs. same [group 2]"}
            Case Else : expected={"same [group 3] vs. same [group 1]","same [group 2] vs. same [group 3]","same [group 1] vs. same [group 2]"}
        End Select
        CollectionAssert.AreEqual(expected,result.Labels)
        Assert.AreEqual(3,result.Labels.Distinct(StringComparer.Ordinal).Count())
        Assert.AreEqual(.137,result.Alpha)
        Assert.AreEqual("Tukey-Kramer",result.ProcedureName)
        Exact(estimates,result.Estimates) : Exact(lower,result.LowerLimits) : Exact(upper,result.UpperLimits)
    End Sub
    <TestMethod>
    Public Sub DistinctGroupNamesWithCollidingPairTextStillUseStoredIdentities()
        Dim result=Project({"A vs. B","C","A","B vs. C"},New Integer(,){{0,1},{2,3}},{1.0,2.0},{0.0,1.0},{2.0,3.0})
        CollectionAssert.AreEqual(New String(){"A vs. B [group 1] vs. C [group 2]","A [group 3] vs. B vs. C [group 4]"},result.Labels)
    End Sub
End Class
