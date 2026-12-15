Option Strict On
Imports BESHStatNG.Core.contingencytable
Imports System
Imports System.Globalization
Imports System.Threading
Imports System.Linq
Imports BESHStatNG, BESHStatNG.Core
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class OrdinalResultTests
    <TestMethod>
    Public Sub AuthenticParentNumericBitsAndCultureStringsRemainExact()
        Dim saved=Thread.CurrentThread.CurrentCulture
        Try
            Thread.CurrentThread.CurrentCulture=CultureInfo.GetCultureInfo("en-US")
            Verify(New Integer(,){{12,4,1,0},{3,10,4,1},{0,2,8,14}},0.05R,New Long(){4604764875979480216L,4587755099450884628L,0L,4603834593968096047L,4605695157990864385L,4605114980648756836L,4588158579110174478L,0L,4604135273287328754L,4606094688010184918L,4606358589599888659L,4589379900991233516L,0L,4605203318148285965L,4607348139925754380L,4605201778126200017L,4588457659259492189L,0L,4604185434119699837L,4606218122132700197L},New String(){"0.628316779 to 0.834880881","0.661698889 to 0.879237623","0.780275689 to 1.036797482","0.66726786 to 0.892941564"})
            Thread.CurrentThread.CurrentCulture=CultureInfo.GetCultureInfo("en-US")
            Verify(New Integer(,){{4,2,1},{2,7,3},{0,2,9}},0.05R,New Long(){4603517706354555269L,4593745638731281822L,4524279478470836224L,4599870609897048956L,4605760698174262604L,4603339347117994585L,4593514009422536165L,4524279478470836224L,4599663656251752728L,4605507456523789350L,4605414650721984129L,4595371003065795636L,4524279478470836224L,4602071670853205183L,4607818237615529809L,4603462722179458841L,4593556774745748839L,4521752287437127680L,4599889451751360226L,4605641308896914113L},New String(){"0.34411307 to 0.842157303","0.332624835 to 0.814041832","0.466296498 to 1.141180138","0.345159003 to 0.82890243"})
            Thread.CurrentThread.CurrentCulture=CultureInfo.GetCultureInfo("sk-SK")
            Verify(New Integer(,){{12,4,1,0},{3,10,4,1},{0,2,8,14}},0.05R,New Long(){4604764875979480216L,4587755099450884628L,0L,4603834593968096047L,4605695157990864385L,4605114980648756836L,4588158579110174478L,0L,4604135273287328754L,4606094688010184918L,4606358589599888659L,4589379900991233516L,0L,4605203318148285965L,4607348139925754380L,4605201778126200017L,4588457659259492189L,0L,4604185434119699837L,4606218122132700197L},New String(){"0,628316779 to 0,834880881","0,661698889 to 0,879237623","0,780275689 to 1,036797482","0,66726786 to 0,892941564"})
            Thread.CurrentThread.CurrentCulture=CultureInfo.GetCultureInfo("sk-SK")
            Verify(New Integer(,){{4,2,1},{2,7,3},{0,2,9}},0.05R,New Long(){4603517706354555269L,4593745638731281822L,4524279478470836224L,4599870609897048956L,4605760698174262604L,4603339347117994585L,4593514009422536165L,4524279478470836224L,4599663656251752728L,4605507456523789350L,4605414650721984129L,4595371003065795636L,4524279478470836224L,4602071670853205183L,4607818237615529809L,4603462722179458841L,4593556774745748839L,4521752287437127680L,4599889451751360226L,4605641308896914113L},New String(){"0,34411307 to 0,842157303","0,332624835 to 0,814041832","0,466296498 to 1,141180138","0,345159003 to 0,82890243"})
            Thread.CurrentThread.CurrentCulture=CultureInfo.GetCultureInfo("en-US")
            Verify(New Integer(,){{12,4,1,0},{3,10,4,1},{0,2,8,14}},0.01R,New Long(){4604764875979480216L,4587755099450884628L,0L,4603542278174424076L,4605987473784536356L,4605114980648756836L,4588158579110174478L,0L,4603827426923089150L,4606402534374424522L,4606358589599888659L,4589379900991233516L,0L,4604840305548720226L,4607529646225537250L,4605201778126200017L,4588457659259492189L,0L,4603866075687237185L,4606537480565162849L},New String(){"0.595863206 to 0.867334453","0.627521077 to 0.913415435","0.739973194 to 1.077099977","0.631811952 to 0.928397472"})
            Thread.CurrentThread.CurrentCulture=CultureInfo.GetCultureInfo("en-US")
            Verify(New Integer(,){{4,2,1},{2,7,3},{0,2,9}},0.01R,New Long(){4603517706354555269L,4593745638731281822L,4524279478470836224L,4598461011676393421L,4606465497284590372L,4603339347117994585L,4593514009422536165L,4524279478470836224L,4598301117550655904L,4606188725874337762L,4605414650721984129L,4595371003065795636L,4524279478470836224L,4600161569870359169L,4608295762861241313L,4603462722179458841L,4593556774745748839L,4521752287437127680L,4598520328630407680L,4606325870457390386L},New String(){"0.26586465 to 0.920405723","0.256988743 to 0.889677923","0.360264593 to 1.247212042","0.269157403 to 0.904904031"})
            Thread.CurrentThread.CurrentCulture=CultureInfo.GetCultureInfo("sk-SK")
            Verify(New Integer(,){{12,4,1,0},{3,10,4,1},{0,2,8,14}},0.01R,New Long(){4604764875979480216L,4587755099450884628L,0L,4603542278174424076L,4605987473784536356L,4605114980648756836L,4588158579110174478L,0L,4603827426923089150L,4606402534374424522L,4606358589599888659L,4589379900991233516L,0L,4604840305548720226L,4607529646225537250L,4605201778126200017L,4588457659259492189L,0L,4603866075687237185L,4606537480565162849L},New String(){"0,595863206 to 0,867334453","0,627521077 to 0,913415435","0,739973194 to 1,077099977","0,631811952 to 0,928397472"})
            Thread.CurrentThread.CurrentCulture=CultureInfo.GetCultureInfo("sk-SK")
            Verify(New Integer(,){{4,2,1},{2,7,3},{0,2,9}},0.01R,New Long(){4603517706354555269L,4593745638731281822L,4524279478470836224L,4598461011676393421L,4606465497284590372L,4603339347117994585L,4593514009422536165L,4524279478470836224L,4598301117550655904L,4606188725874337762L,4605414650721984129L,4595371003065795636L,4524279478470836224L,4600161569870359169L,4608295762861241313L,4603462722179458841L,4593556774745748839L,4521752287437127680L,4598520328630407680L,4606325870457390386L},New String(){"0,26586465 to 0,920405723","0,256988743 to 0,889677923","0,360264593 to 1,247212042","0,269157403 to 0,904904031"})
        Finally
            Thread.CurrentThread.CurrentCulture=saved
        End Try
    End Sub
    Private Shared Sub Verify(table As Integer(,), alpha As Double, expected As Long(), text As String())
        Dim before=DirectCast(table.Clone(),Integer(,)),result=Global.BESHStatNG.Core.contingencytable.OrdinalAssociationDetailed(table,alpha)
        ApplyOrdinalSuccessor(table.GetLength(1), alpha, expected)
        Assert.AreEqual(4,result.Measures.Count)
        For index=0 To 3
            Dim value=result.Measures(index),legacy=value.ToLegacyResult()
            Dim actual={value.Estimate,value.StandardError,value.PValue,value.LowerLimit,value.UpperLimit}
            For field=0 To 4
                Assert.AreEqual(expected(index*5+field),BitConverter.DoubleToInt64Bits(actual(field)),value.Id & " field " & field)
            Next
            Assert.AreEqual(text(index),value.LegacyInterval) : Assert.AreEqual(text(index),legacy.strSpecialInformation)
            Assert.AreEqual(alpha,value.Alpha)
            legacy.TestStatistics1=999 : Assert.AreNotEqual(999.0,value.Estimate)
        Next
        CollectionAssert.AreEqual(before,table)
    End Sub
    ' The parent literals stay intact. These are the only independently checked successor fields.
    Private Shared Sub ApplyOrdinalSuccessor(columns As Integer, alpha As Double, expected As Long())
        Dim changes As (Position As Integer, PreviousBits As Long, CurrentBits As Long)()
        If columns = 4 Then
            If alpha = 0.05R Then
                changes = {
                    (1, 4587755099450884628L, 4587755099450884627L),
                    (2, 0L, 3962180047878301999L),
                    (7, 0L, 3962180047878301999L),
                    (11, 4589379900991233516L, 4589379900991233515L),
                    (12, 0L, 3962180047878301771L),
                    (13, 4605203318148285965L, 4605203318148285966L),
                    (17, 0L, 3991874059786158421L)}
            Else
                changes = {
                    (1, 4587755099450884628L, 4587755099450884627L),
                    (2, 0L, 3962180047878301999L),
                    (7, 0L, 3962180047878301999L),
                    (11, 4589379900991233516L, 4589379900991233515L),
                    (12, 0L, 3962180047878301771L),
                    (17, 0L, 3991874059786158421L)}
            End If
        Else
            If alpha = 0.05R Then
                changes = {
                    (2, 4524279478470836224L, 4524279478471002964L),
                    (7, 4524279478470836224L, 4524279478471002939L),
                    (11, 4595371003065795636L, 4595371003065795637L),
                    (12, 4524279478470836224L, 4524279478471002964L),
                    (13, 4602071670853205183L, 4602071670853205182L),
                    (14, 4607818237615529809L, 4607818237615529810L),
                    (17, 4521752287437127680L, 4521752287437028552L)}
            Else
                changes = {
                    (2, 4524279478470836224L, 4524279478471002964L),
                    (7, 4524279478470836224L, 4524279478471002939L),
                    (11, 4595371003065795636L, 4595371003065795637L),
                    (12, 4524279478470836224L, 4524279478471002964L),
                    (13, 4600161569870359169L, 4600161569870359168L),
                    (17, 4521752287437127680L, 4521752287437028552L)}
            End If
        End If
        For Each change In changes
            Assert.AreEqual(change.PreviousBits, expected(change.Position), "Authenticated predecessor bit pattern")
            expected(change.Position) = change.CurrentBits
        Next
    End Sub

    <TestMethod>
    Public Sub OrderedPairReferenceAndColumnsDependentSomersOrientation()
        Dim table As Integer(,)={{12,4,1,0},{3,10,4,1},{0,2,8,14}}
        Dim result=Global.BESHStatNG.Core.contingencytable.OrdinalAssociationDetailed(table)
        Dim expected={.7315988297622367,.7704682562482046,.9085365853658537,.7801047120418848}
        For index=0 To 3
            Assert.AreEqual(expected(index),result.Measures(index).Estimate,2E-13+1E-11*Math.Abs(expected(index)))
        Next
        Dim transposed(3,2) As Integer
        For row=0 To 2
            For column=0 To 3
                transposed(column,row)=table(row,column)
            Next
        Next
        Assert.AreEqual(.6861089792785878,Global.BESHStatNG.Core.contingencytable.OrdinalAssociationDetailed(transposed).Measures(3).Estimate,2E-13+1E-11)
        Dim reversed(2,3) As Integer
        For row=0 To 2
            For column=0 To 3
                reversed(row,column)=table(2-row,column)
            Next
        Next
        Dim negative=Global.BESHStatNG.Core.contingencytable.OrdinalAssociationDetailed(reversed)
        For index=0 To 3
            Assert.AreEqual(-result.Measures(index).Estimate,negative.Measures(index).Estimate,2E-13+1E-11)
        Next
    End Sub
    <TestMethod>
    Public Sub ConstantMarginChartEligibilityDoesNotChangeLegacyZeroOrUndefinedFields()
        Dim result=Global.BESHStatNG.Core.contingencytable.OrdinalAssociationDetailed(New Integer(,){{5,0},{0,0}})
        Assert.IsFalse(result.PlotAvailable)
        StringAssert.Contains(result.PlotDiagnostic,"degenerate margins")
        Assert.AreEqual(0.0,result.Measures(1).Estimate)
        Assert.AreEqual(0.0,result.Measures(1).StandardError)
        Assert.IsTrue(Double.IsNaN(result.Measures(1).LowerLimit))
        Assert.IsTrue(Double.IsNaN(result.Measures(1).UpperLimit))
        Assert.IsTrue(Double.IsNaN(result.Measures(1).PValue))
        StringAssert.Contains(result.Measures(1).LegacyInterval, "positive asymptotic standard error")
        Assert.IsTrue(Double.IsNaN(result.Measures(0).Estimate))
        Assert.AreEqual(0.0,result.ToLegacyResults().Item2.TestStatistics1)
    End Sub
End Class
