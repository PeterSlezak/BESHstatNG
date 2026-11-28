Option Strict On
Imports System
Imports System.Linq
Imports System.Globalization
Imports System.IO
Imports System.Xml.Linq
Imports System.Threading
Imports BESHStatNG.parametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class Cochran60Tests
    Public Shared Function Analyze(groups As Double()(),Optional alpha As Double=.05) As CochranCResult60
        Return CochranC60.Analyze(groups,Enumerable.Range(1,groups.Length).Select(Function(i) "id-" & i).ToArray(),Enumerable.Repeat("same",groups.Length).ToArray(),alpha)
    End Function
    Public Shared Function Gear() As Double()()
        Dim rows=File.ReadAllLines(Path.Combine(AppContext.BaseDirectory,"TestData","Cochran60","gear-wide.csv")).Skip(1).Select(Function(line) line.Split(","c).Select(Function(v) Double.Parse(v,CultureInfo.InvariantCulture)).ToArray()).ToArray()
        Return Enumerable.Range(0,10).Select(Function(g) rows.Select(Function(r) r(g)).ToArray()).ToArray()
    End Function
    Private Shared Sub Near(expected As Double,actual As Double)
        Assert.AreEqual(expected,actual,1E-10+1E-8*Math.Abs(expected))
    End Sub
    Public Shared Sub Capture(name As String,result As CochranCResult60)
        Dim folder=Environment.GetEnvironmentVariable("BESH_5961_CAPTURE")
        If String.IsNullOrEmpty(folder) Then Return
        Directory.CreateDirectory(folder)
        Dim x As New XElement("cochran",New XAttribute("available",result.Available),New XAttribute("alpha",result.Alpha),New XAttribute("C",result.Statistic),New XAttribute("critical",result.Critical),New XAttribute("p",result.ProbabilityBound),New XAttribute("sum",result.SumVariance),New XAttribute("overall",result.OverallVariance),New XAttribute("criticalVariance",result.CriticalVariance),New XAttribute("reject",result.Reject),New XAttribute("calibration",result.ProbabilityCalibration),New XAttribute("criticalCalibration",result.CriticalCalibration))
        For Each row In result.Groups
            x.Add(New XElement("group",New XAttribute("id",row.Id),New XAttribute("n",row.Count),New XAttribute("variance",row.Variance),New XAttribute("share",row.Share),New XAttribute("maximum",row.IsObservedMaximum),New XAttribute("flagged",row.IsFlagged)))
        Next
        x.Save(Path.Combine(folder,name & ".xml"))
    End Sub
    <DataTestMethod> <DataRow(.05,True)> <DataRow(.01,False)>
    Public Sub NistGearIndependentReferenceAndBothVarianceUnits(alpha As Double,reject As Boolean)
        Dim result=Analyze(Gear(),alpha)
        Assert.IsTrue(result.Available,result.Diagnostic)
        Near(.2771266540642722,result.Statistic) : Near(.012103905445215026,result.ProbabilityBound)
        Near(If(alpha=.05,.24388295216002978,.2813869215735419),result.Critical)
        Assert.AreEqual(.00003942464646464646,result.OverallVariance,1E-14+1E-8*.00003942464646464646)
        Assert.AreEqual(If(alpha=.05,.00008600938779510383,.00009923578767493577),result.CriticalVariance,1E-14)
        Assert.AreEqual(reject,result.Reject) : Assert.AreEqual(reject,result.Groups(5).IsFlagged)
        CollectionAssert.AreEqual(New String(){"id-6"},result.MaximumIds.ToArray())
        Assert.AreEqual(CochranCalibration60.ConservativeUpperBound,result.ProbabilityCalibration)
        Capture("gear-" & alpha.ToString(CultureInfo.InvariantCulture),result)
    End Sub
    <TestMethod>
    Public Sub FrozenBaseRBetaAndFDesignMatrix()
        For Each line In File.ReadAllLines(Path.Combine(AppContext.BaseDirectory,"TestData","Cochran60","design-reference.tsv")).Skip(1)
            Dim v=line.Split(ChrW(9)).Select(Function(s) Double.Parse(s,CultureInfo.InvariantCulture)).ToArray(),k=CInt(v(0)),n=CInt(v(1)),alpha=v(2)
            Dim groups=Enumerable.Range(0,k).Select(Function(g) Enumerable.Range(0,n).Select(Function(r) (r-(n-1)/2.0)*(1+g Mod 7)).ToArray()).ToArray()
            Dim result=Analyze(groups,alpha)
            If v(5)=0 Then
                'R itself underflows here: retain an explicit unresolved positive
                'tail, never certify a rounded-zero reference as numerical agreement.
                Assert.IsFalse(result.Available)
                StringAssert.Contains(result.Diagnostic,"below representable probability range")
                Continue For
            End If
            Assert.IsTrue(result.Available,$"k={k},n={n},alpha={alpha}: {result.Diagnostic}")
            Near(v(3),result.Statistic) : Near(v(4),result.Critical) : Near(v(5),result.ProbabilityBound) : Near(v(7),result.OverallVariance)
            Assert.AreEqual(result.Statistic>result.Critical,result.Reject)
            Assert.AreEqual(If(k=2 OrElse result.Critical>=.5,CochranCalibration60.ExactDisjointTail,CochranCalibration60.ConservativeUpperBound),result.CriticalCalibration)
            Capture($"design-{k}-{n}-{alpha.ToString(CultureInfo.InvariantCulture)}",result)
        Next
    End Sub
    <TestMethod>
    Public Sub AnalyticUniformDirichletTinyComplementAndZeroCases()
        Dim ordinary=Analyze({New Double(){-1,0,1},New Double(){-2,0,2},New Double(){-3,0,3}})
        Near(9/14.0,ordinary.Statistic) : Near(75/196.0,ordinary.ProbabilityBound) : Near(1-Math.Sqrt(.05/3),ordinary.Critical)
        Assert.AreEqual(CochranCalibration60.ExactDisjointTail,ordinary.ProbabilityCalibration)
        For Each scale In {10.0,1E6,1E12}
            Dim result=Analyze({New Double(){-1,0,1},New Double(){-1,0,1},New Double(){-scale,0,scale}})
            Assert.IsTrue(result.Available,result.Diagnostic)
            Dim ref=3*Math.Pow(2/(scale*scale+2),2)
            Assert.AreEqual(ref,result.ProbabilityBound,ref*.01)
            Assert.IsTrue(result.Reject AndAlso result.Groups(2).IsFlagged)
        Next
        Dim positive=Analyze({New Double(){0,0,0},New Double(){-1,0,1},New Double(){0,0,0}})
        Assert.IsTrue(positive.Available) : Assert.AreEqual(1.0,positive.Statistic) : Assert.AreEqual(0.0,positive.ProbabilityBound)
        Assert.IsFalse(Analyze({New Double(){1,1},New Double(){2,2}}).Available)
        Dim tied=Analyze({New Double(){-1,0,1},New Double(){-1,0,1},New Double(){-1,0,1}})
        Assert.AreEqual(3,tied.MaximumIds.Count) : Assert.IsFalse(tied.Reject)
    End Sub
    <TestMethod>
    Public Sub InvarianceIdentityCopiesInvalidAndCancellation()
        Dim raw=Gear(),expected=Analyze(raw),shifted=raw.Select(Function(g) g.Select(Function(v) v+1000).ToArray()).ToArray()
        Near(expected.Statistic,Analyze(shifted).Statistic)
        For Each factor In {1E-150,1E150}
            Dim scaled=Analyze(raw.Select(Function(g) g.Select(Function(v) v*factor).ToArray()).ToArray())
            Assert.IsTrue(scaled.Available,scaled.Diagnostic) : Near(expected.Statistic,scaled.Statistic)
        Next
        Near(expected.Statistic,Analyze(raw.Reverse().ToArray()).Statistic)
        Dim original=expected.Groups(0).Variance : raw(0)(0)=999
        Assert.AreEqual(original,expected.Groups(0).Variance)
        Assert.ThrowsException(Of NotSupportedException)(Sub() DirectCast(expected.Groups,Collections.Generic.IList(Of CochranGroup60)).Clear())
        For Each bad In {Nothing,New Double()(){},New Double()(){New Double(){1},New Double(){1,2}},New Double()(){New Double(){1,2},New Double(){1,2,3}},New Double()(){New Double(){1,Double.NaN},New Double(){1,2}},New Double()(){New Double(){-Double.MaxValue,Double.MaxValue},New Double(){1,2}}}
            Dim k=If(bad Is Nothing,0,bad.Length)
            Assert.IsFalse(CochranC60.Analyze(bad,Enumerable.Range(0,k).Select(Function(i) CStr(i)).ToArray(),New String(k-1){}).Available)
        Next
        Assert.IsFalse(CochranC60.Analyze(Gear(),Enumerable.Repeat("same",10).ToArray(),New String(9){}).Available)
        Assert.IsFalse(Analyze(Gear(),Double.NaN).Available)
        Dim token As New CancellationToken(True)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() CochranC60.Analyze(Gear(),New String(9){},New String(9){},cancellation:=token))
    End Sub
End Class
