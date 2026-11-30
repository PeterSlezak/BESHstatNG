Option Strict On
Imports System
Imports System.Linq
Imports System.Globalization
Imports System.Xml.Linq
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class HsuMcb58Tests
    Public Shared Function Prepared(result As HsuMcbResult56,Optional plot As Boolean=True) As HsuMcbPrepared57
        Return DirectCast(Activator.CreateInstance(GetType(HsuMcbPrepared57),Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic,Nothing,New Object(){result,plot},CultureInfo.InvariantCulture),HsuMcbPrepared57)
    End Function
    Public Shared Function SmallFamily(difference As Double,Optional scale As Double=1,Optional label As String="T",Optional alpha As Double=.05,Optional direction As BestDirection=BestDirection.HighestMean) As HsuMcbResult56
        Return HsuMcb56.Analyze({New DunnettGroup53("a",label,2,difference*scale,scale*scale),New DunnettGroup53("b","",2,0,scale*scale)},direction,alpha)
    End Function
    <DataTestMethod> <DataRow(True,.05)> <DataRow(False,.05)> <DataRow(True,.01)> <DataRow(False,.01)>
    Public Sub SameFrozenResultDrivesTableNeutralSpecSvgAndMcpPayload(highest As Boolean,alpha As Double)
        Dim direction=If(highest,BestDirection.HighestMean,BestDirection.LowestMean),result=HsuMcb57Tests.Replay("unequal",direction,alpha),captured=Prepared(result),spec=captured.BoundSpec
        Assert.IsTrue(spec.Available,spec.Diagnostic) : Assert.AreSame(result,spec.Source) : Assert.AreSame(result,captured.Result)
        Dim data=spec.ToPlotData(),svg=XDocument.Parse(spec.ToSvg()),ns=XNamespace.Get("http://www.w3.org/2000/svg")
        Assert.AreEqual("Mean minus best of other means",ComparisonChartPolicy35.AxisTitle(data))
        Assert.AreEqual("Hsu MCB Simultaneous " & If(alpha=.05,"95","99") & "% Bounds" & vbLf & HsuMcbPrepared57.DirectionText(direction),ComparisonChartPolicy35.BuildTitle(data))
        Dim groups=svg.Descendants(ns+"g").Where(Function(g) g.Attribute("data-id") IsNot Nothing).ToArray()
        Assert.AreEqual(result.Groups.Count,groups.Length)
        For i=0 To result.Comparisons.Count-1
            Dim row=result.Comparisons(i),x=groups(i)
            Assert.AreEqual(row.Group.Id,CStr(x.Attribute("data-id")))
            Assert.AreEqual(row.Estimate,data.Estimates(i)) : Assert.AreEqual(row.Lower,data.LowerLimits(i)) : Assert.AreEqual(row.Upper,data.UpperLimits(i))
            Assert.AreEqual(row.Estimate,CDbl(x.Attribute("data-estimate")))
            Assert.AreEqual(row.Retained,CBool(x.Attribute("data-retained")))
            Assert.IsTrue(data.Labels(i).Contains(row.Group.Id))
            Assert.IsTrue(spec.Scale.Min<=row.Lower AndAlso spec.Scale.Max>=row.Upper)
        Next
        data.Estimates(0)=999 : data.Labels(0)="mutated"
        Assert.AreNotEqual(999.0,spec.ToPlotData().Estimates(0))
        Assert.AreNotEqual("mutated",spec.Labels(0))
        Assert.AreEqual(spec.ToSvg(),spec.ToSvg())
        If alpha=.05 Then AssertEquivalentSvg(IO.File.ReadAllText(IO.Path.Combine(AppContext.BaseDirectory,"TestData","HsuMcb58","unequal-" & If(highest,"high","low") & ".svg")),spec.ToSvg())
        Assert.ThrowsException(Of NotSupportedException)(Sub() DirectCast(spec.Labels,Collections.Generic.IList(Of String)).Add("extra"))
        Capture("unequal-" & CInt(direction) & "-" & alpha.ToString(CultureInfo.InvariantCulture),spec)
    End Sub
    Private Shared Sub AssertEquivalentSvg(expected As String,actual As String)
        'Framework and modern .NET use different shortest round-trip decimal
        'spellings. Compare structure/text/semantic facts exactly and measured
        'positions at 1e-9 point, independently of statistical acceptance budgets.
        Dim left=XDocument.Parse(expected).Root.DescendantsAndSelf().ToArray(),right=XDocument.Parse(actual).Root.DescendantsAndSelf().ToArray()
        Assert.AreEqual(left.Length,right.Length)
        Dim pattern="[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?"
        For i=0 To left.Length-1
            Assert.AreEqual(left(i).Name,right(i).Name)
            Assert.AreEqual(left(i).Value,right(i).Value)
            Assert.AreEqual(left(i).Attributes().Count(),right(i).Attributes().Count())
            For Each attribute In left(i).Attributes()
                Dim value=right(i).Attribute(attribute.Name).Value
                If attribute.Value=value Then Continue For
                If attribute.Name.LocalName="d" Then
                    Assert.AreEqual(Text.RegularExpressions.Regex.Replace(attribute.Value,pattern,"#"),Text.RegularExpressions.Regex.Replace(value,pattern,"#"))
                    Dim a=Text.RegularExpressions.Regex.Matches(attribute.Value,pattern).Cast(Of Text.RegularExpressions.Match)().ToArray(),b=Text.RegularExpressions.Regex.Matches(value,pattern).Cast(Of Text.RegularExpressions.Match)().ToArray()
                    Assert.AreEqual(a.Length,b.Length)
                    For j=0 To a.Length-1
                        Assert.AreEqual(Double.Parse(a(j).Value,CultureInfo.InvariantCulture),Double.Parse(b(j).Value,CultureInfo.InvariantCulture),1e-9)
                    Next
                ElseIf {"x","x1","x2","y","y1","y2","cx","cy"}.Contains(attribute.Name.LocalName) Then
                    Assert.AreEqual(Double.Parse(attribute.Value,CultureInfo.InvariantCulture),Double.Parse(value,CultureInfo.InvariantCulture),1e-9)
                ElseIf {"data-estimate","data-lower","data-upper"}.Contains(attribute.Name.LocalName) Then
                    Assert.AreEqual(Double.Parse(attribute.Value,CultureInfo.InvariantCulture),Double.Parse(value,CultureInfo.InvariantCulture))
                Else
                    Assert.AreEqual(attribute.Value,value)
                End If
            Next
        Next
    End Sub
    <DataTestMethod> <DataRow(-3.0,1.0)> <DataRow(0.0,1.0)> <DataRow(3.0,1.0)> <DataRow(100.0,1.0)> <DataRow(-1.0,1e-150)> <DataRow(1.0,1e150)>
    Public Sub SignedAndExtremeScalesKeepAsymmetricExactBoundsAndUnicode(difference As Double,scale As Double)
        Dim label=If(difference=100,New String("W"c,220),String.Concat(Enumerable.Repeat("Ž" & Char.ConvertFromUtf32(&H1F9EA),50))),result=SmallFamily(difference,scale,label)
        Assert.IsTrue(result.Available,result.Diagnostic)
        For Each direction In {BestDirection.HighestMean,BestDirection.LowestMean}
            Dim r=SmallFamily(difference,scale,label,direction:=direction),spec=HsuMcbBoundSpec58.Build(r)
            Assert.IsTrue(spec.Available,spec.Diagnostic)
            Assert.IsTrue(spec.Height>=320 AndAlso spec.Height<=6000)
            Dim svg=XDocument.Parse(spec.ToSvg()),ns=XNamespace.Get("http://www.w3.org/2000/svg")
            For Each labelText As XElement In svg.Descendants(ns+"g").Where(Function(g) g.Attribute("data-id") IsNot Nothing).Elements(ns+"text")
                Dim center=CDbl(labelText.Attribute("x")),halfWidth=labelText.Value.Length*5.0
                Assert.IsTrue(center-halfWidth>=12 AndAlso center+halfWidth<=888)
            Next
            Assert.IsTrue(spec.Labels.All(Function(s) s.Replace(vbLf,"").Contains("vs best of others")))
            Capture("stress-" & difference.ToString(CultureInfo.InvariantCulture) & "-" & scale.ToString(CultureInfo.InvariantCulture) & "-" & CInt(direction),spec)
        Next
    End Sub
    <TestMethod>
    Public Sub DegenerateBoundaryOffUnavailableAndCultureAreExplicit()
        Dim zero=SmallFamily(0,alpha:=.5),spec=HsuMcbBoundSpec58.Build(zero)
        Assert.IsTrue(spec.Available,spec.Diagnostic)
        CollectionAssert.AreEqual(New Double(){0,0},spec.ToPlotData().LowerLimits)
        CollectionAssert.AreEqual(New Double(){0,0},spec.ToPlotData().UpperLimits)
        Assert.IsTrue(zero.Comparisons.All(Function(r) r.Retained AndAlso r.Boundary))
        Capture("exact-zero",spec)
        Assert.IsNull(Prepared(zero,False).BoundSpec)
        Dim saved=CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture=CultureInfo.GetCultureInfo("sk-SK")
            Assert.AreEqual("Hsu MCB Simultaneous 50% Bounds" & vbLf & "Highest mean is best",ComparisonChartPolicy35.BuildTitle(spec.ToPlotData()))
            XDocument.Parse(spec.ToSvg())
        Finally
            CultureInfo.CurrentCulture=saved
        End Try
        For Each label In {New String("L"c,241),"line" & vbLf & "break",ChrW(&HD800).ToString()}
            Dim result=SmallFamily(1,label:=label),unavailable=HsuMcbBoundSpec58.Build(result)
            Assert.IsTrue(result.Available,result.Diagnostic) : Assert.IsFalse(unavailable.Available)
            Assert.IsFalse(String.IsNullOrWhiteSpace(unavailable.Diagnostic))
        Next
        Dim huge=HsuMcb56.Analyze({New DunnettGroup53("a","A",2,0,1),New DunnettGroup53("b","B",2,Double.MaxValue*.99,1)},BestDirection.HighestMean)
        Assert.IsTrue(huge.Available,huge.Diagnostic) : Assert.IsFalse(HsuMcbBoundSpec58.Build(huge).Available)
        Assert.IsFalse(HsuMcbBoundSpec58.Build(Nothing).Available)
    End Sub
    <TestMethod>
    Public Sub ReplayedTwentyGroupFamilyUsesEveryIdentityWithoutRerunningInference()
        Dim result=HsuMcb57Tests.Replay("domain-8",BestDirection.HighestMean,.05),spec=HsuMcbBoundSpec58.Build(result)
        Assert.IsTrue(spec.Available,spec.Diagnostic)
        Assert.AreEqual(20,spec.Labels.Count)
        Assert.IsTrue(spec.Height<=6000)
        For i=0 To 19 : Assert.IsTrue(spec.Labels(i).Contains(result.Groups(i).Id)) : Next
        Capture("twenty-groups",spec)
    End Sub
    <DataTestMethod> <DataRow(True)> <DataRow(False)>
    Public Sub DownloadExampleLabelsUseProductionSpecAndUnchangedStoredNumbers(highest As Boolean)
        Dim direction=If(highest,BestDirection.HighestMean,BestDirection.LowestMean),original=HsuMcb57Tests.Replay("unequal",direction,.05)
        Capture("unequal-" & CInt(direction) & "-0.05",HsuMcbBoundSpec58.Build(original))
        Dim result=HsuMcb57Tests.Replay("unequal",direction,.05,{"A","B","C","D"}),captured=Prepared(result)
        Assert.AreSame(result,captured.BoundSpec.Source)
        For i=0 To 3
            CollectionAssert.AreEqual(New Double(){original.Comparisons(i).Estimate,original.Comparisons(i).Lower,original.Comparisons(i).Upper},New Double(){result.Comparisons(i).Estimate,result.Comparisons(i).Lower,result.Comparisons(i).Upper})
        Next
        Capture("help-" & If(highest,"high","low"),captured.BoundSpec)
    End Sub
    Public Shared Sub Capture(key As String,spec As HsuMcbBoundSpec58)
        Dim path=Environment.GetEnvironmentVariable("BESH_MCB_SCENES")
        If String.IsNullOrEmpty(path) Then Return
        path=IO.Path.Combine(path,If(Environment.Version.Major<5,"net48","net10")) : IO.Directory.CreateDirectory(path)
        IO.File.WriteAllText(IO.Path.Combine(path,key & ".svg"),spec.ToSvg(),New Text.UTF8Encoding(False))
        Dim x As New XElement("spec",New XAttribute("key",key),New XAttribute("alpha",spec.Source.Alpha),New XAttribute("direction",CInt(spec.Source.Direction)),New XAttribute("min",spec.Scale.Min),New XAttribute("max",spec.Scale.Max),New XAttribute("major",spec.Scale.Scale),New XAttribute("height",spec.Height),New XAttribute("width",spec.Width))
        For i=0 To spec.Source.Comparisons.Count-1
            Dim row=spec.Source.Comparisons(i)
            x.Add(New XElement("row",New XAttribute("id",row.Group.Id),New XAttribute("label",spec.Labels(i)),New XAttribute("estimate",row.Estimate),New XAttribute("lower",row.Lower),New XAttribute("upper",row.Upper),New XAttribute("retained",row.Retained),New XAttribute("boundary",row.Boundary)))
        Next
        Dim document As New XDocument(x) : document.Save(IO.Path.Combine(path,key & ".xml"))
    End Sub
End Class
