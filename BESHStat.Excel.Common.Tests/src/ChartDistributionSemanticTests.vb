Option Explicit On
Option Strict On
Imports System
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Xml.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ChartDistributionSemanticTests
    Private Shared Sub Capture(name As String, value As String)
        Dim folder=Environment.GetEnvironmentVariable("BESH_CHART_SEMANTIC_CAPTURE")
        If String.IsNullOrWhiteSpace(folder) Then Return
        Directory.CreateDirectory(folder)
        File.WriteAllText(Path.Combine(folder,If(Environment.Version.Major>=10,"net10-","net48-") & name),value)
    End Sub

    <DataTestMethod> <DataRow(.05,True)> <DataRow(.01,False)>
    Public Sub CochranSvgDistinguishesStoredMaximumAndFlagWithoutColor(alpha As Double,flagged As Boolean)
        Dim result=CochranCPreparation.Prepare(CochranPlotTests.Input(),alpha),spec=CochranVarianceSpec.Build(result)
        Dim before=result.Groups.Select(Function(row) BitConverter.DoubleToInt64Bits(row.Variance)).ToArray()
        Dim raw=spec.ToSvg(),svg=XDocument.Parse(raw),ns=XNamespace.Get("http://www.w3.org/2000/svg")
        Assert.AreSame(result,spec.Source)
        CollectionAssert.AreEqual(before,result.Groups.Select(Function(row) BitConverter.DoubleToInt64Bits(row.Variance)).ToArray())
        Assert.AreEqual("img",CStr(svg.Root.Attribute("role")))
        Assert.IsNotNull(svg.Root.Attribute("aria-label"))
        StringAssert.Contains(svg.Root.Element(ns+"desc").Value,"Overall sample variance (N-1) is descriptive")
        StringAssert.Contains(svg.Root.Element(ns+"desc").Value,"alpha=" & alpha.ToString("G",CultureInfo.InvariantCulture))
        Dim role=If(flagged,"flagged","observed-maximum")
        Assert.AreEqual(1,svg.Descendants().Count(Function(node) CStr(node.Attribute("data-role"))=role))
        Assert.AreEqual(1,svg.Descendants(ns+"text").Count(Function(node) node.Value=If(flagged,"FLAG","max")))
        Assert.AreEqual(10,svg.Descendants(ns+"circle").Count())
        Assert.AreEqual(2,svg.Descendants(ns+"line").Count())
        Assert.IsFalse(raw.Contains("red = flagged"))
        Dim maximum=svg.Descendants(ns+"circle").Single(Function(node) CBool(node.Attribute("data-maximum")))
        Assert.AreEqual(3.5R,CDbl(maximum.Attribute("r")),"The base circle must lie inside the diamond's 5/sqrt(2) inradius so the noncolor glyph is visible.")
        Assert.AreEqual(result.Groups(5).Id,CStr(maximum.Attribute("data-id")))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(result.Groups(5).Variance),BitConverter.DoubleToInt64Bits(CDbl(maximum.Attribute("data-variance"))))
        Capture("cochran-semantic-" & alpha.ToString(CultureInfo.InvariantCulture) & ".svg",raw)
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub KsFixedChartCarriesEffectiveAlphaStoredDecisionAndTieQualification(tied As Boolean)
        Dim values=If(tied,New Double(){.1,.1,.8},New Double(){.1,.3,.8})
        Dim result=KolmogorovSmirnov.Compute(values,New FixedUniformCdf(0,1),.1)
        Dim spec=KolmogorovSmirnovPlotSpec.Build(result,"id&1","sample <α>","Fixed uniform(0,1)",result.CalibrationMethod,result.PValue)
        StringAssert.Contains(spec.Title,"alpha=0.1")
        StringAssert.Contains(spec.Title,"nominal do not reject")
        StringAssert.Contains(spec.AccessibleDescription(),"no CDF confidence band")
        StringAssert.Contains(spec.AccessibleDescription(),result.CalibrationMethod)
        If tied Then StringAssert.Contains(spec.AccessibleDescription(),"approximate calibration with ties")
        Dim raw=spec.ToSvg(),svg=XDocument.Parse(raw),ns=XNamespace.Get("http://www.w3.org/2000/svg")
        StringAssert.Contains(svg.Root.Element(ns+"desc").Value,"sample <α>")
        Assert.AreEqual(spec.Title,CStr(svg.Root.Attribute("aria-label")))
        Assert.IsFalse(raw.Contains("sample <α>"),"User text must be escaped in XML markup.")
        Dim witness=spec.Series(2).Payload
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(result.PositiveWitness.X),BitConverter.DoubleToInt64Bits(witness.XValues(0)))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(result.PositiveWitness.Reference),BitConverter.DoubleToInt64Bits(witness.YValues(0)))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(result.PositiveWitness.Empirical),BitConverter.DoubleToInt64Bits(witness.YValues(1)))
        Capture("ks-fixed-semantic-" & tied & ".svg",raw)
    End Sub

    <TestMethod>
    Public Sub KsUnavailableCalibrationNeverClaimsANominalDecision()
        Dim result=KolmogorovSmirnov.ComputeStatistic({.1,.3,.8},New FixedUniformCdf(0,1),.1)
        Dim spec=KolmogorovSmirnovPlotSpec.Build(result,"g","sample","Fixed uniform","Statistic only",Nothing)
        Assert.IsTrue(spec.Available)
        StringAssert.Contains(spec.Title,"decision unavailable")
        StringAssert.Contains(spec.AccessibleDescription(),"decision unavailable")
        Assert.IsFalse(spec.Title.Contains("nominal reject"))
        Assert.IsFalse(spec.Title.Contains("nominal do not reject"))
    End Sub

    <TestMethod>
    Public Sub KsRefittedMonteCarloSeparatesSimulationUncertaintyFromCdfGeometry()
        Dim values=New Double(){0,1,1,2,20},options As New FittedNormalKsOptions(1999)
        Dim first=FittedNormalKs.Compute(values,options,.1)
        Assert.IsTrue(first.PValue.HasValue)
        Assert.IsTrue(first.PValue.Value>0 AndAlso first.PValue.Value<1)
        Dim fitted=FittedNormalKs.Compute(values,options,first.PValue.Value)
        Dim spec=KolmogorovSmirnovPlotSpec.Build(fitted.Statistic,"f","fit",fitted.NullMode,fitted.CalibrationMethod,fitted.PValue,fitted:=fitted)
        Assert.IsTrue(fitted.NearAlpha)
        StringAssert.Contains(spec.Title,"boundary-uncertain MC")
        StringAssert.Contains(spec.AccessibleDescription(),"Boundary-uncertain Monte Carlo decision")
        StringAssert.Contains(spec.AccessibleDescription(),"95% Wilson score interval for binomial exceedance probability b/B")
        StringAssert.Contains(spec.AccessibleDescription(),"not a CDF confidence band")
        StringAssert.Contains(spec.AccessibleDescription(),"B=1999")
        StringAssert.Contains(spec.AccessibleDescription(),"seed=2731263")
        Assert.AreEqual("KS63-Xorshift32-13-17-5-BoxMuller-1",fitted.Version)
        Assert.AreSame(fitted,spec.FittedResult)
        Assert.AreSame(fitted.Statistic,spec.Statistic)
        Assert.AreEqual(4,spec.Series.Count)
        Capture("ks-fitted-semantic.svg",spec.ToSvg())
    End Sub

    <TestMethod>
    Public Sub DerivedDescriptionsDoNotAddImplicitSerializedProperties()
        CollectionAssert.AreEquivalent(New String(){"Source","Scale","Width","Height","Diagnostic","Available","Labels","Title","CriticalLabel"},
            GetType(CochranVarianceSpec).GetProperties().Select(Function(item) item.Name).ToArray())
        CollectionAssert.AreEquivalent(New String(){"Available","Diagnostic","GroupId","GroupLabel","NullMode","CalibrationLabel","PValue","Title","XMinimum","XMaximum","Statistic","FittedResult","Fit","CalibrationAvailable","DecisionAvailable","Reject","Series"},
            GetType(KolmogorovSmirnovPlotSpec).GetProperties().Select(Function(item) item.Name).ToArray())
        For Each kind In {GetType(CochranVarianceSpec),GetType(KolmogorovSmirnovPlotSpec)}
            Assert.IsNull(kind.GetProperty("AccessibleDescription"))
            Assert.IsNotNull(kind.GetMethod("AccessibleDescription",Type.EmptyTypes))
        Next
    End Sub

    <TestMethod>
    Public Sub KsPortableHeadingEnclosesLongUnicodeLabelsWithoutChangingLocalGeometry()
        Dim label=String.Concat(Enumerable.Repeat("sample αβ <&> 🧪 ",40))
        Dim result=KolmogorovSmirnov.Compute({.1,.3,.8},New FixedUniformCdf(0,1),.1)
        Dim spec=KolmogorovSmirnovPlotSpec.Build(result,"id",label,"Fixed uniform",result.CalibrationMethod,result.PValue)
        Dim svg=XDocument.Parse(spec.ToSvg()),ns=XNamespace.Get("http://www.w3.org/2000/svg")
        Dim heading=svg.Root.Elements(ns+"text").Where(Function(node) CStr(node.Attribute("data-role"))="chart-heading").ToArray()
        Assert.IsTrue(heading.Length>1)
        Assert.AreEqual(spec.Title,String.Concat(heading.Select(Function(node) node.Value)))
        Assert.IsTrue(heading.All(Function(node) CDbl(node.Attribute("x"))+CDbl(node.Attribute("textLength"))<=960))
        Assert.IsTrue(heading.All(Function(node) CStr(node.Attribute("lengthAdjust"))="spacingAndGlyphs"))
        Dim body=svg.Root.Element(ns+"g"),offset=(heading.Length-1)*18
        Assert.AreEqual("translate(0 " & offset.ToString(CultureInfo.InvariantCulture) & ")",CStr(body.Attribute("transform")))
        Assert.AreEqual("0 0 960 " & (600+offset).ToString(CultureInfo.InvariantCulture),CStr(svg.Root.Attribute("viewBox")))
        Assert.IsTrue(CDbl(heading.Last().Attribute("y"))+13<60+offset)
        Assert.AreEqual(5,body.Elements(ns+"path").Count(),"Axis plus four unchanged series paths remain inside one translated body.")
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(result.PositiveWitness.X),BitConverter.DoubleToInt64Bits(spec.Series(2).Payload.XValues(0)))
        Capture("ks-long-label-semantic.svg",svg.ToString())
    End Sub
End Class
