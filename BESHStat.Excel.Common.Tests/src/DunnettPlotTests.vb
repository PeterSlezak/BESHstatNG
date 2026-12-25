Option Strict On
Imports System
Imports System.Globalization
Imports System.Linq
Imports System.Xml.Linq
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class DunnettPlotTests
    'Replay accepted immutable result facts for presentation checks, without rerunning
    'quadrature. Reflection is confined to this test fixture; production APIs stay unchanged.
    Private Shared Function Rehydrate(Of T)(ParamArray arguments As Object()) As T
        Return DirectCast(Activator.CreateInstance(GetType(T),Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic,
            Nothing,arguments,CultureInfo.InvariantCulture),T)
    End Function
    Public Shared Function RetainedWorked(alpha As Double) As DunnettPrepared
        Dim document=XDocument.Load(Global.System.IO.Path.Combine(AppContext.BaseDirectory,"TestData","Dunnett55","retained-worked-results.xml"))
        Dim r=document.Root.Elements("result").Single(Function(e) CDbl(e.Attribute("alpha"))=alpha)
        Dim groups=r.Elements("group").Select(Function(g) New DunnettGroup(CStr(g.Attribute("Id")),CStr(g.Attribute("Label")),CInt(g.Attribute("Count")),CDbl(g.Attribute("Mean")),CDbl(g.Attribute("WithinSse")))).ToArray()
        Dim critical=CDbl(r.Attribute("critical")), lo=CDbl(r.Attribute("critical_lower")), hi=CDbl(r.Attribute("critical_upper"))
        Dim rows=r.Elements("comparison").Select(Function(c)
                                                      Dim p=c.Element("probability")
                                                      Dim probability=Rehydrate(Of DunnettProbability)(CDbl(p.Attribute("Value")),CDbl(p.Attribute("ErrorBound")),CBool(p.Attribute("Available")),CStr(p.Attribute("Diagnostic")),CInt(p.Attribute("Evaluations")))
                                                      Dim row=Rehydrate(Of DunnettComparison)(groups.Single(Function(g) g.Id=CStr(c.Attribute("groupId"))),CDbl(c.Attribute("Difference")),CDbl(c.Attribute("StandardError")),CDbl(c.Attribute("Statistic")),probability,critical,lo,hi,alpha)
                                                      Assert.AreEqual(CDbl(c.Attribute("Lower")),row.Lower)
                                                      Assert.AreEqual(CDbl(c.Attribute("Upper")),row.Upper)
                                                      Assert.AreEqual(CBool(c.Attribute("Reject")),row.Reject)
                                                      Assert.AreEqual(CBool(c.Attribute("BoundaryUnresolved")),row.BoundaryUnresolved)
                                                      Return row
                                                  End Function).ToArray()
        Dim result=Rehydrate(Of DunnettResult)(groups,groups.Single(Function(g) g.Id=CStr(r.Attribute("controlId"))),alpha,CDbl(r.Attribute("df")),CDbl(r.Attribute("mse")),critical,lo,hi,rows,"")
        Return Rehydrate(Of DunnettPrepared)(result,True)
    End Function
    <DataTestMethod> <DataRow(0.05)> <DataRow(0.01)>
    Public Sub RetainedWorkedValuesTablesDecisionsAndAlignedProductionScene(alpha As Double)
        Dim prepared=RetainedWorked(alpha), scene=prepared.Scene
        Assert.IsTrue(scene.Available,scene.Diagnostic)
        Assert.AreSame(prepared.Result,scene.Source)
        AssertTextAlignment(scene)
        Dim expected=XDocument.Load(Global.System.IO.Path.Combine(AppContext.BaseDirectory,"TestData","Dunnett55","retained-worked-results.xml")).Root.Elements("result").Single(Function(e) CDbl(e.Attribute("alpha"))=alpha).Elements("table").ToArray()
        Assert.AreEqual(expected.Length,prepared.Tables.Count)
        For i=0 To expected.Length-1
            Dim values=prepared.Tables(i).Artifact.Model.Values
            Assert.AreEqual(values.Length,expected(i).Elements("cell").Count())
            For Each cell In expected(i).Elements("cell")
                Dim value=values(CInt(cell.Attribute("row")),CInt(cell.Attribute("column"))), type=CStr(cell.Attribute("type"))
                If value Is Nothing Then
                    Assert.AreEqual("",CStr(cell.Attribute("value")))
                Else
                    Assert.AreEqual(type,value.GetType().FullName)
                    If TypeOf value Is Double Then
                        Assert.AreEqual(CStr(cell.Attribute("ieee_hex")),BitConverter.DoubleToInt64Bits(CDbl(value)).ToString("X16",CultureInfo.InvariantCulture))
                    Else
                        Dim original = CStr(cell.Attribute("value"))
                        If original.StartsWith("Dunnett simultaneous CI plot:", StringComparison.Ordinal) Then
                            Dim note = CStr(value)
                            StringAssert.Contains(note, "chart data prepared")
                            StringAssert.Contains(note, "Display depends on the supported output options and available space.")
                            Assert.IsFalse(note.Contains("NOT_RUN") OrElse note.Contains("portable scene"))
                        Else
                            Assert.AreEqual(original, Convert.ToString(value,CultureInfo.InvariantCulture))
                        End If
                    End If
                End If
            Next
        Next
        Capture(If(alpha=0.05,"worked-unequal","worked-unequal-01"),scene)
    End Sub
    Public Shared Function SingleFamily(difference As Double, Optional scale As Double=1, Optional label As String="Treatment") As DunnettResult
        Return Dunnett.Analyze({New DunnettGroup("t","" & label,2,difference*scale,scale*scale),New DunnettGroup("c","Control",2,0,scale*scale)},"c")
    End Function
    Public Shared Function CaptureDirectory() As String
        Dim base=Environment.GetEnvironmentVariable("BESH_DUNNETT_SCENES")
        Return If(String.IsNullOrEmpty(base),Nothing,Global.System.IO.Path.Combine(base,If(Environment.Version.Major<5,"net48","net10")))
    End Function
    Public Shared Sub Capture(key As String, scene As DunnettPlotScene)
        Dim directory=CaptureDirectory()
        If String.IsNullOrEmpty(directory) Then Return
        Global.System.IO.Directory.CreateDirectory(directory)
        Dim inv=CultureInfo.InvariantCulture, root As New XElement("capture",
            New XAttribute("key",key),New XAttribute("available",scene.Available),New XAttribute("diagnostic",scene.Diagnostic))
        If scene.Available Then
            root.Add(New XAttribute("alpha",scene.Source.Alpha.ToString("R",inv)),New XAttribute("critical",scene.Source.Critical.ToString("R",inv)),
                New XAttribute("controlId",scene.Source.Control.Id),New XAttribute("controlLabel",If(scene.Source.Control.Label,"")),
                New XAttribute("width",scene.Width.ToString("R",inv)),New XAttribute("height",scene.Height.ToString("R",inv)),
                New XAttribute("minimum",scene.DomainMinimum.ToString("R",inv)),New XAttribute("maximum",scene.DomainMaximum.ToString("R",inv)),
                New XAttribute("plotLeft",scene.PlotLeft.ToString("R",inv)),New XAttribute("plotWidth",scene.PlotWidth.ToString("R",inv)))
            For Each row In scene.Source.Comparisons
                root.Add(New XElement("row",New XAttribute("id",row.Group.Id),New XAttribute("label",If(row.Group.Label,"")),
                    New XAttribute("difference",row.Difference.ToString("R",inv)),New XAttribute("se",row.StandardError.ToString("R",inv)),
                    New XAttribute("lower",row.Lower.ToString("R",inv)),New XAttribute("upper",row.Upper.ToString("R",inv)),
                    New XAttribute("p",row.AdjustedProbability.Value.ToString("R",inv)),New XAttribute("reject",row.Reject),New XAttribute("boundary",row.BoundaryUnresolved)))
            Next
            For Each p In scene.Primitives
                root.Add(New XElement("primitive",New XAttribute("id",p.Id),New XAttribute("kind",p.Kind),New XAttribute("role",p.Role),
                    New XAttribute("x",p.X.ToString("R",inv)),New XAttribute("y",p.Y.ToString("R",inv)),New XAttribute("x2",p.X2.ToString("R",inv)),
                    New XAttribute("y2",p.Y2.ToString("R",inv)),New XAttribute("text",p.Text),New XAttribute("centerText",p.CenterText),New XAttribute("dashed",p.Dashed),New XAttribute("filled",p.Filled)))
            Next
            Global.System.IO.File.WriteAllText(Global.System.IO.Path.Combine(directory,key & ".svg"),scene.ToSvg())
        End If
        Dim document As New XDocument(root)
        document.Save(Global.System.IO.Path.Combine(directory,key & ".xml"))
    End Sub
    Public Shared Sub AssertTextAlignment(scene As DunnettPlotScene)
        Dim svg=XDocument.Parse(scene.ToSvg()), ns=svg.Root.Name.Namespace
        Dim labels=svg.Descendants(ns+"text").ToArray(), text=scene.Primitives.Where(Function(p) p.Kind="text").ToArray()
        Assert.AreEqual(text.Length,labels.Length)
        For i=0 To text.Length-1
            Dim p=text(i), centered=p.Role="tick" OrElse p.Role="zero-label" OrElse p.Role="axis-label"
            Assert.AreEqual(centered,p.CenterText)
            Assert.AreEqual(If(centered,"middle","start"),CStr(labels(i).Attribute("text-anchor")))
            Assert.AreEqual(If(centered,p.X+p.X2/2,p.X),Double.Parse(CStr(labels(i).Attribute("x")),CultureInfo.InvariantCulture),0.000001)
            If p.Role="zero-label" Then Assert.AreEqual(scene.X(0),p.X+p.X2/2)
            If p.Role="axis-label" Then Assert.AreEqual(scene.PlotLeft+scene.PlotWidth/2,p.X+p.X2/2)
        Next
    End Sub
    <DataTestMethod> <DataRow(-8.0)> <DataRow(-1.0)> <DataRow(0.0)> <DataRow(1.0)> <DataRow(8.0)>
    Public Sub SignedIntervalsZeroLineStoredDecisionsAndProductionSvg(difference As Double)
        Dim family=SingleFamily(difference), scene=DunnettPlotScene.Build(family)
        Assert.IsTrue(scene.Available,scene.Diagnostic)
        Assert.AreSame(family,scene.Source)
        Dim row=family.Comparisons(0), interval=scene.Primitives.Single(Function(p) p.Role="interval"), marker=scene.Primitives.Single(Function(p) p.Role="marker")
        Assert.AreEqual(scene.X(row.Lower),interval.X)
        Assert.AreEqual(scene.X(row.Upper),interval.X2)
        Assert.AreEqual(scene.X(row.Difference),marker.X)
        Assert.IsTrue(interval.X<=marker.X AndAlso marker.X<=interval.X2)
        Assert.AreEqual(row.Reject,marker.Filled)
        Assert.AreEqual(scene.X(0),scene.Primitives.Single(Function(p) p.Role="zero").X)
        Assert.AreEqual(row.Upper-row.Lower,2*family.Critical*row.StandardError,1.0E-12)
        Assert.IsNotNull(XDocument.Parse(scene.ToSvg()))
        AssertTextAlignment(scene)
        Dim copy=scene.Primitives : copy(0)=Nothing : Assert.IsNotNull(scene.Primitives(0))
        Capture("signed-" & difference.ToString(CultureInfo.InvariantCulture),scene)
    End Sub
    <DataTestMethod> <DataRow(1.0E-150)> <DataRow(1.0E150)>
    Public Sub ScaleExtremesRemainFiniteAndPreserveExactEndpoints(scale As Double)
        Dim family=SingleFamily(-1,scale,"Žltý 治疗"), scene=DunnettPlotScene.Build(family)
        Assert.IsTrue(scene.Available,scene.Diagnostic)
        Assert.IsTrue(scene.DomainMinimum<=family.Comparisons(0).Lower)
        Assert.IsTrue(scene.DomainMaximum>=family.Comparisons(0).Upper)
        AssertTextAlignment(scene)
        Capture("scale-" & If(scale<1,"small","large"),scene)
    End Sub
    <DataTestMethod> <DataRow("")> <DataRow("sk-SK")>
    Public Sub InvariantLabelsRepeatabilityResizeAndDocumentedLimits(culture As String)
        Dim saved=CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture=CultureInfo.GetCultureInfo(culture)
            Dim family=SingleFamily(1,label:=New String("Ž"c,120)), scene=DunnettPlotScene.Build(family)
            Assert.IsTrue(scene.Available,scene.Diagnostic)
            Assert.AreEqual(scene.ToSvg(),DunnettPlotScene.Build(family).ToSvg())
            AssertTextAlignment(scene)
            Dim larger=DunnettPlotScene.Build(family,scene.Width+200,scene.Height+100)
            Assert.IsTrue(larger.Available)
            Assert.IsTrue(larger.PlotWidth>scene.PlotWidth)
            Assert.IsFalse(DunnettPlotScene.Build(family,10,10).Available)
            Assert.IsFalse(DunnettPlotScene.Build(family,6001,6001).Available)
            Assert.IsFalse(DunnettPlotScene.Build(SingleFamily(1,label:=New String("x"c,241))).Available)
            Assert.IsFalse(DunnettPlotScene.Build(SingleFamily(1,label:="two" & vbLf & "lines")).Available)
            Dim longId=New String("c"c,241)
            Dim invalidControl=Dunnett.Analyze({New DunnettGroup("t","T",2,1,1),New DunnettGroup(longId,"C",2,0,1)},longId)
            Assert.IsFalse(DunnettPlotScene.Build(invalidControl).Available)
            Dim shortLabelLongId=New String("c"c,200)
            Dim validControl=Dunnett.Analyze({New DunnettGroup("t","T",2,1,1),New DunnettGroup(shortLabelLongId,"C",2,0,1)},shortLabelLongId)
            Assert.IsTrue(DunnettPlotScene.Build(validControl).Width>2500)
            Capture("culture-" & If(culture="","invariant",culture),larger)
        Finally
            CultureInfo.CurrentCulture=saved
        End Try
    End Sub
    <TestMethod>
    Public Sub CommonPreparationSharesOneTypedResultForReportsAndOptionalChart()
        Dim input=DunnettPreparationTests.Worked(), control=DunnettControlSelection.Choices(input)(1)
        Dim workflow=AnovaWorkflowPolicy.RunGrouped(input,New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,dunnett:=New DunnettOptions(control,True)))
        Assert.IsTrue(workflow.Success)
        Dim prepared=workflow.Dunnett, scene=prepared.Scene
        Assert.IsTrue(scene.Available,scene.Diagnostic)
        Assert.AreSame(prepared.Result,scene.Source)
        AssertTextAlignment(scene)
        Dim report=prepared.Tables(1).Artifact.Model
        For i=0 To prepared.Result.Comparisons.Length-1
            Dim row=prepared.Result.Comparisons(i), index=report.TitleRows+report.HeaderTopRows+i
            Assert.AreEqual(row.Lower,CDbl(report.Values(index,8)))
            Assert.AreEqual(scene.X(row.Lower),scene.Primitives.Single(Function(p) p.Id="interval:" & row.Group.Id).X)
        Next
        Capture("worked-unequal",scene)
    End Sub
    <TestMethod>
    Public Sub MaximumFamilyDuplicateLabelsCoincidentEstimatesAndUnequalWidths()
        Dim groups=Enumerable.Range(0,21).Select(Function(i) New DunnettGroup("g" & i.ToString(CultureInfo.InvariantCulture),If(i Mod 2=0,"same","治疗"),i+2,If(i=7,0,1),i+1.0)).ToArray()
        Dim family=Dunnett.Analyze(groups,"g7"), scene=DunnettPlotScene.Build(family)
        Assert.IsTrue(family.Available,family.Diagnostic)
        Assert.IsTrue(scene.Available,scene.Diagnostic)
        Assert.AreEqual(20,scene.Primitives.Count(Function(p) p.Role="marker"))
        CollectionAssert.AreEqual(groups.Where(Function(g) g.Id<>"g7").Select(Function(g) "label:" & g.Id).ToArray(),scene.Primitives.Where(Function(p) p.Role="treatment-label").Select(Function(p) p.Id).ToArray())
        Capture("maximum-20",scene)
    End Sub
    <TestMethod>
    Public Sub UnavailableGeometryPreservesAvailableInferenceAndEmptyFamilyIsNotDrawn()
        Dim family=SingleFamily(1.7E158,1.0E150)
        Assert.IsTrue(family.Available,family.Diagnostic)
        Dim scene=DunnettPlotScene.Build(family)
        Assert.IsFalse(scene.Available)
        Assert.IsTrue(family.Available)
        Assert.IsFalse(DunnettPlotScene.Build(Nothing).Available)
        Capture("unrepresentable-axis",scene)
    End Sub
    <TestMethod>
    Public Sub ExactZeroTouchRetainsStrictNonRejectionAndDiagnostic()
        Dim preliminary=SingleFamily(1), family=SingleFamily(preliminary.Critical), scene=DunnettPlotScene.Build(family)
        Assert.IsTrue(scene.Available,scene.Diagnostic)
        Assert.IsFalse(family.Comparisons(0).Reject)
        Assert.IsTrue(family.Comparisons(0).BoundaryUnresolved)
        Assert.AreEqual(0.0,family.Comparisons(0).Lower)
        Assert.AreEqual(scene.X(0),scene.Primitives.Single(Function(p) p.Role="interval").X)
        Capture("zero-touch",scene)
    End Sub
End Class
