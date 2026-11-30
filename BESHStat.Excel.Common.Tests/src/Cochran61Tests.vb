Option Strict On
Imports System
Imports System.Linq
Imports System.IO
Imports System.Globalization
Imports System.Xml.Linq
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class Cochran61Tests
    Public Shared Function Gear() As Double()()
        Dim lines=File.ReadAllLines(Path.Combine(AppContext.BaseDirectory,"TestData","Cochran60","gear-wide.csv")).Skip(1).Select(Function(s) s.Split(","c).Select(Function(x) Double.Parse(x,CultureInfo.InvariantCulture)).ToArray()).ToArray()
        Return Enumerable.Range(0,10).Select(Function(g) lines.Select(Function(r) r(g)).ToArray()).ToArray()
    End Function
    Public Shared Function Input(Optional groups As Double()()=Nothing) As AssumptionReportInput
        groups=If(groups,Gear())
        Return New AssumptionReportInput(groups,Enumerable.Range(1,groups.Length).Select(Function(i) "Batch " & i).ToArray())
    End Function
    Public Shared Sub Capture(name As String,spec As CochranVarianceSpec61)
        Dim folder=Environment.GetEnvironmentVariable("BESH_5961_CAPTURE")
        If String.IsNullOrEmpty(folder) Then Return
        Directory.CreateDirectory(folder)
        name=If(Environment.Version.Major>=10,"net10-","net48-") & name
        File.WriteAllText(Path.Combine(folder,name & ".svg"),spec.ToSvg())
        Dim xml=New XElement("variance-spec",New XAttribute("overall",spec.Source.OverallVariance),New XAttribute("threshold",spec.Source.CriticalVariance),New XAttribute("alpha",spec.Source.Alpha),New XAttribute("max",spec.Scale.Max),New XAttribute("width",spec.Width),New XAttribute("height",spec.Height))
        For i=0 To spec.Source.GroupCount-1
            Dim row=spec.Source.Groups(i)
            xml.Add(New XElement("point",New XAttribute("id",row.Id),New XAttribute("variance",row.Variance),New XAttribute("label",spec.Labels(i)),New XAttribute("maximum",row.IsObservedMaximum),New XAttribute("flagged",row.IsFlagged)))
        Next
        xml.Save(Path.Combine(folder,name & "-scene.xml"))
    End Sub
    <DataTestMethod> <DataRow(.05,True)> <DataRow(.01,False)>
    Public Sub ExactReportPointAndTwoLineRolesFromOneGearResult(alpha As Double,reject As Boolean)
        Dim report=AssumptionReportPolicy.Build(Input(),New AssumptionReportOptions(AssumptionReportKind.Homogeneity,New CochranCOptions61(True),alpha:=CDec(alpha))),prepared=report.CochranC
        Assert.IsTrue(report.Success)
        Assert.AreEqual(2,report.Tables.Count) : Assert.AreSame(prepared.Result,prepared.Plot.Source)
        Assert.AreEqual(reject,prepared.Result.Reject) : Assert.IsTrue(prepared.Plot.Available)
        Assert.AreEqual(prepared.Result.Groups(5).Variance,CDbl(report.Tables(1).ToArtifact(1).Model.Values(6,3)))
        Assert.AreEqual(reject,CBool(report.Tables(1).ToArtifact(1).Model.Values(6,6)))
        Dim svg=XDocument.Parse(prepared.Plot.ToSvg()),ns=XNamespace.Get("http://www.w3.org/2000/svg")
        Dim points=svg.Descendants(ns+"circle").ToArray(),lines=svg.Descendants(ns+"line").ToArray()
        Assert.AreEqual(10,points.Length) : Assert.AreEqual(2,lines.Length)
        For i=0 To 9
            Assert.AreEqual(prepared.Result.Groups(i).Variance,CDbl(points(i).Attribute("data-variance")))
            Assert.AreEqual(prepared.Result.Groups(i).Id,CStr(points(i).Attribute("data-id")))
            Assert.IsTrue(CDbl(points(i).Attribute("cy"))>=80)
        Next
        Assert.AreEqual("overall",CStr(lines(0).Attribute("data-role"))) : Assert.AreEqual("critical",CStr(lines(1).Attribute("data-role")))
        Assert.AreEqual(prepared.Result.OverallVariance,CDbl(lines(0).Attribute("data-value")))
        Assert.AreEqual(prepared.Result.CriticalVariance,CDbl(lines(1).Attribute("data-value")))
        Assert.AreNotEqual(CDbl(lines(0).Attribute("y1")),CDbl(lines(1).Attribute("y1")))
        Assert.IsTrue(prepared.Plot.Scale.Max>=Math.Max(prepared.Result.OverallVariance,prepared.Result.CriticalVariance))
        Assert.IsTrue(prepared.Plot.Labels.All(Function(s) s.Replace(vbLf,"").Contains("admitted:")))
        Capture("gear61-" & alpha.ToString(CultureInfo.InvariantCulture),prepared.Plot)
        Dim folder=Environment.GetEnvironmentVariable("BESH_5961_CAPTURE")
        If Not String.IsNullOrEmpty(folder) Then
            Dim xml As New XElement("report",New XAttribute("source",prepared.Result.SourceIdentity),New XAttribute("alpha",alpha))
            For t=0 To report.Tables.Count-1
                Dim model=report.Tables(t).ToArtifact(t).Model,table As New XElement("table",New XAttribute("index",t),New XAttribute("rows",model.RowCount),New XAttribute("columns",model.ColumnCount))
                For r=0 To model.RowCount-1 : For c=0 To model.ColumnCount-1
                    Dim value=model.Values(r,c),text=If(TypeOf value Is Double,CDbl(If(value,0.0)).ToString("R",CultureInfo.InvariantCulture),Convert.ToString(value,CultureInfo.InvariantCulture))
                    table.Add(New XElement("cell",New XAttribute("row",r),New XAttribute("column",c),New XAttribute("type",If(value Is Nothing,"null",value.GetType().FullName)),text))
                Next : Next
                For Each cell In model.PvalueCells
                    table.Add(New XElement("p-format",New XAttribute("body-row",cell.BodyRow),New XAttribute("body-column",cell.BodyColumn)))
                Next
                xml.Add(table)
            Next
            xml.Save(Path.Combine(folder,If(Environment.Version.Major>=10,"net10-","net48-") & "gear-report-" & alpha.ToString(CultureInfo.InvariantCulture) & ".xml"))
        End If
    End Sub
    <TestMethod>
    Public Sub OffContractLegacyMaskAndUnavailableDoNotEraseOtherTests()
        Assert.AreEqual(15,CInt(HomogeneityMethods.All))
        Assert.IsTrue(GetType(AssumptionReportOptions).GetConstructors().Any(Function(c) c.GetParameters().Length=8))
        For Each count In {11,12,13}
            Assert.IsTrue(GetType(AnovaGroupedWorkflowOptions).GetConstructors().Any(Function(c) c.GetParameters().Length=count))
        Next
        Dim input=Cochran61Tests.Input({New Double(){1,2,3,4},New Double(){2,4,6,8,9}})
        Dim legacy=AssumptionReportPolicy.Build(input,New AssumptionReportOptions(AssumptionReportKind.Homogeneity,homogeneity:=HomogeneityMethods.All))
        Dim added=AssumptionReportPolicy.Build(input,New AssumptionReportOptions(AssumptionReportKind.Homogeneity,New CochranCOptions61(True),homogeneity:=HomogeneityMethods.All))
        Assert.IsTrue(added.Success) : Assert.AreEqual(2,added.Tables.Count)
        Assert.IsFalse(added.CochranC.Result.Available) : Assert.IsFalse(added.CochranC.Plot.Available)
        Compare(legacy.Tables(0).ToArtifact(0).Model,added.Tables(0).ToArtifact(0).Model)
        Assert.IsNull(legacy.CochranC)
        Dim forbidden=AnovaWorkflowPolicy.RunGrouped(input,New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.KruskalWallis,Nothing,Nothing,New CochranCOptions61))
        Assert.IsFalse(forbidden.Success)
    End Sub
    Public Shared Sub Compare(a As ResultTableOutputModel,b As ResultTableOutputModel)
        Assert.AreEqual(a.RowCount,b.RowCount) : Assert.AreEqual(a.ColumnCount,b.ColumnCount)
        For r=0 To a.RowCount-1 : For c=0 To a.ColumnCount-1
                Assert.AreEqual(a.Values(r,c),b.Values(r,c),$"cell {r},{c}")
                If a.Values(r,c) IsNot Nothing Then Assert.AreEqual(a.Values(r,c).GetType(),b.Values(r,c).GetType())
        Next : Next
    End Sub
    <TestMethod>
    Public Sub OneActualCompactAnovaDunnettHsuCochranFamilyUsesSameAdmission()
        Dim input=Cochran61Tests.Input({New Double(){1,2,3},New Double(){2,4,6}}),control=DunnettControlSelection54.Choices(input).Last()
        Dim old=AnovaWorkflowPolicy.RunGrouped(input,New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,tukey:=True))
        Dim options As New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,New DunnettOptions54(control,True),New HsuMcbOptions57(BestDirection.LowestMean,True),New CochranCOptions61(True),tukey:=True)
        Dim computations=0
        Dim prepare As Func(Of AssumptionReportInput,CochranCOptions61,Double,System.Threading.CancellationToken,CochranCPrepared61)=Function(data,request,alpha,token)
            computations+=1 : Return CochranCPrepared61.Prepare(data,request,alpha,token)
        End Function
        Dim entry=GetType(AnovaWorkflowPolicy).GetMethod("RunGroupedWithCochran61",Reflection.BindingFlags.NonPublic Or Reflection.BindingFlags.Static)
        Dim actual=DirectCast(entry.Invoke(Nothing,{input,options,Nothing,prepare}),AnovaGroupedWorkflowResult)
        Assert.AreEqual(1,computations)
        Assert.IsTrue(actual.Success,actual.Validation.ToString())
        Assert.IsTrue(actual.Dunnett.Result.Available AndAlso actual.HsuMcb.Result.Available AndAlso actual.CochranC.Result.Available)
        Assert.AreSame(actual.CochranC.Result,actual.CochranC.Plot.Source)
        Assert.AreEqual(4.0,actual.Dunnett.Result.DegreesOfFreedom)
        Assert.AreEqual(2,actual.CochranC.Result.GroupDegreesOfFreedom)
        Assert.AreEqual(actual.Dunnett.Result.MeanSquareError,actual.CochranC.Result.PooledVariance,1E-14)
        Assert.AreEqual(old.ComparisonPlots(0).Estimates(0),actual.ComparisonPlots(0).Estimates(0))
        Assert.AreEqual(old.LegacyAnalysis.Document.Tables.Count,actual.LegacyAnalysis.Document.Tables.Count)
    End Sub
    <TestMethod>
    Public Sub LocationShiftSeparatesDescriptiveLineAndChartOnlyLimits()
        Dim groups={New Double(){-1,0,1},New Double(){-2,0,2},New Double(){-3,0,3}},before=CochranCPreparation60.Prepare(Input(groups),.05)
        Dim moved=groups.Select(Function(g,i) g.Select(Function(v) v+100*i).ToArray()).ToArray(),after=CochranCPreparation60.Prepare(Input(moved),.05)
        Assert.AreEqual(before.Statistic,after.Statistic) : Assert.AreEqual(before.CriticalVariance,after.CriticalVariance)
        Assert.IsTrue(after.OverallVariance>before.OverallVariance*100)
        Assert.IsTrue(CochranVarianceSpec61.Build(after).Scale.Max>=after.OverallVariance)
        Dim extreme={New Double(){-1E155-1E150,-1E155,-1E155+1E150},New Double(){1E155-1E150,1E155,1E155+1E150}}
        Dim result=CochranCPreparation60.Prepare(Input(extreme),.05)
        Assert.IsTrue(result.Available,result.Diagnostic) : Assert.IsFalse(CochranVarianceSpec61.Build(result).Available)
        Dim labels=New String(){New String("x"c,241),"short"}
        Dim bad=CochranC60.Analyze(groups.Take(2).ToArray(),{"a","b"},labels)
        Assert.IsTrue(bad.Available) : Assert.IsFalse(CochranVarianceSpec61.Build(bad).Available)
    End Sub
    <DataTestMethod> <DataRow(2,1E-150)> <DataRow(10,1.0)> <DataRow(200,1E150)>
    Public Sub ZeroPointsTiesLargeSmallUnicodeMaximumDimensionsAndCopies(k As Integer,scale As Double)
        Dim groups=Enumerable.Range(0,k).Select(Function(i) If(i=0,New Double(){0,0,0},New Double(){-scale,0,scale})).ToArray(),labels=Enumerable.Range(0,k).Select(Function(i) If(i Mod 2=0,"",New String("Å"c,120) & Char.ConvertFromUtf32(&H1F600))).ToArray()
        Dim result=CochranC60.Analyze(groups,Enumerable.Range(0,k).Select(Function(i) "g" & i).ToArray(),labels),spec=CochranVarianceSpec61.Build(result)
        Assert.IsTrue(spec.Available,spec.Diagnostic)
        Assert.IsTrue(spec.Width<=6000 AndAlso spec.Height<=6000)
        Assert.AreEqual(k,spec.Labels.Count) : Assert.AreEqual(0.0,result.Groups(0).Variance)
        Assert.AreEqual(k-1,result.MaximumIds.Count)
        Assert.ThrowsException(Of NotSupportedException)(Sub() DirectCast(spec.Labels,Collections.Generic.IList(Of String)).Clear())
        Assert.AreEqual(spec.ToSvg(),spec.ToSvg())
        Capture("stress-" & k,spec)
    End Sub
    <TestMethod>
    Public Sub CoincidentReferencesRetainTwoRolesAtTheIdenticalCoordinate()
        Dim result=CochranCPreparation60.Prepare(Input(),.05)
        'Frozen display replay: same stored inference, descriptive line placed at
        'the threshold to exercise exact coincident-line geometry, no new inference.
        Dim replay=DirectCast(Activator.CreateInstance(GetType(CochranCResult60),Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic,Nothing,
            New Object(){result.Alpha,result.Diagnostic,result.Groups.ToArray(),result.Statistic,result.Critical,result.ProbabilityBound,result.SumVariance,result.CriticalVariance,result.StatisticComplement,False,result.SourceIdentity,result.CriticalVariance,result.PooledVariance},CultureInfo.InvariantCulture),CochranCResult60)
        Dim spec=CochranVarianceSpec61.Build(replay),svg=XDocument.Parse(spec.ToSvg()),ns=XNamespace.Get("http://www.w3.org/2000/svg"),lines=svg.Descendants(ns+"line").ToArray()
        Assert.AreEqual(2,lines.Length) : Assert.AreNotEqual(CStr(lines(0).Attribute("data-role")),CStr(lines(1).Attribute("data-role")))
        Assert.AreEqual(CStr(lines(0).Attribute("y1")),CStr(lines(1).Attribute("y1")))
        Assert.AreEqual(replay.OverallVariance,replay.CriticalVariance)
        Capture("coincident",spec)
    End Sub
    <TestMethod>
    Public Sub ProgrammaticPlotDefaultRemainsOffWithIdenticalInference()
        Dim input=Cochran61Tests.Input(),off=AssumptionReportPolicy.Build(input,New AssumptionReportOptions(AssumptionReportKind.Homogeneity,New CochranCOptions61())),onResult=AssumptionReportPolicy.Build(input,New AssumptionReportOptions(AssumptionReportKind.Homogeneity,New CochranCOptions61(True)))
        Assert.IsNull(off.CochranC.Plot) : Assert.IsNotNull(onResult.CochranC.Plot)
        Assert.AreEqual(off.CochranC.Result.Statistic,onResult.CochranC.Result.Statistic)
        Assert.AreEqual(off.CochranC.Result.ProbabilityBound,onResult.CochranC.Result.ProbabilityBound)
        Compare(off.Tables(1).ToArtifact(1).Model,onResult.Tables(1).ToArtifact(1).Model)
    End Sub
    <TestMethod>
    Public Sub CorrectionExactlyOneCochranPreparationPerSelectedEligibleInvocation()
        Dim raw={New Double(){1,2,3},New Double(){2,3,4},New Double(){3,4,5}},admittedInput=Cochran61Tests.Input(raw)
        For Each unavailable In {False,True}
            Dim admitted=If(unavailable,Cochran61Tests.Input({raw(0),New Double(){2,3,4,5},raw(2)}),admittedInput)
            For Each selected In {False,True}
                Dim calls=0
                Dim prepare As Func(Of AssumptionReportInput,CochranCOptions61,Double,System.Threading.CancellationToken,CochranCPrepared61)=Function(data,optionValue,alpha,cancellation)
                    calls+=1
                    Return CochranCPrepared61.Prepare(data,optionValue,alpha,cancellation)
                End Function
                Dim method=GetType(AnovaWorkflowPolicy).GetMethod("RunGroupedWithCochran61",Reflection.BindingFlags.NonPublic Or Reflection.BindingFlags.Static)
                Dim options=New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,Nothing,Nothing,If(selected,New CochranCOptions61(True),Nothing),tukey:=True)
                Dim result=DirectCast(method.Invoke(Nothing,{admitted,options,Nothing,prepare}),AnovaGroupedWorkflowResult)
                Assert.IsTrue(result.Success)
                Assert.AreEqual(If(selected,1,0),calls)
                If selected Then Assert.AreEqual(Not unavailable,result.CochranC.Result.Available)
                calls=0
                Dim standalone=GetType(AssumptionReportPolicy).GetMethod("BuildWithCochran61",Reflection.BindingFlags.NonPublic Or Reflection.BindingFlags.Static)
                Dim report=DirectCast(standalone.Invoke(Nothing,{admitted,New AssumptionReportOptions(AssumptionReportKind.Homogeneity,If(selected,New CochranCOptions61(True),Nothing)),Nothing,prepare}),AssumptionReportResult)
                Assert.IsTrue(report.Success) : Assert.AreEqual(If(selected,1,0),calls)
                calls=0
                Dim forbidden=New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.KruskalWallis,Nothing,Nothing,New CochranCOptions61(True))
                Dim invalid=DirectCast(method.Invoke(Nothing,{admitted,forbidden,Nothing,prepare}),AnovaGroupedWorkflowResult)
                Assert.IsFalse(invalid.Success) : Assert.AreEqual(0,calls)
            Next
        Next
        'Public ABI delegates to the exact per-invocation implementation above.
        For Each item In {Tuple.Create(GetType(AnovaWorkflowPolicy),"RunGrouped","RunGroupedWithCochran61"),Tuple.Create(GetType(AssumptionReportPolicy),"Build","BuildWithCochran61")}
            Dim method=item.Item1.GetMethod(item.Item2),bytes=method.GetMethodBody().GetILAsByteArray(),found=False
            For i=0 To bytes.Length-5
                If bytes(i)<>&H28 Then Continue For
                Try : If method.Module.ResolveMethod(BitConverter.ToInt32(bytes,i+1)).Name=item.Item3 Then found=True
                Catch ex As ArgumentException
                End Try
            Next
            Assert.IsTrue(found)
        Next
    End Sub
End Class
