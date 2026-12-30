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
Public Class HsuMcbPreparationTests
    Private Shared Function Rehydrate(Of T)(ParamArray args As Object()) As T
        Return DirectCast(Activator.CreateInstance(GetType(T), Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic, Nothing, args, CultureInfo.InvariantCulture), T)
    End Function
    'Frozen actual Core execution facts; no calibration or bounds calculator in presentation tests.
    Public Shared Function Replay(key As String, direction As BestDirection, alpha As Double, Optional labels As String()=Nothing) As HsuMcbResult
        Dim path=IO.Path.Combine(AppContext.BaseDirectory,"TestData","HsuMcb58","retained-results.xml")
        Dim x=XDocument.Load(path).Root.Elements("mcb").Single(Function(v) CStr(v.Attribute("key"))=If(key.StartsWith("domain-",StringComparison.Ordinal),key,key & "-" & CInt(direction) & "-" & alpha.ToString(CultureInfo.InvariantCulture)))
        Dim groups=x.Elements("group").Select(Function(g,i) New DunnettGroup(CStr(g.Attribute("id")),If(labels Is Nothing,CStr(g.Attribute("label")),labels(i)),CInt(g.Attribute("n")),CDbl(g.Attribute("mean")),CDbl(g.Attribute("sse")))).ToArray()
        Dim cals=x.Elements("calibration").Select(Function(c) Rehydrate(Of HsuMcbCalibration)(CStr(c.Attribute("id")),CDbl(c.Attribute("lower")),CDbl(c.Attribute("upper")),Rehydrate(Of HsuMcbProbability)(CDbl(c.Attribute("tail")),CDbl(c.Attribute("error")),True,"",CInt(c.Attribute("work"))),CInt(c.Attribute("work")),CBool(c.Attribute("reused")))).ToArray()
        Dim rows=x.Elements("row").Select(Function(c)
                                               Dim id=CStr(c.Attribute("id")), retained=CBool(c.Attribute("retained"))
                                               'The max-family replay predates the audit-only zero-driver
                                               'enrichment. Its missing driver field is recovered from the
                                               'stored closed endpoint and retained IDs, never recalibrated.
                                               Dim feasible=x.Elements("row").Where(Function(v) CBool(v.Attribute("retained"))).Select(Function(v) CStr(v.Attribute("id"))).ToArray()
                                               Dim upper=If(c.Attribute("upperDrivers") Is Nothing,If(CDbl(c.Attribute("upper"))=0,feasible,New String(){id}),Ids(CStr(c.Attribute("upperDrivers"))))
                                               Return Rehydrate(Of HsuMcbComparison)(groups.Single(Function(g) g.Id=id),CDbl(c.Attribute("referenceMean")),Ids(CStr(c.Attribute("references"))),CDbl(c.Attribute("estimate")),CDbl(c.Attribute("lower")),CDbl(c.Attribute("upper")),retained,CBool(c.Attribute("boundary")),CDbl(c.Attribute("margin")),Ids(CStr(c.Attribute("lowerDrivers"))),Ids(CStr(c.Attribute("marginDrivers"))),upper,CInt(direction)*CDbl(c.Attribute("estimate"))>=0)
                                           End Function).ToArray()
        Return Rehydrate(Of HsuMcbResult)(groups,direction,alpha,CDbl(x.Attribute("df")),CDbl(x.Attribute("mse")),CDbl(x.Attribute("sse")),cals,rows,"",CInt(x.Attribute("work")),CDbl(x.Attribute("milliseconds")))
    End Function
    Private Shared Function Ids(value As String) As String()
        Return If(value="",New String(){},value.Split(","c))
    End Function
    <DataTestMethod> <DataRow(True,.05)> <DataRow(False,.05)> <DataRow(True,.01)> <DataRow(False,.01)>
    Public Sub ActualGroupedWorkflowKeepsLegacyTablesAndSharesPooledError(highest As Boolean, alpha As Double)
        Dim input As New AssumptionReportInput({New Double(){1,2,3},New Double(){4,5,6}}, {"duplicate","duplicate"})
        Dim direction=If(highest,BestDirection.HighestMean,BestDirection.LowestMean)
        Dim off=AnovaWorkflowPolicy.RunGrouped(input,New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,alpha:=alpha,tukey:=True))
        Dim choice=DunnettControlSelection.Choices(input)(1)
        Dim options As New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,New DunnettOptions(choice),New HsuMcbOptions(direction),alpha:=alpha,tukey:=True)
        Dim result=AnovaWorkflowPolicy.RunGrouped(input,options)
        Assert.IsTrue(result.Success,String.Join(";",result.Validation.Issues.Select(Function(v) v.Message)))
        Assert.AreSame(input,result.Input)
        Assert.IsNotNull(result.Dunnett) : Assert.IsNotNull(result.HsuMcb)
        Assert.AreEqual(4.0,result.HsuMcb.Result.DegreesOfFreedom)
        Assert.AreEqual(1.0,result.HsuMcb.Result.MeanSquareError)
        Assert.AreEqual(result.Dunnett.Result.MeanSquareError,result.HsuMcb.Result.MeanSquareError)
        Assert.AreEqual(2,result.HsuMcb.Result.Comparisons.Count)
        CollectionAssert.AreEqual(New String(){"admitted:0","admitted:1"},result.HsuMcb.Result.Groups.Select(Function(g) g.Id).ToArray())
        For i=0 To off.LegacyAnalysis.Tables.Count-1
            CollectionAssert.AreEqual(off.LegacyAnalysis.Tables(i).Values,result.LegacyAnalysis.Tables(i).Values)
        Next
        CollectionAssert.AreEqual(off.ComparisonPlots(0).Estimates,result.ComparisonPlots(0).Estimates)
        Assert.IsFalse(options.HsuMcb.SimultaneousBoundPlot)
        Assert.AreEqual(3,result.HsuMcb.Tables.Count)
        Assert.IsNull(off.HsuMcb) : Assert.IsNull(off.Dunnett)
    End Sub
    <DataTestMethod> <DataRow(True,.05)> <DataRow(False,.05)> <DataRow(True,.01)> <DataRow(False,.01)>
    Public Sub FrozenRowsKeepNumericTypesIdentitiesDirectionAndConstrainedInterpretation(highest As Boolean,alpha As Double)
        Dim direction=If(highest,BestDirection.HighestMean,BestDirection.LowestMean),result=Replay("unequal",direction,alpha)
        Dim prepared=Rehydrate(Of HsuMcbPrepared)(result),model=prepared.Tables(1).Artifact.Model,values=model.Values
        Assert.AreSame(result,prepared.Result)
        Assert.AreEqual(0,model.PvalueColumns.Count)
        Dim offset=model.TitleRows+model.HeaderTopRows
        For i=0 To result.Comparisons.Count-1
            Dim row=result.Comparisons(i)
            Assert.AreEqual(row.Estimate,CDbl(values(offset+i,5)))
            Assert.AreEqual(row.Lower,CDbl(values(offset+i,6)))
            Assert.AreEqual(row.Upper,CDbl(values(offset+i,7)))
            Assert.IsInstanceOfType(values(offset+i,5),GetType(Double))
            Assert.IsTrue(CStr(values(offset+i,0)).Contains(row.Group.Id))
            Assert.AreEqual(HsuMcbPrepared.CandidateText(result,row),values(offset+i,8))
            Assert.IsTrue(row.Lower<=0 AndAlso row.Upper>=0)
        Next
        Assert.IsTrue(values.Cast(Of Object)().OfType(Of String)().Any(Function(t) t.Contains("weak directional")))
        Dim path=Environment.GetEnvironmentVariable("BESH_MCB_REPORTS")
        If Not String.IsNullOrEmpty(path) Then
            IO.Directory.CreateDirectory(path)
            Dim x As New XElement("report",New XAttribute("direction",CInt(direction)),New XAttribute("alpha",alpha))
            For Each table In prepared.Tables
                Dim cells=table.Artifact.Model.Values,t As New XElement("table")
                For r=0 To cells.GetLength(0)-1
                    For c=0 To cells.GetLength(1)-1
                        Dim value=cells(r,c)
                        t.Add(New XElement("cell",New XAttribute("r",r),New XAttribute("c",c),New XAttribute("type",If(value Is Nothing,"Nothing",value.GetType().FullName)),Convert.ToString(value,CultureInfo.InvariantCulture)))
                    Next
                Next
                x.Add(t)
            Next
            Dim document As New XDocument(x)
            document.Save(IO.Path.Combine(path,"report-" & CInt(direction) & "-" & alpha.ToString(CultureInfo.InvariantCulture) & ".xml"))
        End If
    End Sub
    <TestMethod>
    Public Sub GroupedOptionConstructorsPreserveAuthorizedSignaturesDefaultsAndFailureBoundaries()
        ' The Cochran overload was added in the accepted shared-report change;
        ' all three previous constructors and their optional metadata survive.
        Dim suffixTypes As Type() = {GetType(Double), GetType(Boolean), GetType(Boolean), GetType(Boolean), GetType(Boolean), GetType(Boolean), GetType(Boolean), GetType(HomogeneityMethods), GetType(Boolean), GetType(Boolean)}
        Dim suffixNames As String() = {"alpha", "welch", "lsd", "bonferroni", "tukey", "gamesHowell", "dunn", "homogeneity", "descriptive", "boxSummary"}
        Dim suffixDefaults As Object() = {0.05R, False, False, False, False, False, True, HomogeneityMethods.None, False, False}
        Dim constructors = GetType(AnovaGroupedWorkflowOptions).GetConstructors()
        Assert.AreEqual(4, constructors.Length)
        For addedRoles As Integer = 0 To 3
            Dim leadingTypes As New Collections.Generic.List(Of Type) From {GetType(SpreadsheetAnalysisKind)}
            Dim leadingNames As New Collections.Generic.List(Of String) From {"kind"}
            If addedRoles >= 1 Then leadingTypes.Add(GetType(DunnettOptions)) : leadingNames.Add("dunnett")
            If addedRoles >= 2 Then leadingTypes.Add(GetType(HsuMcbOptions)) : leadingNames.Add("hsuMcb")
            If addedRoles >= 3 Then leadingTypes.Add(GetType(CochranCOptions)) : leadingNames.Add("cochranC")
            Dim constructor = GetType(AnovaGroupedWorkflowOptions).GetConstructor(leadingTypes.Concat(suffixTypes).ToArray())
            Assert.IsNotNull(constructor, "Every independently specified public signature must remain available.")
            Assert.IsTrue(constructor.IsPublic)
            Dim parameters = constructor.GetParameters()
            CollectionAssert.AreEqual(leadingNames.Concat(suffixNames).ToArray(), parameters.Select(Function(value) value.Name).ToArray())
            For index As Integer = 0 To leadingTypes.Count - 1
                Assert.IsFalse(parameters(index).IsOptional)
                Assert.IsFalse(parameters(index).HasDefaultValue)
            Next
            For index As Integer = 0 To suffixTypes.Length - 1
                Dim parameter = parameters(leadingTypes.Count + index)
                Assert.IsTrue(parameter.IsOptional)
                Assert.IsTrue(parameter.HasDefaultValue)
                If suffixTypes(index).IsEnum Then
                    Assert.AreEqual(CInt(HomogeneityMethods.None), Convert.ToInt32(parameter.DefaultValue, CultureInfo.InvariantCulture))
                Else
                    Assert.AreEqual(suffixDefaults(index), parameter.DefaultValue)
                End If
            Next
        Next
        Dim defaultOptions As AnovaGroupedWorkflowOptions() = {
            New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova),
            New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, DirectCast(Nothing, DunnettOptions)),
            New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, Nothing, DirectCast(Nothing, HsuMcbOptions)),
            New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, Nothing, Nothing, DirectCast(Nothing, CochranCOptions))}
        For Each optionValue In defaultOptions
            Assert.AreEqual(SpreadsheetAnalysisKind.OneWayAnova, optionValue.Kind)
            Assert.AreEqual(0.05R, optionValue.Alpha)
            Assert.IsFalse(optionValue.Welch OrElse optionValue.Lsd OrElse optionValue.Bonferroni OrElse optionValue.Tukey OrElse optionValue.GamesHowell OrElse optionValue.Descriptive OrElse optionValue.BoxSummary)
            Assert.IsTrue(optionValue.Dunn)
            Assert.AreEqual(HomogeneityMethods.None, optionValue.Homogeneity)
            Assert.IsNull(optionValue.Dunnett) : Assert.IsNull(optionValue.HsuMcb) : Assert.IsNull(optionValue.CochranC)
        Next
        Dim cochran As New CochranCOptions()
        Assert.AreSame(cochran, New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, Nothing, Nothing, cochran).CochranC)
        Dim input As New AssumptionReportInput({New Double(){1,1,1},New Double(){2,2,2}}, {"",""})
        Dim options As New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,Nothing,New HsuMcbOptions(BestDirection.HighestMean))
        Dim zero=AnovaWorkflowPolicy.RunGrouped(input,options)
        Assert.IsTrue(zero.Success) : Assert.IsFalse(zero.HsuMcb.Result.Available)
        Assert.AreEqual(1,zero.HsuMcb.Tables.Count) : Assert.IsNotNull(zero.LegacyAnalysis)
        Dim bad=AnovaWorkflowPolicy.RunGrouped(input,New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,Nothing,New HsuMcbOptions(CType(0,BestDirection))))
        Assert.IsFalse(bad.Success) : Assert.IsNull(bad.LegacyAnalysis)
        Assert.IsFalse(AnovaWorkflowPolicy.RunGrouped(input,New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.KruskalWallis,Nothing,options.HsuMcb)).Success)
        Dim cancelled=AnovaWorkflowPolicy.RunGrouped(input,options,New Threading.CancellationToken(True))
        Assert.ThrowsException(Of OperationCanceledException)(Sub() cancelled.ThrowIfFailed())
    End Sub
    <DataTestMethod>
    <DataRow(-1, False)> <DataRow(0, False)> <DataRow(1, False)>
    <DataRow(-1, True)> <DataRow(0, True)> <DataRow(1, True)>
    Public Sub Binary64BestOtherIdentitiesAndEstimatesReachReportAndPlot(adjacent As Integer, permuted As Boolean)
        Dim middle = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(0.5) + adjacent)
        Dim groups = {New Double() {0, 0.1, 1.5}, New Double() {0.1, middle, 1}, New Double() {0, 0.1, 0.2}}
        Dim names = {"A", "B", "C"}
        Dim order = If(permuted, New Integer() {2, 1, 0}, New Integer() {0, 1, 2})
        Dim input As New AssumptionReportInput(order.Select(Function(i) groups(i)).ToArray(), order.Select(Function(i) names(i)).ToArray())
        Dim workflow = AnovaWorkflowPolicy.RunGrouped(input, New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,
            dunnett:=Nothing, hsuMcb:=New HsuMcbOptions(BestDirection.HighestMean, True)))
        Assert.IsTrue(workflow.Success)
        Dim prepared = workflow.HsuMcb
        Assert.IsTrue(prepared.Result.Available, prepared.Result.Diagnostic)
        Assert.IsTrue(prepared.BoundSpec.Available, prepared.BoundSpec.Diagnostic)
        Dim table = prepared.Tables(1).Artifact.Model
        Dim plot = workflow.Supplements.PlotArtifacts.Single(Function(p) p.Id = "plot-hsu").Data.ComparisonData
        Dim bestOfC = If(adjacent = 0, New Integer() {0, 1}, New Integer() {If(adjacent < 0, 0, 1)})
        Dim gap = If(adjacent < 0, -1.0 / 54043195528445952.0, If(adjacent > 0, 1.0 / 27021597764222976.0, 0.0))
        For rowIndex = 0 To order.Length - 1
            Dim groupIndex = order(rowIndex)
            Dim result = prepared.Result.Comparisons(rowIndex)
            Dim sourceRow = table.TitleRows + table.HeaderTopRows + rowIndex
            Dim expectedReferences = If(groupIndex = 2, order.Where(Function(i) bestOfC.Contains(i)).ToArray(), New Integer() {1 - groupIndex})
            Dim expectedIds = expectedReferences.Select(Function(i) "admitted:" & Array.IndexOf(order, i)).ToArray()
            Dim expectedLabels = expectedReferences.Select(Function(i, j) names(i) & " [" & expectedIds(j) & "]").ToArray()
            Dim observed = If(groupIndex = 0, adjacent <= 0, groupIndex = 1 AndAlso adjacent >= 0)
            Assert.AreEqual("admitted:" & rowIndex, result.Group.Id)
            CollectionAssert.AreEqual(expectedIds, result.BestOtherIds.ToArray())
            Assert.AreEqual(String.Join("; ", expectedLabels), CStr(table.Values(sourceRow, 3)))
            Assert.AreEqual(observed, CBool(table.Values(sourceRow, 9)))
            Assert.AreEqual(observed, result.ObservedBest)
            Assert.IsTrue(result.Retained)
            Assert.AreEqual("Retained candidate", CStr(table.Values(sourceRow, 8)))
            Assert.IsInstanceOfType(table.Values(sourceRow, 5), GetType(Double))
            If groupIndex = 2 Then
                Assert.AreEqual(-13.0 / 30.0, result.Estimate, 1.0E-15)
            Else
                Assert.AreEqual(If(groupIndex = 0, -gap, gap), result.Estimate)
            End If
            Assert.AreEqual(result.Estimate, CDbl(table.Values(sourceRow, 5)))
            Assert.AreEqual(result.Lower, CDbl(table.Values(sourceRow, 6)))
            Assert.AreEqual(result.Upper, CDbl(table.Values(sourceRow, 7)))
            Assert.IsTrue(result.Lower <= Math.Min(0, result.Estimate) AndAlso result.Upper >= Math.Max(0, result.Estimate))
            Assert.AreEqual(result.Estimate, plot.Estimates(rowIndex))
            Assert.AreEqual(result.Lower, plot.LowerLimits(rowIndex))
            Assert.AreEqual(result.Upper, plot.UpperLimits(rowIndex))
        Next
    End Sub
End Class
