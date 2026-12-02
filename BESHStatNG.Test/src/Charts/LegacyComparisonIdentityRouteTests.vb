Option Explicit On
Option Strict On
Imports System
Imports System.Reflection
Imports System.Linq
Imports System.Globalization
Imports System.Xml.Linq
Imports BESHStatNG
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class LegacyComparisonIdentityRouteTests
    <DataTestMethod><DataRow("lsd",.05)><DataRow("bonferroni",.01)><DataRow("tukey",.05)><DataRow("gh",.01)>
    Public Sub DuplicateGroupIdentitySurvivesActualCommonUdfAndNativeRoutes(selector As String,alpha As Double)
        Dim groups=New Double()(){New Double(){1,2,3,4},New Double(){2,3,4,5},New Double(){4,5,6,7}}
        Dim options As New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,alpha:=alpha,lsd:=selector="lsd",bonferroni:=selector="bonferroni",tukey:=selector="tukey",gamesHowell:=selector="gh")
        Dim workflow=AnovaWorkflowPolicy.RunGrouped(New AssumptionReportInput(groups,{"same","same","same"}),options)
        Assert.IsTrue(workflow.Success,String.Join(";",workflow.Validation.Issues.Select(Function(issue) issue.Message)))
        Dim data=workflow.ComparisonPlots.Single()
        Dim input As Object(,)={{"same","same","same"},{1.0,2.0,4.0},{2.0,3.0,5.0},{3.0,4.0,6.0},{4.0,5.0,7.0}}
        Dim udf=WorksheetFunctions.ParametricUDFs.ANOVA1_MCP(input,Nothing,selector,alpha)
        Assert.IsInstanceOfType(udf,GetType(Object(,)))
        Dim spill=DirectCast(udf,Object(,)),capture As New XElement("legacy-comparison",New XAttribute("method",selector),New XAttribute("alpha",alpha))
        For row=0 To spill.GetLength(0)-1
            For column=0 To spill.GetLength(1)-1
                Dim value=spill(row,column)
                capture.Add(New XElement("cell",New XAttribute("row",row),New XAttribute("column",column),New XAttribute("type",If(value Is Nothing,"Nothing",value.GetType().FullName)),New XAttribute("value",If(value Is Nothing,"",Convert.ToString(value,CultureInfo.InvariantCulture))),If(TypeOf value Is Double,New XAttribute("bits",BitConverter.DoubleToInt64Bits(CDbl(value)).ToString("X16",CultureInfo.InvariantCulture)),Nothing)))
            Next
        Next
        For row=0 To data.Estimates.Length-1
            capture.Add(New XElement("prepared-row",New XAttribute("ordinal",row),New XAttribute("label",data.Labels(row)),New XAttribute("estimate",data.Estimates(row)),New XAttribute("lower",data.LowerLimits(row)),New XAttribute("upper",data.UpperLimits(row))))
        Next
        'Capture before prospective label assertions so the unchanged Core baseline
        'can provide honest red-case chart/UDF specimens without golden regeneration.
        DunnettInputFollowupTests.Capture("legacy-identity-" & selector & "-" & alpha.ToString(CultureInfo.InvariantCulture),capture)
        Assert.IsTrue(spill.Cast(Of Object)().Any(Function(value) TypeOf value Is String AndAlso CStr(value)="same vs. same"),"The existing worksheet table label stays unchanged.")
        Assert.IsFalse(spill.Cast(Of Object)().Any(Function(value) TypeOf value Is String AndAlso CStr(value).Contains("[group ")),"No chart identity tag is added to a worksheet/UDF table.")
        CollectionAssert.AreEqual(New String(){"same [group 1] vs. same [group 2]","same [group 1] vs. same [group 3]","same [group 2] vs. same [group 3]"},data.Labels)
        CollectionAssert.AreEqual(New Double(){-1,-3,-2},data.Estimates)
        Assert.AreEqual(alpha,data.Alpha)
        Dim unique=AnovaWorkflowPolicy.RunGrouped(New AssumptionReportInput(groups,{"A","B","C"}),options).ComparisonPlots.Single()
        CollectionAssert.AreEqual(New String(){"A vs. B","A vs. C","B vs. C"},unique.Labels)
        For Each pair In {Tuple.Create(unique.Estimates,data.Estimates),Tuple.Create(unique.LowerLimits,data.LowerLimits),Tuple.Create(unique.UpperLimits,data.UpperLimits)}
            CollectionAssert.AreEqual(pair.Item1.Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray(),pair.Item2.Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray())
        Next
        Dim owned As New DunnettMcpFollowupTests.DunnettPlotShape
        graphics.MultipleComparisonPlotExcel.RenderMcp(data,10,20,560,Function() owned)
        StringAssert.Contains(owned.Chart.X.AxisTitle.Text,"first group minus second")
        If selector="lsd" Then
            StringAssert.Contains(owned.Chart.ChartTitle.Text,"individual unadjusted")
            StringAssert.Contains(owned.AlternativeText,"not a simultaneous family confidence statement")
        Else
            StringAssert.Contains(owned.Chart.ChartTitle.Text,"Simultaneous")
        End If
        For row=0 To data.Labels.Length-1
            Assert.AreEqual(data.Labels(row),owned.Chart.Collection.Items(0).Labels(row).DataLabel.Text)
            StringAssert.Contains(owned.AlternativeText,data.Labels(row))
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(data.Estimates(row)),BitConverter.DoubleToInt64Bits(DirectCast(owned.Chart.Collection.Items(0).XValues,Double())(row)))
        Next
    End Sub
    Private Shared Function CellIdentity(value As Object) As String
        If value Is Nothing Then Return "Nothing"
        If TypeOf value Is Double Then Return "Double:" & BitConverter.DoubleToInt64Bits(CDbl(value)).ToString("X16",CultureInfo.InvariantCulture)
        Return value.GetType().FullName & ":" & Convert.ToString(value,CultureInfo.InvariantCulture)
    End Function

    <DataTestMethod>
    <DataRow("lsd",False)><DataRow("lsd",True)>
    <DataRow("bonferroni",False)><DataRow("bonferroni",True)>
    <DataRow("tukey",False)><DataRow("tukey",True)>
    <DataRow("gh",False)><DataRow("gh",True)>
    Public Sub ActualKnownLegacyRendererLabelAndPositionFaultsRetireOnlyOwnedChartPreservingExactResultAndUdf(selector As String,positionFault As Boolean)
        Dim groups=New Double()(){New Double(){1,2,3,4},New Double(){2,3,4,5},New Double(){4,5,6,7}}
        Dim options As New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,alpha:=.137,lsd:=selector="lsd",bonferroni:=selector="bonferroni",tukey:=selector="tukey",gamesHowell:=selector="gh")
        Dim workflow=AnovaWorkflowPolicy.RunGrouped(New AssumptionReportInput(groups,{"same","same","same"}),options)
        Assert.IsTrue(workflow.Success)
        Dim data=workflow.ComparisonPlots.Single(),labels=DirectCast(data.Labels.Clone(),String())
        Dim numeric={data.Estimates,data.LowerLimits,data.UpperLimits}.SelectMany(Function(values) values).Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray()
        Dim tables=workflow.LegacyAnalysis.Tables.SelectMany(Function(table) table.Values.Cast(Of Object)()).Select(AddressOf CellIdentity).ToArray()
        Dim input As Object(,)={{"same","same","same"},{1.0,2.0,4.0},{2.0,3.0,5.0},{3.0,4.0,6.0},{4.0,5.0,7.0}}
        Dim spill=DirectCast(WorksheetFunctions.ParametricUDFs.ANOVA1_MCP(input,Nothing,selector,.137),Object(,))
        Dim before=spill.Cast(Of Object)().Select(AddressOf CellIdentity).ToArray(),source=input.Cast(Of Object)().Select(AddressOf CellIdentity).ToArray()
        Dim owned As New DunnettMcpFollowupTests.DunnettPlotShape,prior As New DunnettMcpFollowupTests.DunnettPlotShape,creates=0
        owned.Chart.Collection.FailLabel=Not positionFault
        owned.Chart.Collection.FailLabelPosition=positionFault
        Dim failure=Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.MultipleComparisonPlotExcel.RenderMcp(data,10,20,560,Function()
            creates+=1 : Return owned
        End Function))
        Assert.AreEqual(If(positionFault,"injected label position fault","injected label fault"),failure.Message)
        Assert.AreEqual(1,creates) : Assert.AreEqual(1,owned.DeleteCount) : Assert.AreEqual(0,prior.DeleteCount)
        Assert.AreEqual(0,owned.AlternativeTextWrites,"Failed semantic labels must not be reported as a successful completed description.")
        If positionFault Then Assert.AreEqual(1,owned.Chart.Collection.Items(0).Labels(0).DataLabel.PositionWrites)
        CollectionAssert.AreEqual(labels,data.Labels)
        CollectionAssert.AreEqual(numeric,{data.Estimates,data.LowerLimits,data.UpperLimits}.SelectMany(Function(values) values).Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray())
        CollectionAssert.AreEqual(tables,workflow.LegacyAnalysis.Tables.SelectMany(Function(table) table.Values.Cast(Of Object)()).Select(AddressOf CellIdentity).ToArray())
        CollectionAssert.AreEqual(source,input.Cast(Of Object)().Select(AddressOf CellIdentity).ToArray())
        Dim after=DirectCast(WorksheetFunctions.ParametricUDFs.ANOVA1_MCP(input,Nothing,selector,.137),Object(,))
        Assert.AreEqual(spill.GetLength(0),after.GetLength(0)) : Assert.AreEqual(spill.GetLength(1),after.GetLength(1))
        CollectionAssert.AreEqual(before,after.Cast(Of Object)().Select(AddressOf CellIdentity).ToArray())
    End Sub

    <TestMethod>
    Public Sub NativeLsdUsesCapturedIndividualConfidenceAndKeepsPortableTitleAndCustomBehavior()
        Dim data As New MultipleComparisonPlotData With {.ProcedureName="Fisher's LSD",.Alpha=.137,.Labels={"A vs. B"},.Estimates={1.0},.LowerLimits={-2.0},.UpperLimits={4.0}}
        StringAssert.Contains(ComparisonChartPolicy.NativeTitle(data),"individual unadjusted 86.3% CIs")
        StringAssert.Contains(ComparisonChartPolicy.Describe(data),"individual unadjusted intervals, not a simultaneous family confidence statement")
        Assert.IsFalse(ComparisonChartPolicy.BuildTitle(data).Contains("individual unadjusted"))
        data.ProcedureName="Custom procedure"
        Assert.AreEqual(ComparisonChartPolicy.BuildTitle(data),ComparisonChartPolicy.NativeTitle(data))
        Dim owned As New DunnettMcpFollowupTests.DunnettPlotShape
        owned.Chart.Collection.FailLabel=True
        graphics.MultipleComparisonPlotExcel.RenderMcp(data,10,20,560,Function() owned)
        Assert.AreEqual(0,owned.DeleteCount,"Unknown custom procedures retain their existing non-strict label policy.")
    End Sub
    Private Shared Function LayoutData(procedure As String,count As Integer,label As String) As MultipleComparisonPlotData
        Return New MultipleComparisonPlotData With {.ProcedureName=procedure,.Alpha=.137,
            .Labels=Enumerable.Range(0,count).Select(Function(index) label & " [comparison " & (index+1).ToString(CultureInfo.InvariantCulture) & "]").ToArray(),
            .Estimates=Enumerable.Range(0,count).Select(Function(index) CDbl(index)-2.5).ToArray(),
            .LowerLimits=Enumerable.Range(0,count).Select(Function(index) CDbl(index)-3.75).ToArray(),
            .UpperLimits=Enumerable.Range(0,count).Select(Function(index) CDbl(index)+.25).ToArray()}
    End Function

    <DataTestMethod><DataRow(1)><DataRow(5)><DataRow(10)><DataRow(17)>
    Public Sub KnownSmallShortLegacyChartsRetainOriginalHeightAndDisplay(count As Integer)
        For Each procedure In {"Fisher's LSD","Bonferroni","Tukey-Kramer","Games-Howell"}
            Dim data=LayoutData(procedure,count,"A vs. B"),owned As New DunnettMcpFollowupTests.DunnettPlotShape
            Dim expected=Math.Max(320.0,150.0+32.0*count)
            Assert.AreEqual(expected,graphics.MultipleComparisonPlotExcel.SuggestedHeight(data))
            graphics.MultipleComparisonPlotExcel.RenderMcp(data,10,20,560,Function() owned)
            Assert.AreEqual(CSng(expected),owned.Height)
            For row=0 To count-1
                Assert.AreEqual(data.Labels(row),owned.Chart.Collection.Items(0).Labels(row).DataLabel.Text)
            Next
        Next
    End Sub

    <DataTestMethod><DataRow("Fisher's LSD")><DataRow("Bonferroni")><DataRow("Tukey-Kramer")><DataRow("Games-Howell")>
    Public Sub ActualKnownLegacyDisplayWrapsUnicodeAndEnclosesEveryOriginalComparison(procedure As String)
        Dim label=String.Concat(Enumerable.Repeat(Char.ConvertFromUtf32(&H1F642) & "長",80))
        Dim data=LayoutData(procedure,20,label),rawLabels=DirectCast(data.Labels.Clone(),String())
        Dim raw={data.Estimates,data.LowerLimits,data.UpperLimits}.SelectMany(Function(values) values).Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray()
        Dim owned As New DunnettMcpFollowupTests.DunnettPlotShape
        graphics.MultipleComparisonPlotExcel.RenderMcp(data,10,20,560,Function() owned)
        Dim displayed=owned.Chart.Collection.Items(0).Labels.Select(Function(point) point.DataLabel.Text).ToArray()
        Assert.AreEqual(20,displayed.Length)
        For row=0 To displayed.Length-1
            Dim lines=displayed(row).Split(ChrW(10))
            Assert.IsTrue(lines.Length>1)
            Assert.IsTrue(lines.All(Function(line) line.Length<=40))
            Assert.IsTrue(lines.All(Function(line) line.Length=0 OrElse (Not Char.IsLowSurrogate(line(0)) AndAlso Not Char.IsHighSurrogate(line(line.Length-1)))))
            Assert.AreEqual(rawLabels(row).Replace(" ",""),displayed(row).Replace(vbLf,"").Replace(" ",""))
        Next
        Dim band=Math.Max(32.0,displayed.Max(Function(labelText) labelText.Split(ChrW(10)).Length)*11.0+12.0)
        Assert.AreEqual(CSng(Math.Max(320.0,150.0+20*band)),owned.Height)
        Assert.AreEqual(CDbl(owned.Height),graphics.MultipleComparisonPlotExcel.SuggestedHeight(data))
        Assert.IsTrue(owned.Height<=6000)
        Assert.AreEqual(8,owned.Chart.Collection.Items(0).MarkerStyle)
        CollectionAssert.AreEqual(rawLabels,data.Labels)
        CollectionAssert.AreEqual(raw,{data.Estimates,data.LowerLimits,data.UpperLimits}.SelectMany(Function(values) values).Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray())
        Assert.AreEqual(.137,data.Alpha)
        DunnettInputFollowupTests.Capture("legacy-layout-" & procedure,New XElement("layout",New XAttribute("height",owned.Height),displayed.Select(Function(text) New XElement("label",text))))
    End Sub

    <DataTestMethod><DataRow("Fisher's LSD")><DataRow("Bonferroni")><DataRow("Tukey-Kramer")><DataRow("Games-Howell")>
    Public Sub OverBudgetKnownLegacyLayoutAllocatesNothingAndAppendsOnlyChartWarning(procedure As String)
        Dim data=LayoutData(procedure,183,"A vs. B"),rawLabels=DirectCast(data.Labels.Clone(),String())
        Dim raw={data.Estimates,data.LowerLimits,data.UpperLimits}.SelectMany(Function(values) values).Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray()
        Dim creates=0,prior As New DunnettMcpFollowupTests.DunnettPlotShape
        Dim failure=Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.MultipleComparisonPlotExcel.RenderMcp(data,10,20,560,Function()
            creates+=1 : Return New DunnettMcpFollowupTests.DunnettPlotShape
        End Function))
        StringAssert.Contains(failure.Message,"6000-point")
        Assert.AreEqual(0,creates) : Assert.AreEqual(0,prior.DeleteCount)
        Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.MultipleComparisonPlotExcel.SuggestedHeight(data))
        Dim first As New ResultTable,second As New ResultTable
        first.AddTitle("Primary statistical table") : first.SetBody(New Object(,){{1.25,"original",Double.NaN}})
        second.AddTitle("Other supplement") : second.SetBody(New Object(,){{-3.0,"retained"}})
        Dim reports As New System.Collections.Generic.List(Of ResultTable) From {first,second}
        Dim cells=reports.SelectMany(Function(table) table.ToOutputModel().Values.Cast(Of Object)()).Select(AddressOf CellIdentity).ToArray()
        Dim valid=LayoutData(procedure,3,"ordinary"),dunnett=LayoutData("Dunnett",1,"typed"),hsu=LayoutData("Hsu MCB (highest)",1,"typed"),custom=LayoutData("Custom procedure",2016,"unchanged")
        Dim available=graphics.MultipleComparisonPlotExcel.PrepareLegacyCharts({valid,data,dunnett,hsu,custom},reports)
        CollectionAssert.AreEqual(New MultipleComparisonPlotData(){valid,dunnett,hsu,custom},available.ToArray())
        Assert.AreEqual(3,reports.Count) : Assert.AreSame(first,reports(0)) : Assert.AreSame(second,reports(1))
        CollectionAssert.AreEqual(cells,reports.Take(2).SelectMany(Function(table) table.ToOutputModel().Values.Cast(Of Object)()).Select(AddressOf CellIdentity).ToArray())
        Dim warning=reports(2).ToOutputModel().Values.Cast(Of Object)().Select(Function(value) Convert.ToString(value,CultureInfo.InvariantCulture)).ToArray()
        Assert.IsTrue(warning.Any(Function(value) value=procedure & " chart unavailable"))
        Assert.IsTrue(warning.Any(Function(value) value.Contains("6000-point") AndAlso value.Contains("Statistical tables and other chart selections remain available")))
        Assert.AreEqual(720.0,graphics.MultipleComparisonPlotExcel.SuggestedHeight(custom))
        CollectionAssert.AreEqual(rawLabels,data.Labels)
        CollectionAssert.AreEqual(raw,{data.Estimates,data.LowerLimits,data.UpperLimits}.SelectMany(Function(values) values).Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray())
        Dim atBudget=LayoutData(procedure,182,"short")
        Assert.AreEqual(5974.0,graphics.MultipleComparisonPlotExcel.SuggestedHeight(atBudget))
    End Sub

    Private Shared Function ActualAsyncBody(method As MethodInfo) As MethodInfo
        Assert.IsNotNull(method,"The exact shipping asynchronous entry must exist.")
        Dim attribute=DirectCast(System.Attribute.GetCustomAttribute(method,GetType(System.Runtime.CompilerServices.AsyncStateMachineAttribute)),System.Runtime.CompilerServices.AsyncStateMachineAttribute)
        Assert.IsNotNull(attribute,"Inspect the actual compiler state machine, not a projection stub or unrelated helper.")
        Dim body=attribute.StateMachineType.GetMethod("MoveNext",BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Instance Or BindingFlags.DeclaredOnly)
        Assert.IsNotNull(body)
        Assert.AreSame(method.Module,body.Module)
        Return body
    End Function

    Private Shared Function ExactCallOffsets(method As MethodInfo) As System.Collections.Generic.List(Of Tuple(Of Integer,MethodBase))
        Dim opcodes=GetType(Reflection.Emit.OpCodes).GetFields(BindingFlags.Public Or BindingFlags.Static).Where(Function(field) field.FieldType Is GetType(Reflection.Emit.OpCode)).Select(Function(field) DirectCast(field.GetValue(Nothing),Reflection.Emit.OpCode)).ToDictionary(Function(opcode) opcode.Value)
        Dim bytes=method.GetMethodBody().GetILAsByteArray(),index=0,result As New System.Collections.Generic.List(Of Tuple(Of Integer,MethodBase))
        While index<bytes.Length
            Dim offset=index,value As Short=CShort(bytes(index)) : index+=1
            If value=&HFE Then value=CShort(-512+CInt(bytes(index))) : index+=1
            Dim opcode=opcodes(value),size=0
            Select Case opcode.OperandType
                Case Reflection.Emit.OperandType.InlineNone : size=0
                Case Reflection.Emit.OperandType.ShortInlineBrTarget,Reflection.Emit.OperandType.ShortInlineI,Reflection.Emit.OperandType.ShortInlineVar : size=1
                Case Reflection.Emit.OperandType.InlineVar : size=2
                Case Reflection.Emit.OperandType.InlineI8,Reflection.Emit.OperandType.InlineR : size=8
                Case Reflection.Emit.OperandType.InlineSwitch : size=4+4*BitConverter.ToInt32(bytes,index)
                Case Else : size=4
            End Select
            If opcode.OperandType=Reflection.Emit.OperandType.InlineMethod Then result.Add(Tuple.Create(offset,method.Module.ResolveMethod(BitConverter.ToInt32(bytes,index))))
            index+=size
        End While
        Assert.AreEqual(bytes.Length,index,"Decode complete IL instructions; never scan random operand bytes as calls.")
        Return result
    End Function

    <TestMethod>
    Public Sub ActualAnovaDispatchCallsTheTestedLegacyLayoutPreflightBeforeSharedOutput()
        'The test assembly deliberately contains UibyID projection stubs. Resolve
        'the shipping owner explicitly and follow its real asynchronous body.
        Dim owner=GetType(Global.BESHStatNG.UibyID)
        Assert.AreEqual("BESHStatNG",owner.Assembly.GetName().Name)
        Assert.AreNotSame(GetType(LegacyComparisonIdentityRouteTests).Assembly,owner.Assembly)
        Dim flags=BindingFlags.NonPublic Or BindingFlags.Instance Or BindingFlags.DeclaredOnly
        Dim wrapper=owner.GetMethod("RunOneWayANOVA",flags)
        Dim sharedEntry=owner.GetMethod("RunOneWayANOVAThroughSharedLayer",flags)
        Dim wrapperCalls=ExactCallOffsets(ActualAsyncBody(wrapper))
        Assert.IsTrue(wrapperCalls.Any(Function(callSite) callSite.Item2.Equals(sharedEntry)),"The actual shipping ANOVA wrapper must await this shared layer.")
        Dim called=ExactCallOffsets(ActualAsyncBody(sharedEntry))
        Dim preflight=called.Single(Function(callSite) callSite.Item2.DeclaringType Is GetType(graphics.MultipleComparisonPlotExcel) AndAlso callSite.Item2.Name="PrepareLegacyCharts")
        Dim output=called.Single(Function(callSite) callSite.Item2.DeclaringType Is owner AndAlso callSite.Item2.Name="RunSharedOutput")
        Assert.IsTrue(output.Item1>preflight.Item1,"Actual ANOVA must append layout warnings before the existing shared output computes bounds and writes tables.")
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub InvalidUnicodeOrControlLabelHasExplicitUnavailableWarningBeforeAllocation(invalidUnicode As Boolean)
        Dim label=If(invalidUnicode,New String(ChrW(&HD800),1),"hidden" & ChrW(1))
        Dim data=LayoutData("Tukey-Kramer",1,label),creates=0
        Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.MultipleComparisonPlotExcel.RenderMcp(data,10,20,560,Function()
            creates+=1 : Return New DunnettMcpFollowupTests.DunnettPlotShape
        End Function))
        Assert.AreEqual(0,creates)
        Dim reports As New System.Collections.Generic.List(Of ResultTable)
        Assert.AreEqual(0,graphics.MultipleComparisonPlotExcel.PrepareLegacyCharts({data},reports).Count)
        Assert.AreEqual(1,reports.Count)
        Assert.AreEqual(label & " [comparison 1]",data.Labels(0))
    End Sub
End Class
