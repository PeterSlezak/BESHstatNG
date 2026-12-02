Option Explicit On
Option Strict On
Option Infer On
Imports BESHStatNG.Core.parametric
Imports System
Imports System.Reflection
Imports System.Linq
Imports System.Globalization
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports ComparisonChartReference
<TestClass> Public Class ComparisonChartAdapterTests
Private Shared Function ReadCalledMethods(method As MethodBase,Optional delegateTargets As Boolean=False) As Collections.Generic.List(Of MethodBase)
Assert.IsNotNull(method)
Assert.IsNotNull(method.GetMethodBody())
Dim bytes=method.GetMethodBody().GetILAsByteArray(),result As New Collections.Generic.List(Of MethodBase)
Dim opcodes As New Collections.Generic.Dictionary(Of Short,Reflection.Emit.OpCode)
For Each field In GetType(Reflection.Emit.OpCodes).GetFields(BindingFlags.Public Or BindingFlags.Static)
If field.FieldType Is GetType(Reflection.Emit.OpCode) Then
Dim opcode=DirectCast(field.GetValue(Nothing),Reflection.Emit.OpCode) : opcodes(opcode.Value)=opcode
End If
Next
Dim index=0
While index<bytes.Length
Dim value As Short=CShort(bytes(index)) : index+=1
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
Dim isDelegate=opcode.Value=Reflection.Emit.OpCodes.Ldftn.Value OrElse opcode.Value=Reflection.Emit.OpCodes.Ldvirtftn.Value
Dim isCall=opcode.Value=Reflection.Emit.OpCodes.Call.Value OrElse opcode.Value=Reflection.Emit.OpCodes.Callvirt.Value OrElse opcode.Value=Reflection.Emit.OpCodes.Newobj.Value
If opcode.OperandType=Reflection.Emit.OperandType.InlineMethod AndAlso If(delegateTargets,isDelegate,isCall) Then
result.Add(method.Module.ResolveMethod(BitConverter.ToInt32(bytes,index)))
End If
index+=size
End While
Assert.AreEqual(bytes.Length,index,"Decode full IL instructions, never scan operand bytes as method tokens.")
Return result
End Function
Private Shared Function IsDeclaredWithin(candidate As Type,owner As Type) As Boolean
While candidate IsNot Nothing
If candidate Is owner Then Return True
candidate=candidate.DeclaringType
End While
Return False
End Function
<TestMethod>
Public Sub CompiledShippingBodiesConsumeEachNewContract()
Dim host=GetType(graphics.MultipleComparisonPlotExcel)
Dim entry=ReadCalledMethods(host.GetMethod("AddPlot"))
Assert.IsTrue(entry.Exists(Function(m) m.Name="RenderMcp"),"Both methods use the same shipping MCP pipeline.")
Dim comparison=ReadCalledMethods(host.GetMethod("RenderMcp",BindingFlags.NonPublic Or BindingFlags.Static))
Assert.IsTrue(comparison.Exists(Function(m) m.DeclaringType Is GetType(MultipleComparisonGeometry) AndAlso m.IsConstructor))
For Each method In GetType(AgreementPlotExcelCompatibility).GetMethods(BindingFlags.Public Or BindingFlags.Static)
If method.Name<>"AddPlot" Then Continue For
Dim calls=ReadCalledMethods(method)
Assert.IsTrue(calls.Exists(Function(m) m.Name="GetPlotData"))
Assert.IsTrue(calls.Exists(Function(m) m.DeclaringType Is GetType(AgreementPlotPolicy)))
Next
Dim loveHost=GetType(graphics.PsmLovePlotExcel)
Dim love=ReadCalledMethods(loveHost.GetMethod("AddProjectedChart"))
Assert.IsTrue(love.Exists(Function(m) m.DeclaringType Is GetType(PsmLoveChartSpec) AndAlso m.IsConstructor))
Dim renderPrepared=loveHost.GetMethod("RenderPreparedChart",BindingFlags.NonPublic Or BindingFlags.Static Or BindingFlags.DeclaredOnly,Nothing,New Type(){GetType(PsmLoveChartSpec),GetType(Double),GetType(Func(Of Double,Object))},Nothing)
Dim renderProjected=loveHost.GetMethod("RenderProjectedChart",BindingFlags.NonPublic Or BindingFlags.Static Or BindingFlags.DeclaredOnly,Nothing,New Type(){GetType(Object),GetType(PsmLoveChartSpec)},Nothing)
Assert.IsNotNull(renderPrepared) : Assert.IsNotNull(renderProjected)
Assert.IsTrue(love.Exists(Function(m) m.Equals(renderPrepared)),"Actual AddProjectedChart must delegate its newly constructed spec to this exact prepared renderer.")
Assert.IsTrue(ReadCalledMethods(renderPrepared).Exists(Function(m) m.DeclaringType Is GetType(AgreementPlotExcelCompatibility) AndAlso m.Name="RenderOwnedReferences"),"The prepared renderer must use its actual owned transaction.")
Dim projectionCallbacks=ReadCalledMethods(renderPrepared,delegateTargets:=True).Where(Function(callback) IsDeclaredWithin(callback.DeclaringType,loveHost) AndAlso ReadCalledMethods(callback).Exists(Function(m) m.Equals(renderProjected))).ToArray()
Assert.AreEqual(1,projectionCallbacks.Length,"Follow only a delegate loaded by this exact shipping prepared renderer and declared inside its owner, never a broad module call graph.")
Assert.IsTrue(ReadCalledMethods(renderProjected).Exists(Function(m) m.DeclaringType Is GetType(PsmLoveChartSpec) AndAlso m.Name="get_LabelSeriesOrdinal"),"The same actual renderer body consumes the original label-series ordinal contract.")
Dim spec=ReadCalledMethods(GetType(PsmLoveChartSpec).GetConstructors()(0))
Assert.IsTrue(spec.Exists(Function(m) m.DeclaringType Is GetType(PsmLovePlotProjection) AndAlso m.Name="get_SourceOrdinals"))
For Each owner In New Type(){GetType(graphics.MultipleComparisonPlotExcel),GetType(graphics.PsmLovePlotExcel)}
Dim labelMethod=owner.GetMethod(If(owner Is GetType(graphics.MultipleComparisonPlotExcel),"AddComparisonLabels","AddVariableLabels"),BindingFlags.NonPublic Or BindingFlags.Static)
Assert.IsTrue(ReadCalledMethods(labelMethod).Exists(Function(m) m.DeclaringType Is GetType(ComparisonChartPolicy) AndAlso m.Name="PointIndex"))
Next
End Sub
<TestMethod>
Public Sub MutableComparisonInputRemainsLiveAtOriginalLateReads()
Dim data As New Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData With {.Labels=New String(){"old"},.Estimates=New Double(){1},.LowerLimits=New Double(){0},.UpperLimits=New Double(){3},.Alpha=0.05,.ProcedureName="Tukey-Kramer"}
Dim geometry As New MultipleComparisonGeometry(data.Estimates,data.LowerLimits,data.UpperLimits)
data.Estimates(0)=9:data.Labels(0)="new":data.Alpha=0.1
Assert.AreEqual(1.0,geometry.Estimates(0))
Dim host=GetType(graphics.MultipleComparisonPlotExcel)
Assert.AreEqual(OriginalComparisonChart.BuildTitle(data),CStr(GetType(Global.BESHStatNG.Excel.Common.ComparisonChartPolicy).GetMethod("BuildTitle",BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Static).Invoke(Nothing,New Object(){data})))
Assert.AreEqual("new",ComparisonChartPolicy.LabelAt(data.Labels,0).Text)
End Sub
<DataTestMethod><DataRow("")><DataRow("sk-SK")>
Public Sub ActualTitleValidationAndPreCreationErrorTiming(culture As String)
Dim saved=CultureInfo.CurrentCulture
Try
CultureInfo.CurrentCulture=CultureInfo.GetCultureInfo(culture)
Dim host=GetType(graphics.MultipleComparisonPlotExcel)
For Each name As String In New String(){"BuildTitle","ValidatePlotData"}
Dim old=GetType(OriginalComparisonChart).GetMethod(name),current=GetType(Global.BESHStatNG.Excel.Common.ComparisonChartPolicy).GetMethod(name,BindingFlags.Static Or BindingFlags.Public Or BindingFlags.NonPublic)
For i As Integer=0 To 279
Dim data=ComparisonChartCases.Data(i)
Dim run As Func(Of MethodInfo,String)=Function(m) Execute(m,data)
Assert.AreEqual(run(old),run(current),name & i)
Next
Next
Dim noSheet=Assert.ThrowsException(Of TargetInvocationException)(Sub() host.GetMethod("AddPlot").Invoke(Nothing,New Object(){Nothing,Nothing,0.0,0.0,560.0}))
Assert.AreEqual("ws",DirectCast(noSheet.InnerException,ArgumentNullException).ParamName)
For Each method In GetType(AgreementPlotExcelCompatibility).GetMethods(BindingFlags.Public Or BindingFlags.Static)
If method.Name<>"AddPlot" Then Continue For
Dim args(method.GetParameters().Length-1) As Object
If args.Length=3 Then args(2)="title"
Dim ex=Assert.ThrowsException(Of TargetInvocationException)(Sub() method.Invoke(Nothing,args))
Assert.IsInstanceOfType(ex.InnerException,GetType(ArgumentNullException))
Assert.AreEqual("analysis",DirectCast(ex.InnerException,ArgumentNullException).ParamName)
Next
GetType(graphics.PsmLovePlotExcel).GetMethod("AddProjectedChart").Invoke(Nothing,New Object(){Nothing,Nothing,420.0,20.0,720.0,420.0})
Finally
CultureInfo.CurrentCulture=saved
End Try
End Sub
Private Shared Function Execute(method As MethodInfo,data As Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData) As String
Try
Return ComparisonChartCases.Snapshot(method.Invoke(Nothing,New Object(){data}))
Catch ex As TargetInvocationException
Dim arg=TryCast(ex.InnerException,ArgumentException)
Return ex.InnerException.GetType().FullName & ":" & If(arg Is Nothing,"",arg.ParamName)
End Try
End Function
End Class
