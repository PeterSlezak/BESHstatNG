Option Explicit On
Option Strict On
Imports System
Imports System.IO
Imports System.Linq
Imports System.Reflection
Imports System.Runtime.Remoting.Messaging
Imports BESHStatNG
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel=Microsoft.Office.Interop.Excel

<TestClass><DoNotParallelize>
Public Class ScatterOwnershipSemanticCommandTests
    Private NotInheritable Class FaultCommands
        Friend ReadOnly State As New ChartDistributionAccessibilityTests.QqState
        Friend ReadOnly Primary As Exception
        Friend ReadOnly Cleanup As New InvalidOperationException("synthetic owned Delete failure")
        Friend FailCleanup As Boolean
        Friend FaultStage As String
        Friend Creates As Integer
        Friend Deletes As Integer
        Friend Annotations As Integer
        Friend Sub New(stage As String, Optional primaryKind As String="ordinary", Optional cleanupFailure As Boolean=False)
            FaultStage=stage : FailCleanup=cleanupFailure
            Select Case primaryKind
                Case "cancel" : Primary=New OperationCanceledException("synthetic chart cancellation")
                Case "lifecycle" : Primary=New DocumentLifecycleException(DocumentInvalidationReason.WorkbookClosed)
                Case Else : Primary=New InvalidOperationException("synthetic " & stage & " setter failure")
            End Select
            State.CallHandler=AddressOf Dispatch
        End Sub
        Friend Function Worksheet() As InteropExcel.Worksheet
            Return DirectCast(New ChartDistributionAccessibilityTests.QqProxy(GetType(InteropExcel.Worksheet),State).GetTransparentProxy(),InteropExcel.Worksheet)
        End Function
        Private Function Dispatch(kind As Type,callInfo As IMethodCallMessage) As Tuple(Of Boolean,Object)
            Dim method=DirectCast(callInfo.MethodBase,MethodInfo)
            If method.Name="AddChart" Then Creates+=1
            If method.Name="set_Text" AndAlso kind Is GetType(InteropExcel.AxisTitle) AndAlso FaultStage="axis" Then Throw Primary
            If method.Name="set_Name" AndAlso kind Is GetType(InteropExcel.Series) AndAlso FaultStage="reference" AndAlso CStr(callInfo.Args(0)).StartsWith("Descriptive reference:",StringComparison.Ordinal) Then Throw Primary
            If method.Name="set_AlternativeText" Then
                Annotations+=1
                If FaultStage="annotation" AndAlso Annotations=2 Then Throw Primary
            End If
            If method.Name="Delete" AndAlso (kind Is GetType(InteropExcel.Shape) OrElse kind Is GetType(InteropExcel.ChartObject)) Then
                Deletes+=1
                If FailCleanup Then Throw Cleanup
            End If
            Return Tuple.Create(False,DirectCast(Nothing,Object))
        End Function
    End Class

    Private Shared Sub CheckFailure(run As Action,commands As FaultCommands)
        If commands.FailCleanup AndAlso Not TypeOf commands.Primary Is OperationCanceledException AndAlso Not TypeOf commands.Primary Is DocumentLifecycleException Then
            Dim failure=Assert.ThrowsException(Of AggregateException)(run)
            Assert.AreSame(commands.Primary,failure.InnerExceptions(0))
            Assert.AreSame(commands.Cleanup,failure.InnerExceptions(1))
            StringAssert.Contains(failure.Message,"cleanup is incomplete")
        ElseIf TypeOf commands.Primary Is OperationCanceledException Then
            Assert.AreSame(commands.Primary,Assert.ThrowsException(Of OperationCanceledException)(run))
        ElseIf TypeOf commands.Primary Is DocumentLifecycleException Then
            Assert.AreSame(commands.Primary,Assert.ThrowsException(Of DocumentLifecycleException)(run))
        Else
            Assert.AreSame(commands.Primary,Assert.ThrowsException(Of InvalidOperationException)(run))
        End If
        If commands.FailCleanup Then Assert.AreSame(commands.Cleanup,commands.Primary.Data("OwnedChartCleanupFailure"))
        Assert.AreEqual(1,commands.Creates)
        Assert.AreEqual(1,commands.Deletes,"Only the newly allocated object receives one Delete attempt, even if cleanup itself throws.")
        Assert.IsNull(AppGlobals.app)
    End Sub

    Private Shared Sub Capture(name As String,commands As FaultCommands)
        Dim folder=Environment.GetEnvironmentVariable("BESH_CHART_SEMANTIC_CAPTURE")
        If String.IsNullOrWhiteSpace(folder) Then Return
        Directory.CreateDirectory(folder)
        File.WriteAllLines(Path.Combine(folder,"net48-" & name),commands.State.Events.Concat(commands.State.Titles).Concat(commands.State.Names).Concat({commands.State.Description,"creates=" & commands.Creates,"deletes=" & commands.Deletes,"annotations=" & commands.Annotations,"failure=" & commands.Primary.GetType().FullName}))
    End Sub

    <TestMethod>
    Public Sub ActualPublicScatterUsesSamePreparedCoordinatesAndMandatoryMetadata()
        Dim commands As New FaultCommands("none"),prior As New FaultCommands("none")
        Dim x=New Double(){1,2,7},y=New Double(){4,-2,8}
        Dim chart=graphics.ChartingFunc.GeneralScatterPlot(x,y,"Measured Y","Measured X",commands.Worksheet(),"Synthetic scatter")
        Assert.IsNotNull(chart)
        Assert.AreEqual(1,commands.Creates) : Assert.AreEqual(0,commands.Deletes)
        CollectionAssert.AreEqual(x,commands.State.X.Single()) : CollectionAssert.AreEqual(y,commands.State.Y.Single())
        Assert.AreEqual("Synthetic scatter",commands.State.Titles.Last())
        StringAssert.Contains(commands.State.Description,"horizontal: Measured X")
        StringAssert.Contains(commands.State.Description,"vertical: Measured Y")
        Assert.AreEqual(1,commands.Annotations)
        Assert.AreEqual(0,prior.Deletes)
        Assert.IsNull(AppGlobals.app)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualPublicScatterAxisTitleFailureIsOwnedAndTruthful(cleanupFailure As Boolean)
        Dim commands As New FaultCommands("axis",cleanupFailure:=cleanupFailure),prior As New FaultCommands("none")
        Dim x=New Double(){1,2,7},y=New Double(){4,-2,8}
        CheckFailure(Sub() graphics.ChartingFunc.GeneralScatterPlot(x,y,"Measured Y","Measured X",commands.Worksheet(),"Synthetic scatter"),commands)
        CollectionAssert.AreEqual(x,commands.State.X.Single()) : CollectionAssert.AreEqual(y,commands.State.Y.Single())
        Assert.AreEqual(0,commands.Annotations)
        Assert.AreEqual(0,prior.Deletes)
        Capture("scatter-axis-fault-" & cleanupFailure & ".txt",commands)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualQqAxisTitleFailureDoesNotRetryCleanupFromOuterWrapper(explicitAnchor As Boolean)
        Dim plot As New graphics.NormalPlot({4.0,1,4,2,1},"Synthetic sample")
        plot.compute("Rankit") : plot.computeRefLIne("OLS")
        Dim prepared=plot.PlotSeries(),commands As New FaultCommands("axis",cleanupFailure:=True),prior As New FaultCommands("none")
        CheckFailure(Sub()
            If explicitAnchor Then
                plot.addChartAt(commands.Worksheet(),123,456)
            Else
                plot.addChart(commands.Worksheet())
            End If
        End Sub,commands)
        CollectionAssert.AreEqual(prepared.X,commands.State.X.Single())
        CollectionAssert.AreEqual(prepared.Y,commands.State.Y.Single())
        Assert.AreEqual(0,commands.Annotations)
        Assert.AreEqual(0,prior.Deletes)
        Capture("qq-axis-fault-" & explicitAnchor & ".txt",commands)
    End Sub

    <DataTestMethod>
    <DataRow(False,"reference","ordinary")><DataRow(True,"reference","ordinary")>
    <DataRow(False,"annotation","ordinary")><DataRow(True,"annotation","ordinary")>
    <DataRow(False,"annotation","cancel")><DataRow(True,"reference","lifecycle")>
    Public Sub ActualLaterQqFailurePreservesPrimaryAndReportsOneFailedOwnedCleanup(explicitAnchor As Boolean,stage As String,primaryKind As String)
        Dim plot As New graphics.NormalPlot({4.0,1,4,2,1},"Synthetic sample")
        plot.compute("Van Der Waerden") : plot.computeRefLIne("R")
        Dim prepared=plot.PlotSeries(),commands As New FaultCommands(stage,primaryKind,True),prior As New FaultCommands("none")
        CheckFailure(Sub()
            If explicitAnchor Then
                plot.addChartAt(commands.Worksheet(),123,456)
            Else
                plot.addChart(commands.Worksheet())
            End If
        End Sub,commands)
        CollectionAssert.AreEqual(prepared.X,commands.State.X(0)) : CollectionAssert.AreEqual(prepared.Y,commands.State.Y(0))
        CollectionAssert.AreEqual(prepared.ReferenceX,commands.State.X(1)) : CollectionAssert.AreEqual(prepared.ReferenceY,commands.State.Y(1))
        Assert.AreEqual(If(stage="annotation",2,1),commands.Annotations)
        Assert.AreEqual(0,prior.Deletes)
        Capture("qq-later-fault-" & explicitAnchor & "-" & stage & "-" & primaryKind & ".txt",commands)
    End Sub
End Class
