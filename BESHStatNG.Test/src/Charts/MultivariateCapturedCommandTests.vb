Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Reflection
Imports System.Runtime.Remoting.Messaging
Imports BESHStatNG
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports FrozenMultivariateChart
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel=Microsoft.Office.Interop.Excel

<TestClass><DoNotParallelize>
Public Class MultivariateCapturedCommandTests
    Private NotInheritable Class ReportBookCommands
        Friend ReadOnly Charts As New List(Of LegacyInteropChartCommandTests.NativeCommands)
        Friend ReadOnly State As New ChartDistributionAccessibilityTests.QqState
        Friend Function Workbook() As InteropExcel.Workbook
            State.CallHandler=Function(kind,callInfo)
                Dim name=DirectCast(callInfo.MethodBase,MethodInfo).Name
                If name="get_Charts" Then
                    Dim actualReturn=DirectCast(callInfo.MethodBase,MethodInfo).ReturnType
                    Console.WriteLine("MANAGED_WORKBOOK_CHARTS_RETURN|" & actualReturn.AssemblyQualifiedName)
                    If actualReturn.FullName<>"Microsoft.Office.Interop.Excel.Sheets" Then Throw New InvalidOperationException("The installed Workbook.Charts contract must return Sheets.")
                    Return Tuple.Create(True,New ChartDistributionAccessibilityTests.QqProxy(actualReturn,State).GetTransparentProxy())
                End If
                If kind.FullName="Microsoft.Office.Interop.Excel.Sheets" AndAlso name="Add" Then
                    Console.WriteLine("MANAGED_CHART_SHEETS_ADD_RETURN|" & DirectCast(callInfo.MethodBase,MethodInfo).ReturnType.AssemblyQualifiedName)
                    Dim created As New LegacyInteropChartCommandTests.NativeCommands
                    Charts.Add(created)
                    Return Tuple.Create(True,DirectCast(created.Native(Of InteropExcel.Chart)(),Object))
                End If
                Return Tuple.Create(False,DirectCast(Nothing,Object))
            End Function
            Return DirectCast(New ChartDistributionAccessibilityTests.QqProxy(GetType(InteropExcel.Workbook),State).GetTransparentProxy(),InteropExcel.Workbook)
        End Function
    End Class

    Private Shared Sub RenderPca(kind As String,model As PCA,create As Func(Of Object))
        Select Case kind
            Case "scree" : graphics.PcaPlotExcel.ScreePlotCaptured(model,create)
            Case "loadings" : graphics.PcaPlotExcel.LoadingPlot2DCaptured(model,create)
            Case "scores" : graphics.PcaPlotExcel.ScorePlot2DCaptured(model,create,{"row A","row B","row C"})
            Case "biplot" : graphics.PcaPlotExcel.BiplotCaptured(model,create,.5,{"row A","row B","row C"})
            Case "loadings3D" : graphics.PcaPlotExcel.LoadingPlot3DCaptured(model,create)
            Case "scores3D" : graphics.PcaPlotExcel.ScorePlot3DCaptured(model,create,{"row A","row B","row C"})
            Case Else : Assert.Fail("Unexpected test route.")
        End Select
    End Sub
    <DataTestMethod><DataRow("scree")><DataRow("loadings")><DataRow("scores")><DataRow("biplot")>
    Public Sub ActualPcaCapturedCommandsUseSingleFactoryResultAndExactStoredGeometry(kind As String)
        Dim model=MultivariateGeometryCases.PcaModel(3),commands As New LegacyInteropChartCommandTests.NativeCommands,prior As New LegacyInteropChartCommandTests.NativeCommands
        Dim created=commands.Native(Of InteropExcel.Chart)(),creates=0,loadings=model.GetLoadings
        RenderPca(kind,model,Function()
            creates+=1 : Return created
        End Function)
        Assert.AreEqual(1,creates) : Assert.AreEqual(0,commands.Deletes) : Assert.AreEqual(0,prior.Deletes)
        Assert.IsTrue(commands.Titles.Count>0) : Assert.IsTrue(commands.AxisTitles.Count>=2)
        Select Case kind
            Case "scree" : LegacyInteropChartCommandTests.Bits(model.PercentExpl,commands.Series(0).Y)
            Case "loadings"
                For i=0 To model.VariableCount-1
                    LegacyInteropChartCommandTests.Bits({0.0R,loadings(i,0)},commands.Series(i).X)
                    LegacyInteropChartCommandTests.Bits({0.0R,loadings(i,1)},commands.Series(i).Y)
                    Assert.AreEqual(model.VariableNames(i),commands.Series(i).Labels(2))
                Next
            Case "scores"
                LegacyInteropChartCommandTests.Bits(MultivariatePlotGeometry.Column(model.ReducedDataset,0),commands.Series(0).X)
                LegacyInteropChartCommandTests.Bits(MultivariatePlotGeometry.Column(model.ReducedDataset,1),commands.Series(0).Y)
                Assert.AreEqual("row A",commands.Series(0).Labels(1))
            Case "biplot"
                Dim expected=MultivariatePlotGeometry.Biplot(model.ReducedDataset,model.GetLoadings,model.Eigenvalues,model.ObservationCount,model.VariableCount,.5)
                LegacyInteropChartCommandTests.Bits(expected.ScoreX,commands.Series(0).X) : LegacyInteropChartCommandTests.Bits(expected.ScoreY,commands.Series(0).Y)
                LegacyInteropChartCommandTests.Bits({0.0R,expected.LoadingX(0)},commands.Series(1).X)
        End Select
        LegacyInteropChartCommandTests.Capture("pca-captured-" & kind & ".txt",commands)
        Assert.IsNull(AppGlobals.app,"Captured renderers cannot discover an active workbook.")
    End Sub

    <DataTestMethod><DataRow("scree")><DataRow("loadings")>
    Public Sub ActualFactorCapturedCommandsUseSingleFactoryResultAndExactStoredGeometry(kind As String)
        Dim model=MultivariateGeometryCases.FactorModel(3),commands As New LegacyInteropChartCommandTests.NativeCommands,prior As New LegacyInteropChartCommandTests.NativeCommands,creates=0
        Dim create As Func(Of Object)=Function()
            creates+=1 : Return commands.Native(Of InteropExcel.Chart)()
        End Function
        If kind="scree" Then
            graphics.FactorAnalysisPlotExcel.ScreePlotCaptured(model,create)
            LegacyInteropChartCommandTests.Bits(MultivariatePlotGeometry.InitialFactorPercent(model.InitialEigenvalues,model.WorkingMatrix),commands.Series(0).Y)
        Else
            graphics.FactorAnalysisPlotExcel.LoadingPlot2DCaptured(model,create)
            For i=0 To model.VariableCount-1
                LegacyInteropChartCommandTests.Bits({0.0R,model.PatternMatrix(i,0)},commands.Series(i).X)
                LegacyInteropChartCommandTests.Bits({0.0R,model.PatternMatrix(i,1)},commands.Series(i).Y)
                Assert.AreEqual(model.VariableNames(i),commands.Series(i).Labels(2))
            Next
        End If
        Assert.AreEqual(1,creates) : Assert.AreEqual(0,commands.Deletes) : Assert.AreEqual(0,prior.Deletes)
        Assert.IsTrue(commands.Titles.Count>0) : Assert.IsTrue(commands.AxisTitles.Count>=2)
        LegacyInteropChartCommandTests.Capture("factor-captured-" & kind & ".txt",commands)
        Assert.IsNull(AppGlobals.app)
    End Sub

    <DataTestMethod><DataRow(False,"title")><DataRow(False,"point")><DataRow(True,"title")><DataRow(True,"point")>
    Public Sub ActualPcaFactorMandatoryMetadataFailureRetiresOnlyFactoryChart(factor As Boolean,stage As String)
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands,prior As New LegacyInteropChartCommandTests.NativeCommands,creates=0
        Dim expected As New InvalidOperationException("synthetic mandatory " & stage & " setter failure")
        commands.ObserveCommand=Sub(kind,callInfo)
            If DirectCast(callInfo.MethodBase,MethodInfo).Name="set_Text" AndAlso kind Is If(stage="title",GetType(InteropExcel.ChartTitle),GetType(InteropExcel.DataLabel)) Then Throw expected
        End Sub
        Dim create As Func(Of Object)=Function()
            creates+=1 : Return commands.Native(Of InteropExcel.Chart)()
        End Function
        Dim actual=Assert.ThrowsException(Of InvalidOperationException)(Sub()
            If factor Then
                graphics.FactorAnalysisPlotExcel.ScreePlotCaptured(MultivariateGeometryCases.FactorModel(3),create)
            Else
                graphics.PcaPlotExcel.ScreePlotCaptured(MultivariateGeometryCases.PcaModel(3),create)
            End If
        End Sub)
        Assert.AreSame(expected,actual)
        Assert.AreEqual(1,creates) : Assert.AreEqual(1,commands.Deletes) : Assert.AreEqual(0,prior.Deletes)
        Assert.AreEqual(1,commands.Series.Count)
        LegacyInteropChartCommandTests.Capture("multivariate-metadata-fault-" & factor & "-" & stage & ".txt",commands)
        Assert.IsNull(AppGlobals.app)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualXyzCapturedNameFailureDeletesNewChartAndPreservesProvidedFigure(provided As Boolean)
        Dim xyz As New graphics.XYZscatter
        xyz.dataInputs({1.0,2,4},{3.0,1,7},{2.0,8,5})
        xyz.ChartName="Synthetic XYZ"
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands,prior As New LegacyInteropChartCommandTests.NativeCommands,creates=0
        commands.ObserveCommand=Sub(kind,callInfo)
            If kind Is GetType(InteropExcel.Chart) AndAlso DirectCast(callInfo.MethodBase,MethodInfo).Name="set_Name" Then Throw New InvalidOperationException("synthetic chart-sheet name failure")
        End Sub
        Assert.ThrowsException(Of InvalidOperationException)(Sub() xyz.DrawCaptured(If(provided,commands.Native(Of InteropExcel.Chart)(),Nothing),Function()
            creates+=1 : Return commands.Native(Of InteropExcel.Chart)()
        End Function))
        Assert.AreEqual(If(provided,0,1),creates)
        Assert.AreEqual(If(provided,0,1),commands.Deletes)
        Assert.AreEqual(0,prior.Deletes)
        Assert.IsNull(AppGlobals.app)
    End Sub

    <TestMethod>
    Public Sub ActualPcaAdapterCreatesAllEligibleChartsOnlyInCapturedReportWorkbook()
        Dim model=MultivariateGeometryCases.PcaModel(2)
        Dim input As New MultivariateInputIntent(MultivariateAnalysisKind.PCA,model.ObservationCount,model.VariableCount,model.VariableNames,model.RowIds)
        Dim projection=MultivariateComponentProjectionPolicy.Pca(input,model,New MultivariatePcaOptions(True,False,True,False,1D,2D,80D),New Object(model.ObservationCount-1,model.VariableCount-1){})
        Dim report As New ReportBookCommands,wrongActive As New ReportBookCommands
        Dim wrongBook=wrongActive.Workbook()
        WindowsMultivariateWorkflowAdapter.RenderPcaCaptured(projection,model,report.Workbook())
        Assert.AreEqual(6,report.Charts.Count,"Scree, scores, loadings and three existing biplot scalings; two 3D options correctly return before creation for two components.")
        Assert.AreEqual(0,wrongActive.Charts.Count) : Assert.AreEqual(0,wrongActive.State.Events.Count)
        Assert.AreEqual(6,report.Charts.Distinct().Count())
        Assert.IsTrue(report.Charts.All(Function(chart) chart.Deletes=0))
        LegacyInteropChartCommandTests.Bits(model.PercentExpl,report.Charts(0).Series(0).Y)
        For i=0 To report.Charts.Count-1
            LegacyInteropChartCommandTests.Capture("pca-report-owner-chart-" & i & ".txt",report.Charts(i))
        Next
        Assert.IsNull(AppGlobals.app,"An active-workbook fallback is unavailable in this actual captured adapter path.")
    End Sub
End Class
