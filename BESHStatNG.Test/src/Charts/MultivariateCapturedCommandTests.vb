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

    <DataTestMethod><DataRow(1, 3, 1)><DataRow(2, 2, 6)><DataRow(2, 3, 6)><DataRow(3, 4, 8)>
    Public Sub DeferredCovariancePcaCreatesOnlyResolvedChartsAndMarksConstantOrigins(rank As Integer, retained As Integer, expectedCharts As Integer)
        Dim profiles As Double(,) = {{1, 9, 0}, {3, 8, 1}, {5, 10, 1}, {7, 12, 0}, {9, 11, 2}}
        Dim raw(4, rank + 1) As Object
        Dim variableNames = {"X", "Y", "Z"}
        Dim names = New String() {"Constant A"}.Concat(variableNames.Take(rank)).Concat({"Constant B"}).ToArray()
        For row = 0 To 4
            raw(row, 0) = 0.1R
            For variable = 0 To rank - 1
                raw(row, variable + 1) = profiles(row, variable)
            Next
            raw(row, rank + 1) = 4.0R
        Next
        Dim imported As New DataObj()
        imported.DataImportRawMatrix(raw, names, firstSourceRow:=12)
        Dim input = WindowsMultivariateWorkflowAdapter.Capture(MultivariateAnalysisKind.PCA, imported,
            {"row A", "row B", "row C", "row D", "row E"}, {"a", "a", "b", "b", "a"})
        Dim options As New MultivariatePcaOptions(False, False, True, False, 1D, CDec(retained), 80D)
        Dim model = WindowsMultivariateWorkflowAdapter.PreparePca(imported, input, options, 50, 0.000001R)
        Assert.AreEqual(retained, model.NoExtractComponents)
        Assert.AreEqual(rank, model.PlotComponentCount)
        Dim projection = MultivariateComponentProjectionPolicy.Pca(input, model, options, imported.FinalData)
        Dim deferred As New DeferredWorksheetWorkbook()
        Dim notice = WindowsMultivariateWorkflowAdapter.PlanPcaDrawings(deferred, projection, model)
        StringAssert.Contains(notice, "The Jacobi settings do not govern this fit.")
        Assert.AreEqual(rank < 2, notice.Contains("biplots require two resolved retained components"))
        Assert.AreEqual(rank < 3, notice.Contains("3D plots require three resolved retained components"))
        'Read the actual deferred queue without rewrapping its embedded Excel type in a test-assembly generic.
        Dim planned = DirectCast(GetType(DeferredWorksheetWorkbook).GetField("charts", BindingFlags.Instance Or BindingFlags.NonPublic).
            GetValue(deferred), Collections.IList)
        Assert.AreEqual(expectedCharts, planned.Count)

        Dim recording As New ReportBookCommands()
        Dim book = recording.Workbook()
        Assert.AreEqual(0, recording.State.Events.Count, "Planning performs no workbook operations.")
        For Each chart As Object In planned
            Dim draw = DirectCast(chart.GetType().GetProperty("Item2").GetValue(chart), System.Delegate)
            draw.DynamicInvoke(book)
        Next
        Assert.AreEqual(expectedCharts, recording.Charts.Count)
        Assert.IsTrue(recording.Charts.All(Function(chart) chart.Deletes = 0))
        LegacyInteropChartCommandTests.Bits(model.PercentExpl, recording.Charts(0).Series(0).Y)
        Assert.AreEqual(rank + 2, recording.Charts(0).Series(0).Y.Length, "Scree includes the entire spectrum.")
        Dim originCaption = "Constant A" & vbLf & "Constant B"
        If rank >= 2 Then
            For chartIndex = 2 To 5
                Dim chart = recording.Charts(chartIndex)
                Dim marker = chart.Series.Single(Function(series) series.Labels.ContainsValue(originCaption))
                Assert.AreEqual(CInt(InteropExcel.XlMarkerStyle.xlMarkerStyleCircle), marker.Marker)
                LegacyInteropChartCommandTests.Bits({0.0R}, marker.X)
                LegacyInteropChartCommandTests.Bits({0.0R}, marker.Y)
                Assert.IsTrue(chart.Series.Any(Function(series) series.Labels.ContainsValue("X") AndAlso series.X.Length = 2))
                Assert.IsTrue(chart.Series.Any(Function(series) series.Labels.ContainsValue("Y") AndAlso series.Y.Length = 2))
            Next
            Assert.IsTrue(recording.Charts(1).Series.Any(Function(series) series.Labels.ContainsValue("row C")))
        End If
        If rank = 3 Then
            Assert.IsTrue(recording.Charts(7).Series.Any(Function(series) series.Labels.ContainsValue(originCaption)))
            Assert.IsTrue(recording.Charts(7).Series.Any(Function(series) series.Labels.ContainsValue("Z")))
        End If
        For index = 0 To recording.Charts.Count - 1
            LegacyInteropChartCommandTests.Capture($"mv1-pca-rank-{rank}-retained-{retained}-{index}.txt", recording.Charts(index))
        Next

        If rank < 3 Then
            Dim unreachable As Func(Of Object) = Function()
                Assert.Fail("Unresolved 3D rendering must stop before creating a chart.")
                Return Nothing
            End Function
            graphics.PcaPlotExcel.LoadingPlot3DCaptured(model, unreachable)
            graphics.PcaPlotExcel.ScorePlot3DCaptured(model, unreachable)
        End If
        Assert.IsNull(AppGlobals.app)
    End Sub
End Class
