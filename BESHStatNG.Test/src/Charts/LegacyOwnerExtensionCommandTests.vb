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
Public Class LegacyOwnerExtensionCommandTests
    Private NotInheritable Class CapturedBook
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
                    Dim item As New LegacyInteropChartCommandTests.NativeCommands
                    Charts.Add(item) : Return Tuple.Create(True,DirectCast(item.Native(Of InteropExcel.Chart)(),Object))
                End If
                Return Tuple.Create(False,DirectCast(Nothing,Object))
            End Function
            Return DirectCast(New ChartDistributionAccessibilityTests.QqProxy(GetType(InteropExcel.Workbook),State).GetTransparentProxy(),InteropExcel.Workbook)
        End Function
    End Class

    <DataTestMethod><DataRow("contribution")><DataRow("correspondence")><DataRow("cluster")>
    Public Sub ActualEmbeddedChartGetterFailureRetiresNewShapeWithoutDeletingAnyChart(route As String)
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands,prior As New LegacyInteropChartCommandTests.NativeCommands
        Dim shapeDeletes=0,chartDeletes=0,getters=0
        commands.ObserveCommand=Sub(kind,callInfo)
            Dim name=DirectCast(callInfo.MethodBase,MethodInfo).Name
            If kind Is GetType(InteropExcel.Shape) AndAlso name="get_Chart" Then
                getters+=1 : Throw New InvalidOperationException("synthetic allocated shape Chart getter failure")
            End If
            If name="Delete" Then
                If kind Is GetType(InteropExcel.Shape) Then shapeDeletes+=1
                If kind Is GetType(InteropExcel.Chart) Then chartDeletes+=1
            End If
        End Sub
        Dim worksheet=commands.Native(Of InteropExcel.Worksheet)()
        Assert.ThrowsException(Of InvalidOperationException)(Sub()
            Select Case route
                Case "contribution" : graphics.CorrespondenceAnalysisPlotExcel.ContributionPlot(MultivariateGeometryCases.CaModel(3),0,True,worksheet)
                Case "correspondence" : graphics.CorrespondenceAnalysisPlotExcel.CorrespondencePlot(MultivariateGeometryCases.CaModel(3),worksheet)
                Case "cluster" : graphics.ClusterAnalysisPlotExcel.CreateExcelChart(MultivariateGeometryCases.Layout(2),ws:=worksheet)
            End Select
        End Sub)
        Assert.AreEqual(1,commands.Allocations) : Assert.AreEqual(1,getters)
        Assert.AreEqual(1,shapeDeletes) : Assert.AreEqual(0,chartDeletes)
        Assert.AreEqual(1,commands.Deletes) : Assert.AreEqual(0,prior.Deletes)
        LegacyInteropChartCommandTests.Capture("embedded-get-chart-fault-" & route & ".txt",commands)
        Assert.IsNull(AppGlobals.app)
    End Sub

    <DataTestMethod><DataRow(False,"axis")><DataRow(False,"title")><DataRow(True,"axis")><DataRow(True,"title")>
    Public Sub ActualCaMandatoryCaptionFailureUsesOnlyCapturedNewChart(embedded As Boolean,stage As String)
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands,prior As New LegacyInteropChartCommandTests.NativeCommands,creates=0
        Dim expected As New InvalidOperationException("synthetic CA " & stage & " setter failure")
        commands.ObserveCommand=Sub(kind,callInfo)
            If DirectCast(callInfo.MethodBase,MethodInfo).Name="set_Text" AndAlso kind Is If(stage="axis",GetType(InteropExcel.AxisTitle),GetType(InteropExcel.ChartTitle)) Then Throw expected
        End Sub
        Dim actual=Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.CorrespondenceAnalysisPlotExcel.CorrespondencePlotCaptured(MultivariateGeometryCases.CaModel(3),Function()
            creates+=1 : Return commands.Native(Of InteropExcel.Chart)()
        End Function,If(embedded,commands.Native(Of InteropExcel.Worksheet)(),Nothing)))
        Assert.AreSame(expected,actual)
        Assert.AreEqual(If(embedded,0,1),creates)
        Assert.AreEqual(If(embedded,1,0),commands.Allocations)
        Assert.AreEqual(1,commands.Deletes) : Assert.AreEqual(0,prior.Deletes)
        Assert.IsNull(AppGlobals.app)
    End Sub

    <DataTestMethod><DataRow("en-US", "p = 0.0513")><DataRow("sk-SK", "p = 0,0513")>
    Public Sub ActualScatterMatrixRendersTwoSidedPearsonLabels(language As String, expectedLabel As String)
        Dim original = Globalization.CultureInfo.CurrentCulture
        Try
            Globalization.CultureInfo.CurrentCulture = Globalization.CultureInfo.GetCultureInfo(language)
            Dim data(,) As Double = {{1, 2, 1}, {2, 4, -1}, {3, 4, -1}, {4, 6, 1}}
            Dim labels = MatrixLabels(data, {"X", "Y", "Z"})
            Dim actualCore = ScatterMatrixSeriesCore.Correlations(data)
            Dim actual = labels(4)
            Dim evidence = Environment.GetEnvironmentVariable("BESH_GC_EVIDENCE")
            Console.WriteLine(FormattableString.Invariant($"GC1 Windows {language}, p={actualCore(1, 0):R}, label={actual}"))
            If Not String.IsNullOrEmpty(evidence) Then
                Dim folder = IO.Path.Combine(evidence, "GC1")
                IO.Directory.CreateDirectory(folder)
                IO.File.WriteAllLines(IO.Path.Combine(folder, "windows-matrix-" & language & ".txt"),
                    {FormattableString.Invariant($"Core p = {actualCore(1, 0):R}"),
                    "Expected " & expectedLabel,
                    "Captured labels from Excel DataLabel.Text assignments",
                    String.Join(Environment.NewLine, labels.OrderBy(Function(pair) pair.Key).
                        Select(Function(pair) FormattableString.Invariant($"{pair.Key} {pair.Value}")))})
            End If
            Assert.AreEqual(expectedLabel, actual)
            Assert.AreEqual(If(language = "sk-SK", "r = 0,95", "r = 0.95"), labels(2))
            Assert.AreEqual(If(language = "sk-SK", "p = 1,0000", "p = 1.0000"), labels(7))
            Assert.AreEqual(If(language = "sk-SK", "p = 1,0000", "p = 1.0000"), labels(8))
            Assert.IsFalse(labels.ContainsKey(1))
            Assert.IsFalse(labels.ContainsKey(5))
            Assert.IsFalse(labels.ContainsKey(9))

            Const delta As Double = 1.0R / 4096.0R
            Dim nearLabels = MatrixLabels(New Double(,) {{1, 1}, {2, 2 + delta}, {3, 3 - delta}, {4, 4}}, {"X", "Near"})
            Dim small = nearLabels(3).Substring(4)
            StringAssert.Contains(small, "E")
            Assert.IsTrue(Double.Parse(small, Globalization.NumberStyles.Float, Globalization.CultureInfo.CurrentCulture) > 0)

            Dim two = MatrixLabels(New Double(,) {{1, 4}, {2, 2}}, {"X", "Y"})
            Assert.AreEqual("p = —", two(3))
            Dim hidden = MatrixLabels(data, {"X", "Y", "Z"}, False)
            Assert.AreEqual(0, hidden.Count)
        Finally
            Globalization.CultureInfo.CurrentCulture = original
        End Try
    End Sub

    Private Shared Function MatrixLabels(data As Double(,), names As String(),
                                         Optional showCorrelation As Boolean = True) As Dictionary(Of Integer, String)
        Dim matrix As New graphics.ScatterPlotMatrix(data, names, Nothing)
        matrix.settingInputs(showCorrelation, False)
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands
        matrix.ComputeCaptured(Nothing, Function() commands.Native(Of InteropExcel.Chart)())
        Dim statistical = commands.Series.SingleOrDefault(Function(series) series.Name = "Correlation Coefficient")
        Assert.IsNotNull(commands.Series.SingleOrDefault(Function(series) series.Name = names(0) & " vs " & names(1)))
        Assert.AreEqual(0, commands.Deletes)
        Return If(statistical Is Nothing, New Dictionary(Of Integer, String), statistical.Labels)
    End Function

    <DataTestMethod><DataRow(False,False)><DataRow(False,True)><DataRow(True,True)>
    Public Sub ActualScatterMatrixPreservesCorePanelsAndRequiredDomainFailureOwnership(provided As Boolean,domainFault As Boolean)
        Dim data=New Double(,){{1,4},{2,2},{5,8}},names=New String(){"A","B"}
        Dim matrix As New graphics.ScatterPlotMatrix(data,names,Nothing),commands As New LegacyInteropChartCommandTests.NativeCommands,prior As New LegacyInteropChartCommandTests.NativeCommands,creates=0
        commands.ObserveCommand=Sub(kind,callInfo)
            If domainFault AndAlso kind Is GetType(InteropExcel.Axis) AndAlso DirectCast(callInfo.MethodBase,MethodInfo).Name="set_MinimumScale" Then Throw New InvalidOperationException("synthetic matrix domain failure")
        End Sub
        Dim run As Action=Sub() matrix.ComputeCaptured(If(provided,commands.Native(Of InteropExcel.Chart)(),Nothing),Function()
            creates+=1 : Return commands.Native(Of InteropExcel.Chart)()
        End Function)
        If domainFault Then
            Assert.ThrowsException(Of InvalidOperationException)(run)
            Assert.AreEqual(If(provided,0,1),commands.Deletes)
        Else
            run()
            Dim expected=ScatterMatrixDataCore.Normalize(data,.1).Values,series=commands.Series.Single(Function(item) item.Name="A vs B")
            LegacyInteropChartCommandTests.Bits(ScatterMatrixSeriesCore.PanelValues(expected,0),series.X)
            LegacyInteropChartCommandTests.Bits(ScatterMatrixSeriesCore.PanelValues(expected,1),series.Y)
            Assert.AreEqual(0.0R,commands.AxisValues("-1:set_MinimumScale")) : Assert.AreEqual(1.0R,commands.AxisValues("-1:set_MaximumScale"))
            Assert.AreEqual(0.0R,commands.AxisValues("-2:set_MinimumScale")) : Assert.AreEqual(1.0R,commands.AxisValues("-2:set_MaximumScale"))
            Assert.AreEqual(0,commands.Deletes)
        End If
        Dim firstDomain=commands.Events.FindIndex(Function(item) item.EndsWith(".set_MinimumScale",StringComparison.Ordinal))
        Dim lastData=commands.Events.FindLastIndex(Function(item) item.EndsWith(".set_Values",StringComparison.Ordinal))
        Assert.IsTrue(lastData>=0 AndAlso firstDomain>lastData,"Actual panel series must bind before required coordinate domains, including the failing domain attempt.")
        Dim storedPanel=commands.Series.Single(Function(item) item.Name="A vs B"),normalized=ScatterMatrixDataCore.Normalize(data,.1).Values
        LegacyInteropChartCommandTests.Bits(ScatterMatrixSeriesCore.PanelValues(normalized,0),storedPanel.X)
        LegacyInteropChartCommandTests.Bits(ScatterMatrixSeriesCore.PanelValues(normalized,1),storedPanel.Y)
        Assert.AreEqual(If(provided,0,1),creates) : Assert.AreEqual(0,prior.Deletes)
        LegacyInteropChartCommandTests.Capture("matrix-owner-domain-" & provided & "-" & domainFault & ".txt",commands)
        Assert.IsNull(AppGlobals.app)
    End Sub

    <DataTestMethod><DataRow(False,"axis")><DataRow(True,"axis")><DataRow(False,"label")><DataRow(True,"label")>
    Public Sub ActualXyzRequiredDomainAndCoordinateLabelFailuresPreserveBorrowedFigure(provided As Boolean,stage As String)
        Dim x=New Double(){1,2,4},y=New Double(){3,1,7},z=New Double(){2,8,5},xyz As New graphics.XYZscatter
        xyz.dataInputs(x,y,z) : xyz.ChartName="Synthetic XYZ"
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands,prior As New LegacyInteropChartCommandTests.NativeCommands,creates=0
        commands.ObserveCommand=Sub(kind,callInfo)
            Dim name=DirectCast(callInfo.MethodBase,MethodInfo).Name
            If (stage="axis" AndAlso kind Is GetType(InteropExcel.Axis) AndAlso name="set_MinimumScale") OrElse
                (stage="label" AndAlso kind Is GetType(InteropExcel.DataLabel) AndAlso name="set_Text") Then Throw New InvalidOperationException("synthetic XYZ " & stage & " failure")
        End Sub
        Assert.ThrowsException(Of InvalidOperationException)(Sub() xyz.DrawCaptured(If(provided,commands.Native(Of InteropExcel.Chart)(),Nothing),Function()
            creates+=1 : Return commands.Native(Of InteropExcel.Chart)()
        End Function))
        Assert.AreEqual(If(provided,0,1),creates) : Assert.AreEqual(If(provided,0,1),commands.Deletes)
        Assert.AreEqual(0,prior.Deletes)
        CollectionAssert.AreEqual(New Double(){1,2,4},x) : CollectionAssert.AreEqual(New Double(){3,1,7},y) : CollectionAssert.AreEqual(New Double(){2,8,5},z)
        Assert.IsNull(AppGlobals.app)
    End Sub

    <TestMethod>
    Public Sub ActualXyzReturnsFactoryIdentityAndConsumesExactCoreProjection()
        Dim x=New Double(){1,2,4},y=New Double(){3,1,7},z=New Double(){2,8,5},xyz As New graphics.XYZscatter
        xyz.dataInputs(x,y,z) : xyz.ChartName="Synthetic XYZ"
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands,chart=commands.Native(Of InteropExcel.Chart)(),creates=0
        Assert.AreSame(chart,xyz.DrawCaptured(Nothing,Function()
            creates+=1 : Return chart
        End Function))
        Dim expectedX(2),expectedY(2) As Double,context=xyz.ProjectionContext()
        For i=0 To 2
            context.ProjectRawPoint(x(i),y(i),z(i),expectedX(i),expectedY(i))
        Next
        Dim series=commands.Series.Single(Function(item) item.Name="Data")
        LegacyInteropChartCommandTests.Bits(expectedX,series.X) : LegacyInteropChartCommandTests.Bits(expectedY,series.Y)
        Assert.AreEqual(1,creates) : Assert.AreEqual(0,commands.Deletes)
        LegacyInteropChartCommandTests.Capture("xyz-same-created-chart-core-projection.txt",commands)
        Assert.IsNull(AppGlobals.app)
    End Sub

    <TestMethod>
    Public Sub SharedCorrespondenceDispatcherKeepsFiveSimpleCaIntentsInCapturedWorkbook()
        Dim model=MultivariateGeometryCases.CaModel(3)
        Dim input=MultivariateCorrespondenceInputPolicy.Labelled(3,5,{"row","C1","C2","C3","C4"},{101,103,109},model.rowNames)
        Dim projection=MultivariateComponentProjectionPolicy.SimpleCa(input,model,New Integer(2,3){})
        Dim report As New CapturedBook,wrongActive As New CapturedBook,unused=wrongActive.Workbook()
        WindowsMultivariateWorkflowAdapter.RenderMcaCaptured(projection,model,report.Workbook())
        Assert.AreEqual(5,report.Charts.Count) : Assert.AreEqual(0,wrongActive.Charts.Count) : Assert.AreEqual(0,wrongActive.State.Events.Count)
        LegacyInteropChartCommandTests.Bits(MultivariatePlotGeometry.Contribution(model,0,True),report.Charts(0).Series(0).Y)
        Dim columns=MultivariateChartPresentation.CorrespondenceSeries(model,False)
        LegacyInteropChartCommandTests.Bits(columns.XValues,report.Charts(4).Series(0).X)
        LegacyInteropChartCommandTests.Bits(columns.YValues,report.Charts(4).Series(0).Y)
        Assert.IsTrue(report.Charts.All(Function(chart) chart.Deletes=0))
        Assert.IsNull(AppGlobals.app)
    End Sub

    <TestMethod>
    Public Sub ActualFactorAdapterKeepsAllThreePlotsInCapturedReportWorkbook()
        Dim data=MultivariateConversionFixture.FactorData(),input=MultivariateConversionFixture.Input(MultivariateAnalysisKind.Factor,data),options=MultivariateConversionFixture.FactorOptions(0)
        options.RetentionValue=3
        Dim model As New FactorAnalysis,request As New MultivariateFactorRequest(input,options)
        model.dataInputs(data,input.SourceRowIds,input.VariableNames) : request.Configure(model) : model.Calculate()
        Dim projection=MultivariateFactorProjectionPolicy.Project(request,model),report As New CapturedBook,wrongActive As New CapturedBook,unused=wrongActive.Workbook()
        WindowsMultivariateWorkflowAdapter.RenderFactorProjectionCaptured(projection,model,report.Workbook())
        Assert.AreEqual(3,model.NumberOfFactors) : Assert.AreEqual(3,report.Charts.Count)
        Assert.AreEqual(0,wrongActive.Charts.Count) : Assert.AreEqual(0,wrongActive.State.Events.Count)
        LegacyInteropChartCommandTests.Bits(MultivariatePlotGeometry.InitialFactorPercent(model.InitialEigenvalues,model.WorkingMatrix),report.Charts(0).Series(0).Y)
        Assert.IsTrue(report.Charts.All(Function(chart) chart.Deletes=0))
        Assert.IsNull(AppGlobals.app)
    End Sub

    <TestMethod>
    Public Sub ActualMcaProjectionKeepsThreeChartsAndSuppressesRowPointsInCapturedWorkbook()
        Dim data=MultivariateOutputFixture.McaData(5),model As New CA
        Dim input=WindowsMultivariateWorkflowAdapter.Capture(MultivariateAnalysisKind.MCA,data)
        model.DataMultiple(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2strArray(data.FinalData),input.VariableNames)
        model.Calculate()
        Assert.IsTrue(model.FactorCount>=2,"Accepted nonconstant three-variable fixture must supply both actual displayed MCA axes.")
        Dim projection=MultivariateComponentProjectionPolicy.Mca(New MultivariateMcaTransformIntent(input,True),model,data.FinalData)
        Dim report As New CapturedBook,wrongActive As New CapturedBook,unused=wrongActive.Workbook()
        WindowsMultivariateWorkflowAdapter.RenderMcaCaptured(projection,model,report.Workbook())
        Assert.IsTrue(model.IsMultiple)
        Assert.AreEqual(3,report.Charts.Count) : Assert.AreEqual(0,wrongActive.Charts.Count) : Assert.AreEqual(0,wrongActive.State.Events.Count)
        Dim coordinate=report.Charts(0),columns=MultivariateChartPresentation.CorrespondenceSeries(model,False)
        LegacyInteropChartCommandTests.Bits(columns.XValues,coordinate.Series(0).X)
        LegacyInteropChartCommandTests.Bits(columns.YValues,coordinate.Series(0).Y)
        Assert.AreEqual(1,coordinate.Series.Where(Function(series) series.Marker>0).Count(),"Actual MCA hides row coordinates and plots category points only.")
        LegacyInteropChartCommandTests.Bits(MultivariatePlotGeometry.Contribution(model,0,False),report.Charts(1).Series(0).Y)
        LegacyInteropChartCommandTests.Bits(MultivariatePlotGeometry.Contribution(model,1,False),report.Charts(2).Series(0).Y)
        For i=0 To report.Charts.Count-1
            LegacyInteropChartCommandTests.Capture("mca-captured-report-chart-" & i & ".txt",report.Charts(i))
        Next
        Assert.IsTrue(report.Charts.All(Function(chart) chart.Deletes=0))
        Assert.IsNull(AppGlobals.app)
    End Sub

    <DataTestMethod><DataRow(True, False)><DataRow(True, True)><DataRow(False, False)>
    Public Sub NativeMcaAdmissionAndDeferredWorkbookPreserveInputsAndDuplicateOwnership(hasHeader As Boolean, duplicates As Boolean)
        Dim fixtures As New List(Of Object())()
        If hasHeader Then fixtures.Add(New Object() {"duplicate", If(duplicates, CObj("duplicate"), Nothing)})
        fixtures.AddRange({
            New Object() {"No", "No"}, New Object() {"No", "No"}, New Object() {"No", "Yes"},
            New Object() {"  ", "Yes"}, New Object() {"Yes", "No"}, New Object() {"Yes", "Yes"}, New Object() {"Yes", "Yes"}})
        Dim raw(fixtures.Count - 1, 1) As Object
        For row = 0 To fixtures.Count - 1
            raw(row, 0) = fixtures(row)(0)
            raw(row, 1) = fixtures(row)(1)
        Next
        Dim names = If(duplicates, {"duplicate", "duplicate"}, {"first", "second"})
        Dim table = CoreDataTable.FromObjectMatrix(raw, names, firstSourceRow:=17)
        Dim reads As Integer = 0
        Dim operation As New WindowsImportOperation(1,
            Function(index)
                reads += 1
                Return table
            End Function, Nothing)
        Dim data As New DataObj
        WindowsMultivariateWorkflowAdapter.ImportMca(operation, data, hasHeader)
        Assert.AreEqual(1, reads)
        Dim first = If(hasHeader, 18, 17)
        Dim expectedRows = {first, first + 1, first + 2, first + 4, first + 5, first + 6}
        CollectionAssert.AreEqual(expectedRows, data.RowIds)

        Dim projection As MultivariateComponentProjection = Nothing
        Dim model = WindowsMultivariateWorkflowAdapter.PrepareMca(data, hasHeader, {"H", "D"}, projection)
        CollectionAssert.AreEqual(expectedRows, projection.Input.SourceRowIds)
        Dim categories = projection.Axis(MultivariateSemanticAxis.Categories).Items
        CollectionAssert.AreEqual({"H", "H", "D", "D"}, categories.Select(Function(item) item.SourceKey).ToArray())
        Assert.IsTrue(categories.All(Function(item) item.State = MultivariateMappingState.Known))
        Assert.AreEqual(2.0R / 3.0R, model.Eigenvalues(0), 0.000000000001R)
        Assert.AreEqual(1.0R / 3.0R, model.Eigenvalues(1), 0.000000000001R)

        Dim deferred As New DeferredWorksheetWorkbook
        Dim writer = deferred.Add("Data")
        WindowsMultivariateWorkflowAdapter.WriteMcaData(writer, data.FinalData, model, projection)
        Dim blocks = writer.Blocks
        CollectionAssert.AreEqual(expectedRows, blocks(1).Model.Values.Cast(Of Integer)().ToArray())
        CollectionAssert.AreEqual(model.BurtVarNames, blocks(5).Model.Values.Cast(Of String)().ToArray())
        CollectionAssert.AreEqual(model.ColumNames, blocks(6).Model.Values.Cast(Of String)().ToArray())
        CollectionAssert.AreEqual(model.DesignMatrix.Cast(Of Integer)().ToArray(), blocks(7).Model.Values.Cast(Of Integer)().ToArray())
        WindowsMultivariateWorkflowAdapter.PlanMcaDrawings(deferred, projection, model)
        Dim field = GetType(DeferredWorksheetWorkbook).GetField("charts", BindingFlags.Instance Or BindingFlags.NonPublic)
        'The production queue embeds Excel interop types in its delegate signatures.
        Dim commands = DirectCast(field.GetValue(deferred), Collections.IList)
        Dim namesInOrder = commands.Cast(Of Object)().Select(
            Function(item) CStr(item.GetType().GetProperty("Item1").GetValue(item))).ToArray()
        CollectionAssert.AreEqual({"Correspondence", "Contribution", "Contribution"}, namesInOrder)
        Dim capture As New CapturedBook
        Dim book = capture.Workbook()
        Assert.AreEqual(0, capture.State.Events.Count, "Planning performs no workbook operations.")
        For Each item As Object In commands
            Dim draw = DirectCast(item.GetType().GetProperty("Item2").GetValue(item), System.Delegate)
            draw.DynamicInvoke(book)
        Next
        Assert.AreEqual(3, capture.Charts.Count)
        Assert.AreEqual(1, capture.Charts(0).Series.Where(Function(series) series.Marker > 0).Count())
        LegacyInteropChartCommandTests.Bits(model.ColFactors(0), capture.Charts(0).Series(0).X)
        LegacyInteropChartCommandTests.Bits(model.ColFactors(1), capture.Charts(0).Series(0).Y)
        LegacyInteropChartCommandTests.Bits(model.ColContribution(0), capture.Charts(1).Series(0).Y)
        LegacyInteropChartCommandTests.Bits(model.ColContribution(1), capture.Charts(2).Series(0).Y)
        For index = 0 To capture.Charts.Count - 1
            LegacyInteropChartCommandTests.Capture("mca-source-projection-" & hasHeader & "-" & duplicates & "-" & index & ".txt", capture.Charts(index))
        Next
    End Sub

    Private Shared Function ExactResultTables(tables As IEnumerable(Of ResultTable)) As String()
        Dim cells As New List(Of String)
        For Each table In tables
            Dim prepared=table.ToOutputModel(),values=prepared.Values
            cells.Add("table:" & prepared.TitleRows & ":" & prepared.HeaderTopRows & ":" & prepared.HeaderLeftColumns & ":" & prepared.FooterRows & ":" & values.GetLength(0) & ":" & values.GetLength(1))
            cells.Add("pcols:" & String.Join(",",prepared.PvalueColumns))
            For Each address In prepared.PvalueCells
                cells.Add("pcell:" & address.BodyRow & ":" & address.BodyColumn)
            Next
            For Each value As Object In values
                If value Is Nothing Then
                    cells.Add("Nothing")
                ElseIf TypeOf value Is Double Then
                    cells.Add("Double:" & BitConverter.DoubleToInt64Bits(CDbl(value)).ToString("X16",Globalization.CultureInfo.InvariantCulture))
                Else
                    cells.Add(value.GetType().FullName & ":" & Convert.ToString(value,Globalization.CultureInfo.InvariantCulture))
                End If
            Next
        Next
        Return cells.ToArray()
    End Function

    Private Shared Function ExactDoubleArrays(ParamArray values As Array()) As String()
        Dim cells As New List(Of String)
        For Each value In values
            cells.Add(value.GetType().FullName & ":" & String.Join(",",Enumerable.Range(0,value.Rank).Select(Function(axis) value.GetLength(axis))))
            For Each number As Double In value
                cells.Add(BitConverter.DoubleToInt64Bits(number).ToString("X16",Globalization.CultureInfo.InvariantCulture))
            Next
        Next
        Return cells.ToArray()
    End Function

    <TestMethod>
    Public Sub ActualConstantMcaRetainsFiniteFirstContributionAndReportsTwoUnavailableViewsWithoutChangingResults()
        Dim data = MultivariateOutputFixture.McaData(0), projection As MultivariateComponentProjection = Nothing
        Dim model = WindowsMultivariateWorkflowAdapter.PrepareMca(data, False, Nothing, projection)
        Assert.IsTrue(model.IsMultiple) : Assert.AreEqual(1,model.FactorCount)
        Assert.AreEqual(0, model.ResolvedFactorCount)
        Assert.AreEqual(0.0R, model.Eigenvalues.Single())
        Dim originalNumbers=ExactDoubleArrays(model.RowFactors(0),model.ColFactors(0),model.Percents,model.Eigenvalues,model.ColContribution(0))
        Dim reports = projection.ToReport(CorrespondenceReport.CoreResultTables(model, "N/A")).LegacyTables()
        Dim originalCount = reports.Count, originalTables = ExactResultTables(reports)
        Assert.AreEqual("N/A", CStr(reports(1).ToOutputModel().Values(2, 2)))
        Assert.AreEqual("N/A", CStr(reports(3).ToOutputModel().Values(2, 4)))
        Dim expectedWarnings=New String(){
            "Correspondence map unavailable: total inertia is zero.",
            "Column contribution axis 1 unavailable: total inertia is zero.",
            "Column contribution axis 2 unavailable: total inertia is zero."}
        Dim reportWarnings=WindowsMultivariateWorkflowAdapter.AppendCorrespondenceChartWarnings(projection,model,reports)
        CollectionAssert.AreEqual(expectedWarnings,reportWarnings.ToArray())
        Assert.AreEqual(originalCount + 3, reports.Count, "Each unavailable view is an explicit additional warning table.")
        CollectionAssert.AreEqual(originalTables,ExactResultTables(reports.Take(originalCount)),"Every original statistical/report cell and formatting field remains exact.")
        For i = 0 To 2
            Dim warningCells=reports(originalCount+i).ToOutputModel().Values.Cast(Of Object)().OfType(Of String)().ToArray()
            CollectionAssert.Contains(warningCells,"Correspondence chart unavailable")
            CollectionAssert.Contains(warningCells,expectedWarnings(i) & " Statistical tables and other available charts are retained.")
        Next
        Dim report As New CapturedBook,wrongActive As New CapturedBook,unused=wrongActive.Workbook()
        Dim chartWarnings=WindowsMultivariateWorkflowAdapter.RenderMcaCaptured(projection,model,report.Workbook())
        CollectionAssert.AreEqual(expectedWarnings,chartWarnings.ToArray())
        Assert.AreEqual(0, report.Charts.Count, "A rank-zero fit creates no chart.")
        Dim deferred As New DeferredWorksheetWorkbook()
        WindowsMultivariateWorkflowAdapter.PlanMcaDrawings(deferred, projection, model)
        Dim field = GetType(DeferredWorksheetWorkbook).GetField("charts", BindingFlags.Instance Or BindingFlags.NonPublic)
        Assert.AreEqual(0, DirectCast(field.GetValue(deferred), Collections.IList).Count)
        Assert.AreEqual(0, wrongActive.Charts.Count) : Assert.AreEqual(0, wrongActive.State.Events.Count)
        CollectionAssert.AreEqual(originalNumbers,ExactDoubleArrays(model.RowFactors(0),model.ColFactors(0),model.Percents,model.Eigenvalues,model.ColContribution(0)))
        CollectionAssert.AreEqual(originalTables,ExactResultTables(reports.Take(originalCount)))
        Console.WriteLine("MCA_UNAVAILABLE_VIEWS|" & String.Join("|",chartWarnings))
        Assert.IsNull(AppGlobals.app)
    End Sub
End Class
