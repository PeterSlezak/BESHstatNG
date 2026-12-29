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

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub PcaNativeScoreAndBiplotBindEachRetainedObservationOnce(biplot As Boolean)
        Dim model As New PCA()
        model.dataInputs(New Double(,) {{-100, -1}, {-100, 1}, {100, -1}, {100, 1}},
                         {12, 14, 17, 21}, {"X", "Y"})
        model.settingsInputs(100, 0.000001R, "Covariance")
        model.Calculate("Fixed", 2)
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands
        Dim chart = commands.Native(Of InteropExcel.Chart)()
        Dim labels = New String() {"same", "row 14", "same", "row 21"}
        Dim groups = New String() {"A", "a", "A", "a"}
        Dim x As Double(), y As Double()
        If biplot Then
            graphics.PcaPlotExcel.BiplotCaptured(model, Function() chart, 0.5R, labels, groups)
            Dim geometry = MultivariatePlotGeometry.Biplot(model.ReducedDataset, model.GetLoadings(), model.Eigenvalues,
                model.ObservationCount, model.VariableCount, 0.5R)
            x = geometry.ScoreX
            y = geometry.ScoreY
            Assert.AreEqual(model.VariableCount + 4, commands.Series.Count)
            LegacyInteropChartCommandTests.Bits({0.0R, geometry.LoadingX(0)}, commands.Series(2).X)
            LegacyInteropChartCommandTests.Bits({0.0R, geometry.LoadingY(0)}, commands.Series(2).Y)
        Else
            graphics.PcaPlotExcel.ScorePlot2DCaptured(model, Function() chart, labels, groups)
            x = MultivariatePlotGeometry.Column(model.ReducedDataset, 0)
            y = MultivariatePlotGeometry.Column(model.ReducedDataset, 1)
            Assert.AreEqual(4, commands.Series.Count)
        End If
        Dim series = commands.Series.Take(2).ToArray()
        Console.WriteLine("Native observation bindings " &
            String.Join(", ", series.Select(Function(s) s.Name & "=" & s.X.Length)) &
            ", total " & series.Sum(Function(s) s.X.Length))
        CollectionAssert.AreEqual({"A", "a"}, series.Select(Function(s) s.Name).ToArray())
        Assert.AreEqual(4, series.Sum(Function(s) s.X.Length))
        Dim partitions = {New Integer() {0, 2}, New Integer() {1, 3}}
        For i = 0 To partitions.Length - 1
            LegacyInteropChartCommandTests.Bits(partitions(i).Select(Function(row) x(row)).ToArray(), series(i).X)
            LegacyInteropChartCommandTests.Bits(partitions(i).Select(Function(row) y(row)).ToArray(), series(i).Y)
            CollectionAssert.AreEqual(partitions(i).Select(Function(row) labels(row)).ToArray(),
                series(i).Labels.OrderBy(Function(entry) entry.Key).Select(Function(entry) entry.Value).ToArray())
        Next
        Assert.AreEqual(0, commands.Deletes)
    End Sub

    <TestMethod>
    Public Sub PcaAuthorizedTypedGroupingKeepsDuplicateCaptionsInDistinctDeferredSeries()
        Dim rowIds = {12, 14, 17, 21, 24}
        Dim groupCells As New Dictionary(Of Integer, Object) From {{12, 1.0R}, {14, "1"}, {17, Nothing}, {21, 1.0R}, {24, "1"}}
        Dim rowsRead As New List(Of Integer)
        Dim checks = 0
        Dim groups = Ui11PCA.ReadPcaGroups(rowIds, 8, Sub() checks += 1,
            Function(row, column)
                Assert.AreEqual(8, column)
                rowsRead.Add(row)
                Return groupCells(row)
            End Function)
        CollectionAssert.AreEqual(rowIds, rowsRead.ToArray())
        Assert.AreEqual(rowIds.Length + 2, checks)
        CollectionAssert.AreEqual({"1", "1", "(missing)", "1", "1"}, groups.Labels)
        CollectionAssert.AreEqual({"N:1", "T:1:1", "M", "N:1", "T:1:1"}, groups.Keys)

        Dim matrix = New Double(,) {{-10, -1}, {-10, 1}, {0, 0}, {10, -1}, {10, 1}}
        Dim original = New Object(,) {{-10, -1}, {-10, 1}, {0, 0}, {10, -1}, {10, 1}}
        Dim labels = {"duplicate", "row 14", "row 17", "duplicate", "row 24"}
        Dim intent As New MultivariateInputIntent(MultivariateAnalysisKind.PCA, 5, 2, {"X", "Y"}, rowIds, labels, groups.Labels)
        Dim options As New MultivariatePcaOptions(False, False, True, False, 1D, 2D, 80D)
        Dim model As New PCA()
        model.dataInputs(matrix, rowIds, intent.VariableNames)
        options.Configure(model, 100, 0.000001R)
        model.Calculate(options.CoreRetention, options.Value)
        Dim deferred As New DeferredWorksheetWorkbook()
        Dim projection = MultivariateComponentProjectionPolicy.Pca(intent, model, options, original)
        WindowsMultivariateWorkflowAdapter.PlanPcaDrawings(deferred, projection, model, groups.Keys)
        groups.Keys(0) = groups.Keys(1)
        Dim planned = DirectCast(GetType(DeferredWorksheetWorkbook).GetField("charts", BindingFlags.Instance Or BindingFlags.NonPublic).
                                 GetValue(deferred), Collections.IList)
        Dim score = planned.Cast(Of Object)().Single(Function(command) String.Equals(
            CStr(command.GetType().GetProperty("Item1").GetValue(command)), "Scores2D", StringComparison.Ordinal))
        Dim drawing = DirectCast(score.GetType().GetProperty("Item2").GetValue(score), System.Delegate)
        Dim recorder As New ReportBookCommands
        drawing.DynamicInvoke(recorder.Workbook())
        Dim commands = recorder.Charts.Single()
        Dim series = commands.Series.Take(3).ToArray()
        CollectionAssert.AreEqual({"1", "1", "(missing)"}, series.Select(Function(s) s.Name).ToArray())
        Dim expectedRows = {New Integer() {0, 3}, New Integer() {1, 4}, New Integer() {2}}
        Dim x = MultivariatePlotGeometry.Column(model.ReducedDataset, 0)
        Dim y = MultivariatePlotGeometry.Column(model.ReducedDataset, 1)
        For i = 0 To expectedRows.Length - 1
            LegacyInteropChartCommandTests.Bits(expectedRows(i).Select(Function(row) x(row)).ToArray(), series(i).X)
            LegacyInteropChartCommandTests.Bits(expectedRows(i).Select(Function(row) y(row)).ToArray(), series(i).Y)
            CollectionAssert.AreEqual(expectedRows(i).Select(Function(row) labels(row)).ToArray(),
                series(i).Labels.OrderBy(Function(entry) entry.Key).Select(Function(entry) entry.Value).ToArray())
        Next
        Assert.AreEqual(0, commands.Deletes)
    End Sub

    <TestMethod>
    Public Sub PcaThreeDimensionalGroupingKeepsEachProjectedPointAndLabelOnce()
        AssertPcaThreeDimensionalGrouping(
            New Double(,) {{-2, -1.2, -0.6}, {-2, 1.2, 0.6}, {2, -1.2, 0.6}, {2, 1.2, -0.6}},
            {12, 14, 17, 21}, {"row 12", "same", "row 17", "same"}, {4.0, 2.4, 1.2})
    End Sub

    <TestMethod>
    Public Sub PcaThreeDimensionalUnscaledGroupingKeepsEachProjectedPointAndLabelOnce()
        AssertPcaThreeDimensionalGrouping(
            New Double(,) {{-100, -1, -10}, {-100, 1, 10}, {100, -1, 10}, {100, 1, -10}},
            {2, 3, 4, 5}, {"dup", "dup", "Žilina", "001"}, {200.0, 20, 2},
            {New Double() {-80, -40, 0, 40, 80}, New Double() {-8, -4, 0, 4, 8}, New Double() {-0.8, -0.4, 0, 0.4, 0.8}})
    End Sub

    Private Shared Sub AssertPcaThreeDimensionalGrouping(input As Double(,), rowIds As Integer(), labels As String(),
                                                         expectedSpans As Double(), Optional expectedTicks As Double()() = Nothing)
        Dim model As New PCA()
        model.dataInputs(input, rowIds, {"X", "Y", "Z"})
        model.settingsInputs(100, 0.000001R, "Covariance")
        model.Calculate("Fixed", 3)
        Assert.AreEqual(3, model.PlotComponentCount)
        CollectionAssert.AreEqual(rowIds, model.RowIds)
        For axis As Integer = 0 To 2
            Dim column = MultivariatePlotGeometry.Column(model.ReducedDataset, axis)
            Assert.AreEqual(expectedSpans(axis), column.Max() - column.Min(), 1.0E-12)
        Next
        Dim whole As New LegacyInteropChartCommandTests.NativeCommands
        Dim grouped As New LegacyInteropChartCommandTests.NativeCommands
        Dim wholeChart = whole.Native(Of InteropExcel.Chart)()
        Dim groupedChart = grouped.Native(Of InteropExcel.Chart)()
        graphics.PcaPlotExcel.ScorePlot3DCaptured(model, Function() wholeChart, labels)
        graphics.PcaPlotExcel.ScorePlot3DCaptured(model, Function() groupedChart, labels, {"A", "a", "A", "a"})
        Dim data = whole.Series.Single(Function(series) String.Equals(series.Name, "Data", StringComparison.Ordinal))
        Dim seriesByGroup = grouped.Series.Where(Function(series) series.Name IsNot Nothing AndAlso
            series.Name.StartsWith("Group_", StringComparison.Ordinal)).ToArray()
        CollectionAssert.AreEqual({"Group_A", "Group_a"}, seriesByGroup.Select(Function(s) s.Name).ToArray())
        Assert.AreEqual(4, seriesByGroup.Sum(Function(s) s.X.Length))
        Dim partitions = {New Integer() {0, 2}, New Integer() {1, 3}}
        For i = 0 To partitions.Length - 1
            LegacyInteropChartCommandTests.Bits(partitions(i).Select(Function(row) CDbl(data.X.GetValue(row))).ToArray(), seriesByGroup(i).X)
            LegacyInteropChartCommandTests.Bits(partitions(i).Select(Function(row) CDbl(data.Y.GetValue(row))).ToArray(), seriesByGroup(i).Y)
            CollectionAssert.AreEqual(partitions(i).Select(Function(row) labels(row)).ToArray(),
                seriesByGroup(i).Labels.OrderBy(Function(entry) entry.Key).Select(Function(entry) entry.Value).ToArray())
        Next
        Assert.AreEqual(0, whole.Deletes)
        Assert.AreEqual(0, grouped.Deletes)
        If expectedTicks IsNot Nothing Then
            Dim tickNames = {"x_ticks", "y_ticks", "z_ticks"}
            For axis As Integer = 0 To 2
                Dim name = tickNames(axis)
                Dim ticks = grouped.Series.Single(Function(series) series.Name = name)
                Dim rendered = ticks.Labels.OrderBy(Function(entry) entry.Key).Select(Function(entry) entry.Value).ToArray()
                Assert.AreEqual(3 * expectedTicks(axis).Length, ticks.X.Length)
                Assert.AreEqual(expectedTicks(axis).Length, rendered.Length)
                For i As Integer = 0 To rendered.Length - 1
                    Assert.AreEqual(expectedTicks(axis)(i), Double.Parse(rendered(i), Globalization.CultureInfo.CurrentCulture), 1.0E-14)
                Next
                Console.WriteLine(name & ": " & String.Join(", ", rendered))
            Next
        End If
        Console.WriteLine("3D PCA spans " & String.Join(", ", expectedSpans) & ", group counts " &
            String.Join(", ", seriesByGroup.Select(Function(s) s.Name & "=" & s.X.Length)))
    End Sub

    <TestMethod>
    Public Sub FactorThreeDimensionalLoadingChartPreservesPatternPositionsAndVariableLabels()
        Dim model = MultivariateGeometryCases.FactorModel(3)
        GetType(FactorAnalysis).GetField("pStructureMatrix", BindingFlags.Instance Or BindingFlags.NonPublic).
            SetValue(model, New Double(,) {{1, 0, 0}, {0, 1, 0}, {0, 0, 1}, {-1, -1, -1}})
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands
        graphics.FactorAnalysisPlotExcel.LoadingPlot3DCaptured(model, Function() commands.Native(Of InteropExcel.Chart)())

        Dim data = commands.Series.Single(Function(series) series.Name = "Data")
        Assert.AreEqual(4, data.X.Length)
        Assert.AreEqual(4, data.Y.Length)
        For i As Integer = 0 To 3
            ' In the pattern control all axes independently normalize to i / 3 - 0.5.
            Dim coordinate = i / 3.0 - 0.5
            Dim slope = (Math.Sqrt(3.0) - 1) / 2.0
            Assert.AreEqual(coordinate * slope, CDbl(data.X.GetValue(i)), 1.0E-14)
            Assert.AreEqual(1.0 + coordinate * slope / 2.0, CDbl(data.Y.GetValue(i)), 1.0E-14)
        Next
        CollectionAssert.AreEqual({1, 2, 4}, data.Labels.Keys.OrderBy(Function(i) i).ToArray())
        CollectionAssert.AreEqual({"A", "A", "μ"}, data.Labels.OrderBy(Function(entry) entry.Key).Select(Function(entry) entry.Value).ToArray())
        For Each name In {"x_ticks", "y_ticks", "z_ticks"}
            Dim axisName = name
            Dim ticks = commands.Series.Single(Function(series) series.Name = axisName)
            Assert.IsTrue(ticks.Labels.Count >= 2 AndAlso ticks.Labels.Count <= 11)
            Assert.AreEqual(ticks.Labels.Count, ticks.Labels.Values.Distinct().Count())
        Next
        Assert.AreEqual(0, commands.Deletes)
    End Sub

    <TestMethod>
    Public Sub GenericXyzDrawUsesDistinctLocalizedTicksAtTinyAndOffsetLimits()
        Dim previousCulture = Globalization.CultureInfo.CurrentCulture
        Try
            Globalization.CultureInfo.CurrentCulture = Globalization.CultureInfo.GetCultureInfo("sk-SK")
            Dim xyz As New graphics.XYZscatter
            Dim offset = 1.0E+16
            xyz.dataInputs({offset, offset + 10}, {-1.5E-20, 1.5E-20}, {-1.0, 1.0})
            xyz.SetAxisLimitsY(-1.5E-20, 1.5E-20)
            xyz.AxisDirectionInputs(flipX:=True, flipY:=False, flipZ:=False)
            xyz.rotationAndZoomInputs(0, 50, 50, 0, 0)
            Dim commands As New LegacyInteropChartCommandTests.NativeCommands
            xyz.DrawCaptured(Nothing, Function() commands.Native(Of InteropExcel.Chart)())
            Dim xTicks = commands.Series.Single(Function(series) series.Name = "x_ticks")
            Dim yTicks = commands.Series.Single(Function(series) series.Name = "y_ticks")
            Dim xLabels = xTicks.Labels.OrderBy(Function(entry) entry.Key).Select(Function(entry) entry.Value).ToArray()
            Dim yLabels = yTicks.Labels.OrderBy(Function(entry) entry.Key).Select(Function(entry) entry.Value).ToArray()
            Assert.AreEqual(5, xLabels.Length)
            Assert.AreEqual(5, xLabels.Distinct().Count())
            Assert.AreEqual(5, yLabels.Distinct().Count())
            Assert.IsTrue(yLabels.Any(Function(label) label.Contains(",")))
            Assert.AreEqual("0", yLabels(2))
            For i As Integer = 0 To 4
                Assert.AreEqual(offset + (i + 1) * 2, Double.Parse(xLabels(i)))
                Assert.AreEqual((i - 2) * 6.0E-21, Double.Parse(yLabels(i)), 1.0E-35)
                Assert.AreEqual(-0.5 + (i + 1) * 0.2, CDbl(xTicks.X.GetValue(3 * i)), 1.0E-14)
            Next
            Dim data = commands.Series.Single(Function(series) series.Name = "Data")
            Assert.AreEqual(-0.5, CDbl(data.X.GetValue(0)), 1.0E-14)
            Assert.AreEqual(0.5, CDbl(data.X.GetValue(1)), 1.0E-14)
            Console.WriteLine("Reversed offset labels: " & String.Join("; ", xLabels))
            Console.WriteLine("Slovak tiny labels: " & String.Join("; ", yLabels))
        Finally
            Globalization.CultureInfo.CurrentCulture = previousCulture
        End Try
    End Sub

    <TestMethod>
    Public Sub GenericXyzRefusesUnrepresentableAxisBeforeTouchingAChart()
        Dim xyz As New graphics.XYZscatter
        xyz.dataInputs({-Double.MaxValue, Double.MaxValue}, {0.0, 1.0}, {0.0, 1.0})
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands
        Dim create As Func(Of Object) = Function()
            Assert.Fail("Unrepresentable chart bounds should be detected before allocation.")
            Return Nothing
        End Function
        Assert.IsNull(xyz.DrawCaptured(Nothing, create))
        Dim existing = commands.Native(Of InteropExcel.Chart)()
        Assert.AreSame(existing, xyz.DrawCaptured(existing, create))
        Assert.AreEqual(0, commands.Events.Count)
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

    <TestMethod>
    Public Sub FactorTwoDimensionalChartUsesScaleQualifiedPromaxPattern()
        Dim data(7, 3) As Double
        Dim row = 0
        For Each a In {-1.0, 1.0}
            For Each b In {-1.0, 1.0}
                For Each c In {-1.0, 1.0}
                    data(row, 0) = 20 * a
                    data(row, 1) = 20 * (0.8 * a + 0.6 * b)
                    data(row, 2) = 20 * c
                    data(row, 3) = 20 * (0.6 * c + 0.8 * a * b)
                    row += 1
                Next
            Next
        Next
        Dim model As New FactorAnalysis
        Dim names = {"A", "A", "C", "D"}
        model.dataInputs(data, Enumerable.Range(13, 8).ToArray(), names)
        model.settingsInputs(analyzedMatrixType:=FactorAnalysisMatrixType.Covariance,
                             extractionMethod:=FactorAnalysisExtractionMethod.PrincipalComponents,
                             retentionValue:=2.0, rotationMethod:=FactorAnalysisRotationMethod.Promax)
        model.Calculate()
        Assert.AreEqual(1.0, model.FactorCorrelationMatrix(0, 0), 1.0E-10)
        Assert.AreEqual(1.0, model.FactorCorrelationMatrix(1, 1), 1.0E-10)
        Assert.AreEqual(0.0, model.FactorCorrelationMatrix(0, 1), 1.0E-10)

        Dim capture As New LegacyInteropChartCommandTests.NativeCommands
        graphics.FactorAnalysisPlotExcel.LoadingPlot2DCaptured(model, Function() capture.Native(Of InteropExcel.Chart)())
        Dim signX = Math.Sign(CDbl(capture.Series(0).X.GetValue(1)))
        Dim signY = Math.Sign(CDbl(capture.Series(2).Y.GetValue(1)))
        Assert.AreNotEqual(0, signX)
        Assert.AreNotEqual(0, signY)
        ' Two independent covariance blocks have unit contrast variance 8/7 before rescaling by 20.
        For i = 0 To 3
            Dim expectedX = If(i < 2, signX * 20 * Math.Sqrt(0.9 * 8 / 7), 0.0)
            Dim expectedY = If(i < 2, 0.0, signY * 20 * Math.Sqrt(0.8 * 8 / 7))
            Assert.AreEqual(expectedX, CDbl(capture.Series(i).X.GetValue(1)), 1.0E-7, names(i))
            Assert.AreEqual(expectedY, CDbl(capture.Series(i).Y.GetValue(1)), 1.0E-7, names(i))
            Assert.AreEqual(names(i), capture.Series(i).Labels(2))
        Next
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
