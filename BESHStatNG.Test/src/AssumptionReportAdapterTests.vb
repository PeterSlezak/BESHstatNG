Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class AssumptionReportAdapterTests
    Private Shared Function Data(Optional n As Integer = 30) As MultiGroupsUnpairedData
        Return New MultiGroupsUnpairedData With {.varNames = {"B'eta", "0"}, .X = {
            Enumerable.Range(1, n).Select(Function(i) Math.Sin(i * 1.7) + i * 0.11 + (i Mod 5) * 0.2).Reverse().ToArray(),
            Enumerable.Range(1, n + 2).Select(Function(i) Math.Cos(i * 1.9) + i * 0.08 + (i Mod 3) * 0.3).Reverse().ToArray()}}
    End Function
    Private Shared Function Copy(data As MultiGroupsUnpairedData) As MultiGroupsUnpairedData
        Return New MultiGroupsUnpairedData With {.X = data.X.Select(Function(x) DirectCast(x.Clone(), Double())).ToArray(), .varNames = DirectCast(data.varNames.Clone(), String())}
    End Function
    Public Shared Sub Same(expected As ResultTable, actual As ResultTable)
        Dim a = expected.ToOutputModel(), b = actual.ToOutputModel()
        Assert.AreEqual(a.RowCount, b.RowCount)
        Assert.AreEqual(a.ColumnCount, b.ColumnCount)
        Assert.AreEqual(a.HeaderTopRows, b.HeaderTopRows)
        Assert.AreEqual(a.HeaderLeftColumns, b.HeaderLeftColumns)
        Assert.AreEqual(a.TitleRows, b.TitleRows)
        For row = 0 To a.RowCount - 1
            For col = 0 To a.ColumnCount - 1
                Assert.AreEqual(a.Values(row, col), b.Values(row, col), "cell " & row.ToString() & "," & col.ToString())
                If a.Values(row, col) IsNot Nothing Then Assert.AreEqual(a.Values(row, col).GetType(), b.Values(row, col).GetType())
            Next
        Next
        CollectionAssert.AreEqual(a.PvalueCells.Select(Function(c) c.BodyRow).ToArray(), b.PvalueCells.Select(Function(c) c.BodyRow).ToArray())
        CollectionAssert.AreEqual(a.PvalueCells.Select(Function(c) c.BodyColumn).ToArray(), b.PvalueCells.Select(Function(c) c.BodyColumn).ToArray())
        Assert.AreEqual(expected.bLeftHeaderAdjustUp, actual.bLeftHeaderAdjustUp)
    End Sub
    Private Shared Sub SameMutation(before As MultiGroupsUnpairedData, after As MultiGroupsUnpairedData)
        For g = 0 To before.X.Length - 1
            CollectionAssert.AreEqual(before.X(g), after.X(g))
        Next
    End Sub

    '<DataTestMethod>
    '<DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(8)> <DataRow(9)>
    '<DataRow(4999)> <DataRow(5000)> <DataRow(5001)>
    'Public Sub ActualAdapterMatchesPreExtractionNormality(n As Integer)
    '    Dim before = Data(n), after = Copy(before)
    '    If n >= 4999 Then
    '        Assert.ThrowsException(Of OverflowException)(Sub() LegacyAssumptionCharacterization.RunNormality(before))
    '        Assert.ThrowsException(Of OverflowException)(Sub() WindowsAssumptionReportAdapter.Prepare(after, New AssumptionReportOptions(AssumptionReportKind.Normality)))
    '        SameMutation(before, after)
    '        Return
    '    End If
    '    Dim expected = LegacyAssumptionCharacterization.RunNormality(before)
    '    Dim result = WindowsAssumptionReportAdapter.Prepare(after, New AssumptionReportOptions(AssumptionReportKind.Normality))
    '    Same(expected, result.Tables(0))
    '    SameMutation(before, after)
    'End Sub

    <DataTestMethod>
    <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(5)> <DataRow(6)> <DataRow(7)>
    <DataRow(8)> <DataRow(9)> <DataRow(10)> <DataRow(11)> <DataRow(12)> <DataRow(13)> <DataRow(14)> <DataRow(15)>
    Public Sub EveryHomogeneityCombinationMatchesFrozenHelper(bits As Integer)
        Dim before = Data(), after = Copy(before)
        Dim expected = LegacyAssumptionCharacterization.ComputeVarianceHomogeneity(before, (bits And 1) <> 0, (bits And 2) <> 0, (bits And 4) <> 0, (bits And 8) <> 0)
        Same(expected, WindowsAssumptionReportAdapter.Homogeneity(after, CType(bits, HomogeneityMethods)))
        SameMutation(before, after)
    End Sub

    <DataTestMethod>
    <DataRow("balanced")>
    <DataRow("unequal")>
    <DataRow("strong")>
    Public Sub PortableOmnibusAndNativeTablesPreserveTheFourIndependentResults(fixture As String)
        Dim groups As Double()()
        Dim statistics As Double(), pvalues As Double()
        Select Case fixture
            Case "balanced"
                groups = {New Double() {1, 2, 3, 5, 6, 7}, New Double() {1, 1, 2, 4, 8, 12}, New Double() {3, 4, 5, 6, 7, 8}}
                statistics = {1.6345861436133435R, 1.409883720930233R, 7.297550306621271R, 3.84808551963849R}
                pvalues = {0.44162548644850785R, 0.2747382979017405R, 0.026022983431343245R, 0.1460154618470358R}
            Case "unequal"
                groups = {New Double() {1, 2, 2, 4, 6}, New Double() {0, 2, 4, 6, 8, 10, 12}, New Double() {3, 4, 5, 8}}
                statistics = {3.9965321246780174R, 2.1507498477466505R, 4.396867364991995R, 3.0161148994036506R}
                pvalues = {0.13557014974417436R, 0.1559866454857168R, 0.11097684727926098R, 0.22133952377503485R}
            Case Else
                groups = {New Double() {0, -1, 1, -2, 2, -3, 3}, New Double() {0, -2, 2, -4, 4, -6, 6},
                          New Double() {0, -50, 50, -100, 100, -150, 150}}
                statistics = {9.953265514920558R, 15.607185628742513R, 11.167400246700536R, 61.291609586806004R}
                pvalues = {0.006897248207306539R, 0.0001171183852356237R, 0.003758632354136125R, 4.9056446353660175E-14R}
        End Select
        Dim names = {"A", "B", "C"}
        Dim initial As New MultiGroupsUnpairedData With {.X = groups, .varNames = names}
        Dim withSupplements = fixture <> "strong"
        Dim selectedCochran = fixture = "unequal"
        Dim cochran = If(selectedCochran, New CochranCOptions(True), Nothing)
        Dim native = WindowsAssumptionReportAdapter.Prepare(Copy(initial),
            New AssumptionReportOptions(AssumptionReportKind.Homogeneity, cochran, homogeneity:=HomogeneityMethods.All,
                                        descriptive:=withSupplements, boxSummary:=withSupplements))
        Dim portable = HomogeneityApplicationService.Run(New GroupedNumericData(names, groups),
            New HomogeneityAnalysisOptions(includeCochranC:=selectedCochran,
                                           includeDescriptive:=withSupplements, includeBoxPlot:=withSupplements))
        AssertExactAssumptionTables(native, portable)
        Dim primary = portable.Tables(0).Model
        Assert.AreEqual(14, primary.RowCount)
        Assert.AreEqual(2, primary.ColumnCount)
        CollectionAssert.AreEqual({3, 6, 9, 13}, primary.PvalueCells.Select(Function(c) c.BodyRow).ToArray())
        CollectionAssert.AreEqual({2, 2, 2, 2}, primary.PvalueCells.Select(Function(c) c.BodyColumn).ToArray())
        Dim expectedLabels = {"Fligner-Killeen", "Levene", "Squared Ranks", "Bartlett"}
        For index = 0 To 3
            Dim probabilityRow = If(index = 3, 13, index * 3 + 3)
            Assert.AreEqual(expectedLabels(index), CStr(primary.Values(index * 3 + 1, 0)))
            Assert.AreEqual(If(index = 3, "K-squared", "Test statistics"), CStr(primary.Values(index * 3 + 2, 0)))
            Assert.AreEqual("P-value", CStr(primary.Values(probabilityRow, 0)))
            Assert.AreEqual(statistics(index), CDbl(primary.Values(index * 3 + 2, 1)), 1.0E-12R)
            Dim probability = CDbl(primary.Values(probabilityRow, 1))
            If pvalues(index) < 1.0E-10R Then
                'The legacy owner subtracts a CDF near one. Test the positive tail
                'within a half ULP of that CDF and a relative tail bound.
                Assert.IsTrue(probability > 0.0R)
                Assert.AreEqual(pvalues(index), probability, 5.552E-17R)
                Assert.IsTrue(Math.Abs(probability / pvalues(index) - 1.0R) < 0.0012R)
            Else
                Assert.AreEqual(pvalues(index), probability, 3.0E-13R)
            End If
        Next
        Assert.AreEqual("df", primary.Values(12, 0))
        Assert.AreEqual(2.0R, primary.Values(12, 1))
        If selectedCochran Then
            Assert.IsFalse(portable.Report.CochranC.Result.Available)
            Assert.IsFalse(portable.Report.CochranC.Plot.Available)
        Else
            Assert.IsNull(portable.Report.CochranC)
        End If
        For index = 0 To groups.Length - 1
            CollectionAssert.AreEqual(groups(index), portable.Input.Groups(index))
        Next
    End Sub

    <DataTestMethod>
    <DataRow(True, True, True)>
    <DataRow(True, False, False)>
    <DataRow(False, True, False)>
    <DataRow(False, False, True)>
    Public Sub PortableSymmetryPreservesBothTestsAndLegacyDistanceGeometry(
            mgg As Boolean, descriptives As Boolean, plot As Boolean)
        'The unsorted first and third groups and duplicated observations distinguish
        'original order from the median/graphics scratch coordinates.
        Dim groups = {New Double() {4, -4, -2, 0, 1, 2, -1}, New Double() {0, 1, 1, 2, 3, 7, 12},
                      New Double() {0, 10, 4, 1, 2, 1}, New Double() {8, 8, 8}}
        Dim names = {"A", "1", "1", "Constant"}
        Dim method = If(mgg, AssumptionSymmetryMethod.MiaoGelGastwirth, AssumptionSymmetryMethod.CabilioMasaro)
        Dim native = WindowsAssumptionReportAdapter.Prepare(
            Copy(New MultiGroupsUnpairedData With {.X = groups, .varNames = names}),
            New AssumptionReportOptions(AssumptionReportKind.Symmetry, symmetry:=method, descriptive:=descriptives))
        Dim portable = SymmetryApplicationService.Run(New GroupedNumericData(names, groups),
            New SymmetryAnalysisOptions(method, descriptives, plot))
        AssertExactAssumptionTables(native, portable)
        Dim statistics = If(mgg, {0.0R, 1.676485289592978R, 1.662989762226627R, 0.0R},
                            {0.0R, 1.393057314849696R, 1.318732912279465R, 0.0R})
        Dim pvalues = If(mgg, {1.0R, 0.093643175235510R, 0.096314484831641R, 1.0R},
                         {1.0R, 0.163602459556601R, 0.187258419607795R, 1.0R})
        Dim model = portable.Tables(0).Model
        CollectionAssert.AreEqual({1, 2, 3, 4}, model.PvalueCells.Select(Function(c) c.BodyColumn).ToArray())
        Assert.AreEqual(If(plot, groups.Length, 0), portable.PlotArtifacts.Count)
        For index = 0 To groups.Length - 1
            Assert.AreEqual(statistics(index), CDbl(model.Values(2, index + 1)), 3.0E-13R)
            Assert.AreEqual(pvalues(index), CDbl(model.Values(3, index + 1)), 3.0E-13R)
            CollectionAssert.AreEqual(groups(index), portable.Input.Groups(index))
            If Not plot Then Continue For
            Dim spec = portable.PlotArtifacts(index).Data.SymmetryPlot
            Assert.AreEqual($"group-{index + 1}", spec.GroupId)
            CollectionAssert.AreEqual(groups(index), spec.Observations.ToArray())
            If Not spec.Available Then
                Assert.AreEqual(3, index, spec.Diagnostic)
                Continue For
            End If
            Dim sorted = groups(index).OrderBy(Function(value) value).ToArray()
            Dim series = SymmetrySeriesData.FromSorted(sorted, StatFunc.Median(DirectCast(sorted.Clone(), Double())))
            CollectionAssert.AreEqual(series.XValues, spec.Plot.Series(0).XValues)
            CollectionAssert.AreEqual(series.YValues, spec.Plot.Series(0).YValues)
            CollectionAssert.AreEqual(series.ReferenceX, spec.Plot.Series(1).XValues)
            CollectionAssert.AreEqual(series.ReferenceY, spec.Plot.Series(1).YValues)
            Assert.AreEqual(series.Axis.Max, spec.Plot.XMaximum)
            Assert.AreEqual(series.Axis.Max, spec.Plot.YMaximum)
            Assert.AreEqual(series.Axis.Scale, spec.Plot.XMajorUnit)
            Assert.AreEqual(series.Axis.Scale, spec.Plot.YMajorUnit)
        Next
    End Sub

    <DataTestMethod>
    <DataRow(True)>
    <DataRow(False)>
    Public Sub SymmetryReflectionAndPositiveTransformRetainTheExpectedTestAndDistanceRoles(mgg As Boolean)
        Dim sample = New Double() {12, 0, 7, 1, 3, 1, 2}
        Dim reflected = sample.Select(Function(value) -value).ToArray()
        Dim scaled = sample.Select(Function(value) 5.0R * value + 13.0R).ToArray()
        Dim method = If(mgg, AssumptionSymmetryMethod.MiaoGelGastwirth, AssumptionSymmetryMethod.CabilioMasaro)
        Dim options As New SymmetryAnalysisOptions(method, includeDescriptive:=False, includeSymmetryPlot:=True)
        Dim original = SymmetryApplicationService.Run(New GroupedNumericData({"A"}, {sample}), options)
        Dim opposite = SymmetryApplicationService.Run(New GroupedNumericData({"A"}, {reflected}), options)
        Dim transformed = SymmetryApplicationService.Run(New GroupedNumericData({"A"}, {scaled}), options)
        Dim sourceTable = original.Tables(0).Model, inverse = opposite.Tables(0).Model, linear = transformed.Tables(0).Model
        Assert.AreEqual(-CDbl(sourceTable.Values(2, 1)), CDbl(inverse.Values(2, 1)), 3.0E-13R)
        Assert.AreEqual(CDbl(sourceTable.Values(2, 1)), CDbl(linear.Values(2, 1)), 3.0E-13R)
        Assert.AreEqual(CDbl(sourceTable.Values(3, 1)), CDbl(inverse.Values(3, 1)), 3.0E-13R)
        Assert.AreEqual(CDbl(sourceTable.Values(3, 1)), CDbl(linear.Values(3, 1)), 3.0E-13R)
        Dim originalPlot = original.PlotArtifacts(0).Data.SymmetryPlot.Plot.Series(0)
        Dim inversePlot = opposite.PlotArtifacts(0).Data.SymmetryPlot.Plot.Series(0)
        Dim linearPlot = transformed.PlotArtifacts(0).Data.SymmetryPlot.Plot.Series(0)
        CollectionAssert.AreEqual(originalPlot.XValues, inversePlot.YValues)
        CollectionAssert.AreEqual(originalPlot.YValues, inversePlot.XValues)
        CollectionAssert.AreEqual(originalPlot.XValues.Select(Function(value) 5.0R * value).ToArray(), linearPlot.XValues)
        CollectionAssert.AreEqual(originalPlot.YValues.Select(Function(value) 5.0R * value).ToArray(), linearPlot.YValues)
    End Sub

    <DataTestMethod>
    <DataRow(0.05R, 0.24388295216002978R, 0.00008600938779510383R, True)>
    <DataRow(0.01R, 0.2813869215735419R, 0.00009923578767493577R, False)>
    Public Sub StandaloneCochranGearMatchesNativeAndAcceptedAnovaExactly(
            alpha As Double, critical As Double, rawCritical As Double, rejects As Boolean)
        Dim input = CochranPlotTests.Input()
        Dim legacyOptions As New AssumptionReportOptions(AssumptionReportKind.Homogeneity, New CochranCOptions(True),
                                                         alpha:=CDec(alpha), descriptive:=True, boxSummary:=True)
        Dim legacy = WindowsAssumptionReportAdapter.Prepare(
            New MultiGroupsUnpairedData With {.X = input.Groups, .varNames = input.Names}, legacyOptions)
        Dim standalone = HomogeneityApplicationService.Run(New GroupedNumericData(input.Names, input.Groups),
            New HomogeneityAnalysisOptions(HomogeneityMethods.None, includeCochranC:=True, alpha:=alpha))
        AssertExactAssumptionTables(legacy, standalone)
        Dim anova = AnovaWorkflowPolicy.RunGrouped(input, New AnovaGroupedWorkflowOptions(
            SpreadsheetAnalysisKind.OneWayAnova, Nothing, Nothing, New CochranCOptions(True), alpha:=alpha))
        Dim prepared = standalone.Report.CochranC
        Assert.AreSame(prepared.Result, prepared.Plot.Source)
        Assert.AreEqual(PortableOutputCodec.WriteCochranPlot(legacy.Computation.CochranC.Plot),
                        PortableOutputCodec.WriteCochranPlot(prepared.Plot))
        Assert.AreEqual(PortableOutputCodec.WriteCochranPlot(anova.CochranC.Plot),
                        PortableOutputCodec.WriteCochranPlot(prepared.Plot))
        Assert.AreEqual(0.2771266540642722R, prepared.Result.Statistic, 3.0E-14R)
        Assert.AreEqual(0.012103905445215026R, prepared.Result.ProbabilityBound, 3.0E-14R)
        Assert.AreEqual(critical, prepared.Result.Critical, 3.0E-14R)
        Assert.AreEqual(rawCritical, prepared.Result.CriticalVariance, 3.0E-16R)
        Assert.AreEqual(0.00003942464646464646R, prepared.Result.OverallVariance, 3.0E-16R)
        Assert.AreEqual(0.00003526666666666667R, prepared.Result.PooledVariance, 3.0E-16R)
        Assert.AreEqual(rejects, prepared.Result.Reject)
        Assert.AreEqual(rejects, prepared.Result.Groups(5).IsFlagged)
        Assert.AreEqual(1, prepared.Result.Groups.Where(Function(row) row.IsObservedMaximum).Count())
    End Sub

    Private Shared Sub AssertExactAssumptionTables(native As WindowsPreparedAssumptionReport, portable As AssumptionAnalysisResult)
        Assert.AreEqual(native.Tables.Count, portable.Tables.Count)
        For index = 0 To native.Tables.Count - 1
            Dim expected = native.Tables(index).ToOutputModel(), actual = portable.Tables(index).Model
            Assert.AreEqual(expected.RowCount, actual.RowCount)
            Assert.AreEqual(expected.ColumnCount, actual.ColumnCount)
            Assert.AreEqual(expected.HeaderTopRows, actual.HeaderTopRows)
            Assert.AreEqual(expected.HeaderLeftColumns, actual.HeaderLeftColumns)
            Assert.AreEqual(expected.TitleRows, actual.TitleRows)
            Assert.AreEqual(expected.FooterRows, actual.FooterRows)
            CollectionAssert.AreEqual(expected.PvalueCells.ToArray(), actual.PvalueCells.ToArray())
            CollectionAssert.AreEqual(expected.PvalueColumns.ToArray(), actual.PvalueColumns.ToArray())
            For row = 0 To expected.RowCount - 1
                For column = 0 To expected.ColumnCount - 1
                    Dim old = expected.Values(row, column), observed = actual.Values(row, column)
                    Dim address = $"table={index} row={row} column={column}"
                    Assert.AreEqual(old, observed, address)
                    If old Is Nothing Then Continue For
                    Assert.AreEqual(old.GetType(), observed.GetType(), address)
                    If TypeOf old Is Double Then Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(old)),
                                                                BitConverter.DoubleToInt64Bits(CDbl(observed)), address)
                Next
            Next
        Next
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub FullAndSelectedDescriptiveSnapshotsForAllExistingCallers(selected As Boolean)
        Dim before = Data(), after = Copy(before)
        Dim keys = If(selected, New List(Of String) From {"n", "mean", "median", "cv", "variance", "sd", "sem", "skewness", "kurtosis", "q1", "q3", "iqr", "minimum", "maximum", "range", "swstat", "swpvalue"}, Nothing)
        Same(LegacyAssumptionCharacterization.ComputeDescriptiveStats(before, keys), WindowsAssumptionReportAdapter.Descriptive(after, keys))
        SameMutation(before, after)
        'This exact compatibility facade is also called by unchanged ANOVA/KW/ROC/t-test paths.
    End Sub

    <DataTestMethod> <DataRow(True)> <DataRow(False)>
    Public Sub SymmetryBothMethodsMatchFrozenProjection(mgg As Boolean)
        Dim before = Data(), after = Copy(before)
        Same(LegacyAssumptionCharacterization.RunSymmetry(before, mgg),
            WindowsAssumptionReportAdapter.Prepare(after, New AssumptionReportOptions(AssumptionReportKind.Symmetry,
                symmetry:=If(mgg, AssumptionSymmetryMethod.MiaoGelGastwirth, AssumptionSymmetryMethod.CabilioMasaro))).Tables(0))
        SameMutation(before, after)
    End Sub

    <DataTestMethod> <DataRow(AssumptionOutlierMethod.Grubbs, 30)> <DataRow(AssumptionOutlierMethod.Rosner, 14)>
    <DataRow(AssumptionOutlierMethod.Rosner, 20)> <DataRow(AssumptionOutlierMethod.Rosner, 30)>
    <DataRow(AssumptionOutlierMethod.None, 30)>
    Public Sub OutlierStatisticsPaddingAndValuesAreSourceCompatible(method As AssumptionOutlierMethod, n As Integer)
        Dim before = Data(n)
        before.X(0)(0) = 1000
        before.X(1)(0) = 2000
        before.X(1)(1) = -2000
        Dim after = Copy(before)
        Same(LegacyAssumptionCharacterization.RunOutliers(before, method = AssumptionOutlierMethod.Grubbs, method = AssumptionOutlierMethod.Rosner, 0.1D),
            WindowsAssumptionReportAdapter.Prepare(after, New AssumptionReportOptions(AssumptionReportKind.Outliers, outlierMethod:=method, alpha:=0.1D)).Tables(0))
        SameMutation(before, after)
    End Sub

    <TestMethod>
    Public Sub NativeRosnerRetainsOriginalPartialLocationsWithoutChangingReportShape()
        Dim values = New Double() {50, -40}.Concat(Enumerable.Range(0, 28).Select(Function(i) CDbl(i Mod 7 - 3))).ToArray()
        Dim before As New MultiGroupsUnpairedData With {.varNames = {"A"}, .X = {values}}
        Dim after = Copy(before)
        Dim origins = {
            New UnivariateObservationSource(0, 0, 2, 1, 9, 0, "", "", "Data", "A8:A39"),
            New UnivariateObservationSource(0, 1, 4, 1, 11, 0, "", "", "Data", "A8:A39")}
        WindowsUnivariateInputAdapter.AttachOriginalSelection(after, New AssumptionReportInput(after.X, after.varNames, origins))
        Dim expected = LegacyAssumptionCharacterization.RunOutliers(before, False, True, 0.05D)
        Dim options As New AssumptionReportOptions(AssumptionReportKind.Outliers, AssumptionOutlierMethod.Rosner, 0.05D)
        Dim prepared = WindowsAssumptionReportAdapter.Prepare(after, options)
        Same(expected, prepared.Tables(0))
        Assert.AreEqual(1, prepared.Tables.Count)
        SameMutation(before, after)
        Dim group = prepared.Computation.RosnerResults.Single()
        Assert.AreEqual("group-1", group.GroupId)
        Assert.AreEqual(2, group.Result.RejectedCount)
        Assert.AreEqual(0, group.Result.Steps(0).ObservationIndex)
        Assert.AreEqual(1, group.Result.Steps(1).ObservationIndex)
        CollectionAssert.AreEqual(New Integer() {9, 11}, group.Sources.Select(Function(source) source.WorksheetRow).ToArray())
        CollectionAssert.AreEqual(New Integer() {0, 0}, group.Sources.Select(Function(source) source.WorksheetColumn).ToArray())
        CollectionAssert.AreEqual(New Double() {50, -40}, group.Result.ToLegacyValues())
    End Sub

    <DataTestMethod> <DataRow(False, False, "")> <DataRow(True, False, "")> <DataRow(False, True, "")> <DataRow(True, True, "")>
    <DataRow(False, False, "sk-SK")> <DataRow(True, False, "sk-SK")> <DataRow(False, True, "sk-SK")> <DataRow(True, True, "sk-SK")>
    Public Sub RealBoxAndSupplementsKeepFrozenNonAdProjectionAndCalibratedLabels(desc As Boolean, box As Boolean, culture As String)
        Dim saved = Thread.CurrentThread.CurrentCulture
        Try
            Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim before = Data(), after = Copy(before)
            Dim expected As New List(Of ResultTable) From {LegacyAssumptionCharacterization.RunNormality(before)}
            If desc Then expected.Add(LegacyAssumptionCharacterization.ComputeDescriptiveStats(before))
            If box Then
                'Invoke the real constructor with no worksheet. Reflection avoids adding an
                'Excel Interop compile dependency to this host-free test assembly.
                Dim legacyBox = DirectCast(Activator.CreateInstance(GetType(graphics.BoxPlot), New Object() {before.X, before.varNames, Nothing, ""}), graphics.BoxPlot)
                legacyBox.Calculate()
                legacyBox.CalcForPlotting()
                expected.Add(legacyBox.wrapResults())
            End If
            Dim actual = WindowsAssumptionReportAdapter.Prepare(after, New AssumptionReportOptions(AssumptionReportKind.Normality, descriptive:=desc, boxSummary:=box))
            Assert.AreEqual(expected.Count, actual.Tables.Count)
            AssertCurrentNormalityAgainstFrozenCompatibleCells(expected(0), actual.Tables(0), False)
            Dim normality = actual.Tables(0).ToOutputModel()
            'Independent exact-input Decimal80/120 and R references for the actual
            'compiled Data(30) sine/cosine groups. Existing frozen helpers stay unchanged.
            Dim adStats = New Double() {0.24589845637391794R, 0.37412989850502315R}
            Dim adProbabilities = New Double() {0.75798215519825174R, 0.41629346387479152R}
            For group = 0 To 1
                Assert.IsInstanceOfType(normality.Values(8, group + 1), GetType(Double))
                Assert.IsInstanceOfType(normality.Values(9, group + 1), GetType(Double))
                Assert.AreEqual(adStats(group), CDbl(normality.Values(8, group + 1)), (1.0R + adStats(group)) / 1.0E10R)
                Assert.AreEqual(adProbabilities(group), CDbl(normality.Values(9, group + 1)), 2.0E-12R)
            Next
            For i = 1 To expected.Count - 1
                Same(expected(i), actual.Tables(i))
            Next
            Assert.AreEqual(box, actual.Box IsNot Nothing)
            SameMutation(before, after)
        Finally
            Thread.CurrentThread.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub LegacyCoreFailureAndCancellationAbortBeforeCallerCanWrite()
        Dim before = New MultiGroupsUnpairedData With {.X = {New Double() {2, 2, 2, 2}}, .varNames = {"constant"}}
        Assert.ThrowsException(Of NullReferenceException)(Sub() LegacyAssumptionCharacterization.RunNormality(Copy(before)))
        Dim corrected = WindowsAssumptionReportAdapter.Prepare(Copy(before), New AssumptionReportOptions(AssumptionReportKind.Normality))
        Assert.AreEqual(1, corrected.Tables.Count)
        Assert.IsTrue(corrected.Computation.Validation.Issues.Any(Function(i) i.Code = "NORMALITY_SW_UNAVAILABLE"))
        Dim writes = 0
        Try
            Dim prepared = WindowsAssumptionReportAdapter.Prepare(Data(), New AssumptionReportOptions(AssumptionReportKind.Normality), New CancellationToken(True))
            writes += prepared.Tables.Count
        Catch ex As OperationCanceledException
        End Try
        Assert.AreEqual(0, writes)
    End Sub

    <TestMethod>
    Public Sub SelectedReversedColumnsKeepAdmissionOrderAndExplicitAdUnavailable()
        Dim first As New DataObj(), second As New DataObj()
        first.DataImportRawMatrix(New Object(,) {{"second"}, {12.0}, {Nothing}, {5.0}, {3.0}, {9.0}}, {"second"}, firstSourceRow:=101)
        second.DataImportRawMatrix(New Object(,) {{"first"}, {3.0}, {4.0}, {5.0}, {6.0}, {9.0}}, {"first"}, firstSourceRow:=101)
        Dim errorText As String = Nothing
        Dim third As New DataObj()
        third.DataImportRawMatrix(New Object(,) {{"third"}, {4.0}, {1.0}, {3.0}}, {"third"}, firstSourceRow:=101)
        Dim groups = WindowsUnivariateInputAdapter.SelectColumns({first, second, third}, errorText)
        Assert.IsNotNull(groups)
        Dim before = Copy(groups)
        CollectionAssert.AreEqual(New String() {"second", "first", "third"}, groups.varNames)
        CollectionAssert.AreEqual(New Double() {12, 5, 3, 9}, groups.X(0))
        CollectionAssert.AreEqual(New Double() {3, 4, 5, 6, 9}, groups.X(1))
        Dim expected = LegacyAssumptionCharacterization.RunNormality(before)
        Dim actual = WindowsAssumptionReportAdapter.Prepare(groups, New AssumptionReportOptions(AssumptionReportKind.Normality))
        AssertCurrentNormalityAgainstFrozenCompatibleCells(expected, actual.Tables(0), True)
        SameMutation(before, groups) 'The adapter preserves the original computational scratch sorting contract.
        Assert.AreEqual(3, actual.Computation.Validation.Issues.Where(Function(issue) issue.Code = "NORMALITY_AD_NOT_APPLICABLE").Count())
        'The legacy grouped object has no row map. No invented provenance is asserted here.
    End Sub

    Private Shared Sub AssertCurrentNormalityAgainstFrozenCompatibleCells(expected As ResultTable, actual As ResultTable, shortAd As Boolean)
        'Keep the historical source frozen and compare approved diagnostic and AD label changes explicitly.
        Dim a = expected.ToOutputModel(), b = actual.ToOutputModel()
        Assert.AreEqual(10, a.RowCount)
        Assert.AreEqual(16, b.RowCount)
        Assert.AreEqual(a.ColumnCount, b.ColumnCount)
        Assert.AreEqual(a.HeaderTopRows, b.HeaderTopRows)
        Assert.AreEqual(a.HeaderLeftColumns, b.HeaderLeftColumns)
        Assert.AreEqual(a.TitleRows, b.TitleRows)
        For row = 0 To a.RowCount - 1
            For col = 0 To a.ColumnCount - 1
                If col = 0 AndAlso row = 8 Then
                    Assert.AreEqual("Adjusted AD statistic", b.Values(row, col))
                    Assert.IsInstanceOfType(b.Values(row, col), GetType(String))
                ElseIf col = 0 AndAlso row = 9 Then
                    Assert.AreEqual("Approximate upper-tail p-value", b.Values(row, col))
                    Assert.IsInstanceOfType(b.Values(row, col), GetType(String))
                ElseIf col > 0 AndAlso row >= 1 AndAlso row <= 3 AndAlso Object.Equals(a.Values(row, col), "NA n<4 or n>5000") Then
                    Assert.AreEqual("Unavailable: Shapiro–Wilk requires 4 to 4,999 observations.", b.Values(row, col))
                ElseIf shortAd AndAlso col > 0 AndAlso row >= 7 Then
                    Assert.AreEqual("Unavailable: fitted-normal AD requires 8 <= n <= 8192.", b.Values(row, col))
                    Assert.IsInstanceOfType(b.Values(row, col), GetType(String))
                Else
                    Assert.AreEqual(a.Values(row, col), b.Values(row, col), "cell " & row.ToString() & "," & col.ToString())
                    If a.Values(row, col) IsNot Nothing Then Assert.AreEqual(a.Values(row, col).GetType(), b.Values(row, col).GetType())
                End If
            Next
        Next
        CollectionAssert.AreEqual(a.PvalueCells.Select(Function(cell) cell.BodyRow).ToArray(), b.PvalueCells.Where(Function(cell) cell.BodyRow <= 9).Select(Function(cell) cell.BodyRow).ToArray())
        CollectionAssert.AreEqual(a.PvalueCells.Select(Function(cell) cell.BodyColumn).ToArray(), b.PvalueCells.Where(Function(cell) cell.BodyRow <= 9).Select(Function(cell) cell.BodyColumn).ToArray())
        Assert.AreEqual(2 * (b.ColumnCount - 1), b.PvalueCells.Where(Function(cell) cell.BodyRow = 12 OrElse cell.BodyRow = 15).Count())
        Assert.AreEqual("W′ statistic", b.Values(11, 0))
        Assert.AreEqual("W² statistic", b.Values(14, 0))
        Assert.AreEqual(expected.bLeftHeaderAdjustUp, actual.bLeftHeaderAdjustUp)
    End Sub
End Class
