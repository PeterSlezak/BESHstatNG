Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel = Microsoft.Office.Interop.Excel

<TestClass><DoNotParallelize>
Public Class CorrespondenceInputRouteTests
    <TestMethod>
    Public Sub CompiledShippingRunCaUsesTestedPreparationAndSharedDrawingPlan()
        Dim reader = GetType(MultivariateChartAdapterTests).GetMethod("Calls", BindingFlags.NonPublic Or BindingFlags.Static)
        Dim shipping = GetType(Ui0OneRefeditMulticol).GetMethod("RunCA", BindingFlags.NonPublic Or BindingFlags.Instance)
        Dim calls = DirectCast(reader.Invoke(Nothing, New Object() {shipping}), List(Of MethodBase))
        Assert.AreEqual(1, calls.Where(Function(m) m.DeclaringType Is GetType(WindowsMultivariateWorkflowAdapter) AndAlso m.Name = "PrepareCa").Count())
        Assert.AreEqual(1, calls.Where(Function(m) m.Name = "SimpleCa").Count())
        Assert.AreEqual(1, calls.Where(Function(m) m.Name = "CaReport").Count())
        Assert.AreEqual(1, calls.Where(Function(m) m.Name = "CoreResultTables").Count())
        Assert.AreEqual(1, calls.Where(Function(m) m.Name = "AppendCorrespondenceChartWarnings").Count())
        Assert.AreEqual(1, calls.Where(Function(m) m.Name = "PlanCorrespondenceDrawings").Count())
        Assert.AreEqual(1, calls.Where(Function(m) m.DeclaringType Is GetType(Ui0OneRefeditMulticol) AndAlso m.Name = "PublishReport").Count())
        Dim capture = GetType(Ui0OneRefeditMulticol).GetMethod("CaptureReport", BindingFlags.NonPublic Or BindingFlags.Instance)
        Dim publisher = DirectCast(reader.Invoke(Nothing, New Object() {capture}), List(Of MethodBase))
        Assert.IsTrue(publisher.Any(Function(m) m.DeclaringType Is GetType(WorksheetReportSession) AndAlso m.Name = "Complete"))
        Assert.IsFalse(calls.Any(Function(m) m.DeclaringType Is GetType(graphics.CorrespondenceAnalysisPlotExcel) OrElse
            {"GetResultWriter", "CreateRefEditResultWriter", "AreaCheck"}.Contains(m.Name)), "The command describes drawings and delegates destination acquisition.")
    End Sub

    <TestMethod>
    Public Sub CompiledShippingFormsUseCorrectedFitAndSharedCorrespondenceReports()
        Dim reader = GetType(MultivariateChartAdapterTests).GetMethod("Calls", BindingFlags.NonPublic Or BindingFlags.Static)
        Dim flags = BindingFlags.NonPublic Or BindingFlags.Instance
        Dim shipping = GetType(Ui11PCA).GetMethod("RunMCA", flags)
        Dim calls = DirectCast(reader.Invoke(Nothing, New Object() {shipping}), List(Of MethodBase))
        For Each name In {"PrepareMca", "WriteMcaData", "CoreResultTables", "AppendCorrespondenceChartWarnings",
                          "PlanMcaDrawings", "CompleteWorkbook", "PublishWorkbook"}
            Assert.AreEqual(1, calls.Where(Function(m) m.Name = name).Count(), name)
        Next
        For Each name In {"PrepareCa", "PrepareMca"}
            Dim prepare = GetType(WindowsMultivariateWorkflowAdapter).GetMethod(name, BindingFlags.NonPublic Or BindingFlags.Static)
            Dim preparation = DirectCast(reader.Invoke(Nothing, New Object() {prepare}), List(Of MethodBase))
            Assert.AreEqual(1, preparation.Where(Function(m) m.DeclaringType Is GetType(CA) AndAlso m.Name = "CalculatePortable").Count())
            Assert.IsFalse(preparation.Any(Function(m) m.DeclaringType Is GetType(CA) AndAlso m.Name = "Calculate"))
        Next
    End Sub

    Friend Shared Function Counts(shape As Integer) As Integer(,)
        Select Case shape
            Case 0 : Return New Integer(,) {{4, 2, 3, 2}, {4, 3, 7, 4}, {25, 10, 12, 4}, {18, 24, 33, 13}, {10, 6, 7, 2}}
            Case 1 : Return New Integer(,) {{0, 3, 7}, {4, 8, 2}}
            Case 2 : Return New Integer(,) {{0, 4}, {3, 8}, {7, 2}}
            Case Else : Throw New ArgumentOutOfRangeException(NameOf(shape))
        End Select
    End Function

    Friend Shared Function Acquired(counts As Integer(,), labelled As Boolean) As DataObj
        Dim offset = If(labelled, 1, 0), raw(counts.GetLength(0) - 1, counts.GetLength(1) + offset - 1) As Object
        For i = 0 To counts.GetLength(0) - 1
            If labelled Then raw(i, 0) = "Explicit row " & (i + 1)
            For j = 0 To counts.GetLength(1) - 1
                raw(i, j + offset) = CDbl(counts(i, j))
            Next
        Next
        Return MultivariateOutputFixture.Acquired(raw, Enumerable.Range(0, raw.GetLength(1)).Select(Function(j) "Explicit column " & j).ToArray(), Enumerable.Range(2, raw.GetLength(0)).ToArray())
    End Function

    Friend Shared Function Prepare(data As DataObj, labelled As Boolean, ByRef input As MultivariateContingencyInput, ByRef counts As Integer(,)) As CA
        Return WindowsMultivariateWorkflowAdapter.PrepareCa(data, labelled, input, counts)
    End Function

    <DataTestMethod><DataRow(0)><DataRow(1)><DataRow(2)>
    Public Sub ShippingPreparationImportsEveryCellOnceAndMatchesLabelledNumerics(shape As Integer)
        Dim expected = Counts(shape), unlabelledInput As MultivariateContingencyInput = Nothing, labelledInput As MultivariateContingencyInput = Nothing
        Dim numerical(,) As Integer = Nothing, labelled(,) As Integer = Nothing
        Dim a = Prepare(Acquired(expected, False), False, unlabelledInput, numerical)
        Dim b = Prepare(Acquired(expected, True), True, labelledInput, labelled)
        Assert.AreEqual(expected.GetLength(0), numerical.GetLength(0)) : Assert.AreEqual(expected.GetLength(1), numerical.GetLength(1))
        CollectionAssert.AreEqual(expected, numerical) : CollectionAssert.AreEqual(expected, labelled)
        Assert.IsFalse(unlabelledInput.CandidateOnly) : Assert.IsFalse(unlabelledInput.HasLabelColumn)
        Assert.AreEqual(0, unlabelledInput.FirstCountSourceColumn) : Assert.AreEqual(1, labelledInput.FirstCountSourceColumn)
        Assert.AreEqual(0, unlabelledInput.Validation.Diagnostics.Count)
        CollectionAssert.AreEqual(Enumerable.Range(1, expected.GetLength(0)).Select(Function(i) "Row " & i).ToArray(), a.rowNames)
        CollectionAssert.AreEqual(Enumerable.Range(1, expected.GetLength(1)).Select(Function(i) "Col " & i).ToArray(), a.ColumNames)
        CollectionAssert.AreEqual(Enumerable.Range(1, expected.GetLength(0)).Select(Function(i) "Explicit row " & i).ToArray(), b.rowNames)
        CollectionAssert.AreEqual(Enumerable.Range(1, expected.GetLength(1)).Select(Function(i) "Explicit column " & i).ToArray(), b.ColumNames)
        CollectionAssert.AreEqual(a.Eigenvalues, b.Eigenvalues) : CollectionAssert.AreEqual(a.Percents, b.Percents)
        For axis = 0 To a.FactorCount - 1
            CollectionAssert.AreEqual(a.RowFactors(axis), b.RowFactors(axis)) : CollectionAssert.AreEqual(a.ColFactors(axis), b.ColFactors(axis))
            CollectionAssert.AreEqual(a.RowContribution(axis), b.RowContribution(axis)) : CollectionAssert.AreEqual(a.ColContribution(axis), b.ColContribution(axis))
        Next
        Dim projection = MultivariateComponentProjectionPolicy.SimpleCa(unlabelledInput, a, numerical)
        CollectionAssert.AreEqual(Enumerable.Range(2, expected.GetLength(0)).ToArray(), projection.Input.SourceRowIds)
        For j = 0 To expected.GetLength(1) - 1
            Assert.AreEqual(j, unlabelledInput.ResultColumn(j))
            Assert.AreEqual(CType(j, Integer?), projection.Axis(MultivariateSemanticAxis.ContingencyColumns).Items(j).SourcePosition)
        Next
        Dim tables = MultivariateComponentProjectionPolicy.CaReport(projection, numerical, CorrespondenceReport.CoreResultTables(a, "N/A")).LegacyTables()
        Dim table = tables(0).ToOutputModel()
        For i = 0 To expected.GetLength(0) - 1
            For j = 0 To expected.GetLength(1) - 1
                Assert.AreEqual(expected(i, j), CInt(table.Values(table.TitleRows + table.HeaderTopRows + i, table.HeaderLeftColumns + j)), "The analyzed worksheet table consumes the same admitted integer counts.")
            Next
        Next
        Dim warnings = WindowsMultivariateWorkflowAdapter.AppendCorrespondenceChartWarnings(projection, a, tables)
        Assert.AreEqual(If(shape = 0, 0, 3), warnings.Count, "One-axis rectangular tables retain their unavailable map/axis-2 warnings.")
    End Sub

    <TestMethod>
    Public Sub OwnerTableMatchesIndependentBaseRInertiasAndCapturesActualCoreCoordinates()
        Dim input As MultivariateContingencyInput = Nothing, counts(,) As Integer = Nothing
        Dim model = Prepare(Acquired(CorrespondenceInputRouteTests.Counts(0), False), False, input, counts)
        Dim expected = {0.074759105885755711R, 0.010017180512228779R, 0.00041357407985622498R}
        Assert.AreEqual(3, model.FactorCount)
        For axis = 0 To expected.Length - 1
            Assert.AreEqual(expected(axis), model.Eigenvalues(axis), 0.000000000001R, "Independent installed base-R standardized-residual SVD.")
        Next
        Assert.AreEqual(16.441643072223254R, model.Eigenvalues.Sum() * 193, 0.000000001R)
        Dim directory = Environment.GetEnvironmentVariable("BESH_CHART_SEMANTIC_CAPTURE")
        If String.IsNullOrEmpty(directory) Then Return
        IO.Directory.CreateDirectory(directory)
        Dim lines As New List(Of String) From {"kind,index,axis,value"}
        For axis = 0 To model.FactorCount - 1
            lines.Add("eigenvalue,0," & axis & "," & model.Eigenvalues(axis).ToString("R", CultureInfo.InvariantCulture))
            For i = 0 To model.rowNames.Length - 1
                lines.Add("row," & i & "," & axis & "," & model.RowFactors(axis)(i).ToString("R", CultureInfo.InvariantCulture))
            Next
            For j = 0 To model.ColumNames.Length - 1
                lines.Add("column," & j & "," & axis & "," & model.ColFactors(axis)(j).ToString("R", CultureInfo.InvariantCulture))
            Next
        Next
        File.WriteAllLines(Path.Combine(directory, "owner-table-core.csv"), lines)
        Dim projection = MultivariateComponentProjectionPolicy.SimpleCa(input, model, counts)
        Dim tables = MultivariateComponentProjectionPolicy.CaReport(projection, counts, CorrespondenceReport.CoreResultTables(model, "N/A")).LegacyTables()
        Dim report As New List(Of String)
        For Each table In tables
            Dim output = table.ToOutputModel()
            report.Add("TABLE|" & output.TitleRows & "|" & output.HeaderTopRows & "|" & output.HeaderLeftColumns & "|" & output.Values.GetLength(0) & "|" & output.Values.GetLength(1))
            For Each value In output.Values
                If value Is Nothing Then
                    report.Add("Nothing")
                ElseIf TypeOf value Is Double Then
                    report.Add("Double:" & BitConverter.DoubleToInt64Bits(CDbl(value)).ToString("X16", CultureInfo.InvariantCulture))
                Else
                    report.Add(value.GetType().FullName & ":" & Convert.ToString(value, CultureInfo.InvariantCulture))
                End If
            Next
        Next
        File.WriteAllLines(Path.Combine(directory, "owner-table-ca-report.txt"), report)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub OwnerTablePreparedCoordinatesReachActualChartWithIndividualPercentCaptions(labelled As Boolean)
        Dim input As MultivariateContingencyInput = Nothing, counts(,) As Integer = Nothing
        Dim model = Prepare(Acquired(CorrespondenceInputRouteTests.Counts(0), labelled), labelled, input, counts)
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands
        graphics.CorrespondenceAnalysisPlotExcel.CorrespondencePlot(model, commands.Native(Of InteropExcel.Worksheet)())
        LegacyInteropChartCommandTests.Bits(model.ColFactors(0), commands.Series(0).X)
        LegacyInteropChartCommandTests.Bits(model.ColFactors(1), commands.Series(0).Y)
        LegacyInteropChartCommandTests.Bits(model.RowFactors(0), commands.Series(1).X)
        LegacyInteropChartCommandTests.Bits(model.RowFactors(1), commands.Series(1).Y)
        Assert.AreEqual(MultivariateChartPresentation.CorrespondenceCaption(model.Percents(0, 0), 1), commands.AxisTitleValues(-1))
        Assert.AreEqual(MultivariateChartPresentation.CorrespondenceCaption(model.Percents(1, 0), 2), commands.AxisTitleValues(-2))
        Assert.AreEqual(model.rowNames(0), commands.Series(1).Labels(1))
        Assert.AreEqual(model.rowNames(4), commands.Series(1).Labels(5))
        Assert.AreEqual(model.ColumNames(0), commands.Series(0).Labels(1))
        Assert.AreEqual(model.ColumNames(3), commands.Series(0).Labels(4))
        Assert.AreEqual(1, commands.Allocations) : Assert.AreEqual(0, commands.Deletes)
        LegacyInteropChartCommandTests.Capture("owner-table-ca-" & labelled & ".txt", commands)
    End Sub

    <DataTestMethod><DataRow("not a count")><DataRow("2147483648")>
    Public Sub ShippingPreparationPreservesExistingWindowsConversionErrors(value As String)
        Dim data = Acquired(CorrespondenceInputRouteTests.Counts(1), False), input As MultivariateContingencyInput = Nothing, counts(,) As Integer = Nothing
        data.FinalData(0, 0) = value
        Dim expected As Exception = Nothing, actual As Exception = Nothing
        Try
            Dim unused = CInt(data.FinalData(0, 0))
        Catch ex As Exception
            expected = ex
        End Try
        Try
            Prepare(data, False, input, counts)
        Catch ex As Exception
            actual = ex
        End Try
        Assert.IsNotNull(expected) : Assert.IsNotNull(actual)
        Assert.AreEqual(expected.GetType(), actual.GetType()) : Assert.AreEqual(expected.Message, actual.Message)
    End Sub

    <DataTestMethod><DataRow(0)><DataRow(1)><DataRow(2)>
    Public Sub InvalidMassAndNegativeTablesRetainOwningCoreBehavior(caseNumber As Integer)
        Dim invalid As Integer(,)
        Select Case caseNumber
            Case 0 : invalid = New Integer(,) {{0, 0}, {0, 0}}
            Case 1 : invalid = New Integer(,) {{0, 0}, {3, 5}}
            Case Else : invalid = New Integer(,) {{-1, 4}, {3, 5}}
        End Select
        Dim input As MultivariateContingencyInput = Nothing, converted(,) As Integer = Nothing
        Dim errorMessage = Assert.ThrowsException(Of ArgumentException)(
            Function() Prepare(Acquired(invalid, False), False, input, converted)).Message
        CollectionAssert.AreEqual(invalid, converted)
        StringAssert.Contains(errorMessage, If(caseNumber = 2, "cannot be negative", "requires positive row and column margins"))
        Console.WriteLine("CA1_INVALID_INPUT|" & caseNumber & "|" & errorMessage)
    End Sub
End Class
