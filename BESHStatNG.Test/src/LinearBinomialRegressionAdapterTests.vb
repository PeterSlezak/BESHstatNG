Option Explicit On
Option Strict On
Imports BESHStatNG.Core.WorksheetCompatibility
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.regression, BESHStatNG.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports Udfs = BESHStatNG.WorksheetFunctions

<TestClass>
Public Class LinearBinomialRegressionAdapterTests
    Private NotInheritable Class MemoryWriter
        Inherits ResultTableWriterBase
        Public ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Protected Overrides Sub WriteOutputBlock(block As ResultTableOutputBlock)
            Blocks.Add(block)
        End Sub
    End Class

    <DataTestMethod>
    <DataRow(False)><DataRow(True)>
    Public Sub WindowsLmOptionsAndDeferredPublisherUseActualWeightFit(reordered As Boolean)
        Dim failure As Exception = Nothing
        Dim runner As New Threading.Thread(Sub()
            Try
                Using form As New UiGLM("Linear Model", CInt(HelpTopic.MultipleLinearRegressionLM))
                    form.lbY.Items.Add("Y")
                    form.lbSelectedEffectsList.Items.Add("X")
                    form.cbLmWeightMethod.SelectedIndex = CInt(LinearModelWeightMethod.AbsoluteResidualSd) - 1
                    form.ckLmAuxIntercept.Checked = False
                    form.cbLmSe.SelectedIndex = CInt(LinearModelCovariance.HC3)
                    form.ckLmOutputWeights.Checked = True
                    form.ckResidualsLM.Checked = False
                    Dim weightingKeys = If(reordered, {"Z"}, {"X"})
                    Dim options = form.CaptureLmOptions(weightingKeys)
                    Assert.IsTrue(form.ckIntercept.Checked)
                    Assert.AreEqual(LinearModelWeightScaling.MeanOne, options.Weighting.Scaling)
                    Assert.IsFalse(options.Weighting.IncludeAuxiliaryIntercept)
                    Dim response As Double() = {5, 8, 7, 10, 14, 10, 18, 14, 24, 16}
                    Dim names = If(reordered, {"Y", "X", "Z"}, {"Y", "X"})
                    Dim cells(10, names.Length - 1) As Object
                    For i = 0 To names.Length - 1
                        cells(0, i) = names(i)
                    Next
                    For i = 0 To response.Length - 1
                        Dim x = If(reordered, 10 - i, i + 1)
                        cells(i + 1, 0) = response(x - 1)
                        cells(i + 1, 1) = CDbl(x)
                        If reordered AndAlso i <> 3 Then cells(i + 1, 2) = CDbl(x)
                    Next
                    Dim data As New glmData
                    Dim importer As New WindowsImportOperation(1, Function(index) CoreDataTable.FromObjectMatrix(cells, names), Nothing)
                    importer.ImportInto(0, data)
                    Assert.AreEqual(If(reordered, 9, 10), data.nRows)
                    Dim fitted = form.FitLmWorkbook(data, options, {If(reordered, 2, 1)}, weightingKeys)
                    Assert.AreEqual(2, fitted(False, False).ReportSheets.Count)
                    Dim workbook = fitted(True, True)
                    Assert.AreEqual(1, workbook.ReportSheets.Single(Function(sheet) sheet.Name = "Weighted residual plot").Drawings.Count)
                    Dim recorded As New List(Of Object(,))
                    For Each sheet In workbook.ReportSheets
                        Dim available As Long?, requested As Long, retained As Long, omitted As String = Nothing
                        Dim plan = DeferredWorksheetWorkbook.PlanSheetValues(sheet, available, requested, retained, omitted)
                        Assert.IsNull(omitted)
                        recorded.AddRange(plan.Select(Function(block) DirectCast(block.Artifact, OutputTableArtifact).Model.Values))
                    Next
                    Dim values = recorded.Single(Function(grid) Equals(grid(0, 0), "Initial fitted response"))
                    If Not reordered Then
                        Assert.AreEqual(6.452579827864R, CDbl(values(1, 5)), 1.0E-10R)
                        Assert.IsTrue(recorded.Any(Function(grid) grid.Cast(Of Object)().OfType(Of Double)().
                            Any(Function(value) Math.Abs(value - 0.2834005173893R) < 1.0E-10R)))
                    End If
                    Assert.IsTrue(recorded.Any(Function(grid) grid.Cast(Of Object)().Contains("HC3 Std. Error")))
                    Dim dataSheet = workbook.ReportSheets.Single(Function(sheet) sheet.Name = "Data")
                    Dim budget As Long?, requestedCells As Long, retainedCells As Long, firstOmitted As String = Nothing
                    Dim dataPlan = DeferredWorksheetWorkbook.PlanSheetValues(dataSheet, budget, requestedCells, retainedCells, firstOmitted)
                    Assert.AreEqual(requestedCells, retainedCells)
                    Dim cap As Long? = 27
                    requestedCells = 0 : retainedCells = 0
                    Dim capped = DeferredWorksheetWorkbook.PlanSheetValues(dataSheet, cap, requestedCells, retainedCells, firstOmitted)
                    Assert.AreEqual(27L, retainedCells)
                    Assert.IsNotNull(firstOmitted)
                    Assert.AreEqual(27L, capped.Sum(Function(block) CLng(block.RowCount) * block.ColumnCount))
                    Dim rowIds = DirectCast(dataPlan.Single(Function(block) block.Bounds.StartRow = 2 AndAlso block.Bounds.StartColumn = 1).Artifact,
                                            OutputTableArtifact).Model.Values
                    Dim refitCells(10, 2) As Object
                    refitCells(0, 0) = "Y" : refitCells(0, 1) = "X" : refitCells(0, 2) = "Exported"
                    For i = 1 To 10
                        refitCells(i, 0) = cells(i, 0)
                        refitCells(i, 1) = cells(i, 1)
                    Next
                    For i = 0 To data.nRows - 1
                        Dim row = CInt(rowIds(i, 0))
                        Assert.IsInstanceOfType(values(i + 1, 5), GetType(Double))
                        refitCells(row - 1, 2) = values(i + 1, 5)
                    Next
                    Dim suppliedData As New glmData With {.bWeights = True}
                    importer = New WindowsImportOperation(1,
                        Function(index) CoreDataTable.FromObjectMatrix(refitCells, {"Y", "X", "Exported"}), Nothing)
                    importer.ImportInto(0, suppliedData)
                    form.lbWeights.Items.Add("Exported")
                    form.cbLmWeightMethod.SelectedIndex = CInt(LinearModelWeightMethod.Supplied) - 1
                    Dim supplied = form.CaptureLmOptions(Array.Empty(Of String)())
                    Assert.AreEqual(LinearModelWeightScaling.Original, supplied.Weighting.Scaling)
                    Dim refit = form.FitLmWorkbook(suppliedData, supplied, Array.Empty(Of Integer)(), Array.Empty(Of String)())(True, True)
                    Dim refitBlocks As New List(Of Object(,))
                    For Each sheet In refit.ReportSheets
                        budget = Nothing
                        Dim plan = DeferredWorksheetWorkbook.PlanSheetValues(sheet, budget, requestedCells, retainedCells, firstOmitted)
                        refitBlocks.AddRange(plan.Select(Function(block) DirectCast(block.Artifact, OutputTableArtifact).Model.Values))
                    Next
                    Dim refitValues = refitBlocks.Single(Function(grid) Equals(grid(0, 0), "Initial fitted response"))
                    For row = 1 To data.nRows
                        For col = 5 To 7
                            Assert.AreEqual(CDbl(values(row, col)), CDbl(refitValues(row, col)), 1.0E-12R)
                        Next
                    Next
                    Dim originalCoefficients = recorded.Single(Function(grid) grid.Cast(Of Object)().Contains("HC3 Std. Error"))
                    Dim refitCoefficients = refitBlocks.Single(Function(grid) grid.Cast(Of Object)().Contains("HC3 Std. Error"))
                    Dim originalNumbers = originalCoefficients.Cast(Of Object)().OfType(Of Double)().ToArray()
                    Dim refitNumbers = refitCoefficients.Cast(Of Object)().OfType(Of Double)().ToArray()
                    Assert.AreEqual(originalNumbers.Length, refitNumbers.Length)
                    For i = 0 To originalNumbers.Length - 1
                        Assert.AreEqual(originalNumbers(i), refitNumbers(i), 1.0E-12R)
                    Next
                    Dim controls = form.TabPageOptions_LinearModel.Controls.Cast(Of Windows.Forms.Control)().ToArray()
                    For i = 0 To controls.Length - 1
                        For j = i + 1 To controls.Length - 1
                            Assert.IsFalse(controls(i).Bounds.IntersectsWith(controls(j).Bounds), controls(i).Name & " and " & controls(j).Name)
                        Next
                    Next
                    Assert.IsTrue(form.cbLmWeightMethod.TabIndex < form.lbLmWeightPredictors.TabIndex)
                End Using
            Catch ex As Exception
                failure = ex
            End Try
        End Sub)
        runner.SetApartmentState(Threading.ApartmentState.STA)
        runner.Start()
        Assert.IsTrue(runner.Join(TimeSpan.FromSeconds(15)))
        If failure IsNot Nothing Then Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw()
    End Sub

    <DataTestMethod>
    <DataRow("LM-ordinary", "")><DataRow("LM-alternate", "")><DataRow("Gaussian-ordinary", "")><DataRow("Gaussian-alternate", "")><DataRow("Binomial-ordinary", "")><DataRow("Binomial-alternate", "")>
    <DataRow("LM-ordinary", "sk-SK")><DataRow("LM-alternate", "sk-SK")><DataRow("Gaussian-ordinary", "sk-SK")><DataRow("Gaussian-alternate", "sk-SK")><DataRow("Binomial-ordinary", "sk-SK")><DataRow("Binomial-alternate", "sk-SK")>
    Public Sub ShippingAdapterAndTableWriterConsumeFamilyProjection(name As String, culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim f = LinearBinomialRegressionFixture.Fit(name), linear = name.StartsWith("LM"), alternate = name.EndsWith("alternate")
            Dim req = LinearBinomialRegressionPolicyTests.Request(f, linear, name.StartsWith("Binomial"), alternate, Not (linear AndAlso alternate), vectors:=Not linear OrElse alternate)
            Dim raw As New glmData With {.RowIds = f.Ids, .bOffset = Not linear, .bWeights = Not linear OrElse alternate,
                .OffsetData = f.Offset, .WeightData = f.Weights, .OffsetVarName = "offset", .WeightVarName = "weight"}
            Dim request = WindowsRegressionRequestAdapter.Capture(req.Kind, "y", raw, f.Data, f.Names, req.Primary.Effects, req.Options)
            Dim intent = LinearBinomialRegressionPolicy.Project(request, If(linear AndAlso alternate, TermSumOfSquaresType.TypeI, TermSumOfSquaresType.TypeIII))
            Assert.IsTrue(intent.Validation.IsValid, String.Join("; ", intent.Validation.Diagnostics.Select(Function(d) d.Code & ": " & d.Message)))
            Dim report = Global.BESHStatNG.Excel.Common.LinearBinomialRegressionPolicy.Compose(intent, f.Tables, Enumerable.Range(0, f.Fitted.GetLength(0)).Select(Function(i) f.Fitted(i, 0)).ToArray(), f.Residual, f.Converged, If(linear, 0.05, 0.1))
            CollectionAssert.AreEqual(f.Ids, report.Rows.RowIds)
            Dim oldWriter As New MemoryWriter, projectedWriter As New MemoryWriter
            Dim originalTables As New ProcessListofResultTables(f.Tables), projectedTables As New ProcessListofResultTables(report.LegacyTables())
            originalTables.writeToSheet(oldWriter, True)
            projectedTables.writeToSheet(projectedWriter, True)
            SameBlocks(oldWriter.Blocks, projectedWriter.Blocks)
            oldWriter = New MemoryWriter : projectedWriter = New MemoryWriter
            oldWriter.write(f.Residual) : projectedWriter.write(report.Rows.Residuals)
            SameBlocks(oldWriter.Blocks, projectedWriter.Blocks)
            oldWriter = New MemoryWriter : projectedWriter = New MemoryWriter
            oldWriter.write(Enumerable.Range(0, f.Fitted.GetLength(0)).Select(Function(i) f.Fitted(i, 0)).ToArray(), True)
            projectedWriter.write(report.Rows.Fitted)
            SameBlocks(oldWriter.Blocks, projectedWriter.Blocks)
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    Private Shared Sub SameBlocks(a As List(Of ResultTableOutputBlock), b As List(Of ResultTableOutputBlock))
        Assert.AreEqual(a.Count, b.Count)
        For i = 0 To a.Count - 1
            Assert.AreEqual(a(i).StartRow, b(i).StartRow) : Assert.AreEqual(a(i).StartColumn, b(i).StartColumn)
            Dim x = a(i).Model, y = b(i).Model
            Assert.AreEqual(x.HeaderTopRows, y.HeaderTopRows) : Assert.AreEqual(x.HeaderLeftColumns, y.HeaderLeftColumns)
            Assert.AreEqual(x.TitleRows, y.TitleRows) : Assert.AreEqual(x.FooterRows, y.FooterRows)
            Assert.AreEqual(x.IsResultTable, y.IsResultTable)
            CollectionAssert.AreEqual(x.PvalueColumns, y.PvalueColumns)
            CollectionAssert.AreEqual(x.PvalueCells, y.PvalueCells)
            CollectionAssert.AreEqual(x.Values.Cast(Of Object)().ToArray(), y.Values.Cast(Of Object)().ToArray())
        Next
    End Sub

    <TestMethod>
    Public Sub PostFitClassificationUsesCurrentOptionsAndUnchangedFacade()
        Dim f = LinearBinomialRegressionFixture.Fit("Binomial-ordinary"), request = LinearBinomialRegressionPolicyTests.Request(f, False, True, False)
        Dim y = Enumerable.Range(0, f.Data.GetLength(0)).Select(Function(i) f.Data(i, 0)).ToArray()
        Dim p = Enumerable.Range(0, f.Data.GetLength(0)).Select(Function(i) f.Fitted(i, 0)).ToArray()
        Dim current = request.Options : current.Classification = True : current.Threshold = 0.7
        current.Calibration = True : current.CalibrationBins = 5 : current.ThresholdTable = True : current.Brier = True
        Dim classification = BinaryClassificationReporting.ComposeGlmReport(y, p, f.Weights, current, Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.ComputeWeightedEventRate(y, f.Weights))
        Dim plan As New LinearBinomialClassificationPlan(request, current, classification)
        current.Threshold = 0.1 : current.Calibration = False
        Assert.AreEqual(0.7, plan.Options.Threshold) : Assert.IsFalse(request.Options.Classification)
        CollectionAssert.AreEqual(f.Ids, plan.RowIds)
        CollectionAssert.AreEqual({"ROC", "Calibration"}, plan.ChartHooks.ToArray())
        Dim a As New MemoryWriter, b As New MemoryWriter
        Dim originalTables As New ProcessListofResultTables(classification.LegacyTables()), projectedTables As New ProcessListofResultTables(plan.LegacyTables())
        originalTables.writeToSheet(a, True)
        projectedTables.writeToSheet(b, True)
        SameBlocks(a.Blocks, b.Blocks)
    End Sub

    <TestMethod>
    Public Sub StrictDiagnosticsStayObservationalInShippingAdapter()
        Dim f = RegressionWorkflowFixture.Load("glm_gaussian_full.csv"), raw As New glmData With {.RowIds = f.Ids, .bWeights = True, .WeightData = f.Weights, .WeightVarName = "weight"}
        raw.WeightData(0) = -1
        Dim request = WindowsRegressionRequestAdapter.Capture(RegressionAnalysisKind.LinearModel, "y", raw, f.Data, f.Names,
            RegressionEffectModel.FromProjection(f.Names.Skip(1), New Dictionary(Of String, TermSpec)), New RegressionOptions)
        Dim intent = LinearBinomialRegressionPolicy.Project(request)
        Assert.IsFalse(intent.Validation.IsValid)
        Assert.IsTrue(intent.Validation.Diagnostics.Any(Function(d) d.FieldPath = "weights"))
    End Sub

    <DataTestMethod>
    <DataRow(1)>
    <DataRow(3)>
    Public Sub LinearModelNativePreparationAndWorksheetFunctionsPreserveOfficeHandControl(ssType As Integer)
        Dim response() As Double = {1, 3, 4, 8, 9}
        Dim selected(,) As Object = {{1R, 0R}, {3R, 1R}, {4R, 2R}, {8R, 3R}, {9R, 4R}}
        Dim physicalRows = {4, 5, 7, 8, 9}
        Dim catalog = RegressionVariableCatalog.Build({"X"}, {"X"})
        Dim spec As RegressionFormulaDesignSpec = Nothing, errorMessage As String = Nothing
        Assert.IsTrue(RegressionFormulaParser.TryParseFormulaToDesignSpec("'X'", catalog, spec, errorMessage), errorMessage)
        Dim raw As New glmData With {.FinalData = selected, .nRows = 5, .nCols = 2, .RowIds = physicalRows}
        Dim data(,) As Double = Nothing, names() As String = Nothing, groups As Dictionary(Of String, Integer()) = Nothing
        RegressionDesignCore.BuildExpandedLmDataMatrix(raw, "Y", spec.EffectItems, spec.TermSpecs, True, data, names, groups)
        Dim request = WindowsRegressionRequestAdapter.Capture(RegressionAnalysisKind.LinearModel, "Y", raw, data, names,
            RegressionEffectModel.FromProjection(spec.EffectItems, spec.TermSpecs, True),
            New RegressionOptions With {.Alpha = 0.1, .Residuals = True})
        Dim intent = LinearBinomialRegressionPolicy.Project(request, CType(ssType, TermSumOfSquaresType), groups)
        Assert.IsTrue(intent.Validation.IsValid)
        Dim native As New LinearModel()
        LinearBinomialRegressionPolicy.ConfigureUdfFit(native, request.Options)
        native.Data(request.Primary.Data, request.Primary.Names, request.Primary.RowIds)
        native.Fit(intent.IncludeIntercept, intent.TermGroups, intent.SumOfSquares)
        Dim report = LinearBinomialRegressionPolicy.Compose(intent, native.wrapResults(), native.Fitted, native.AllResiduals_toPrint)
        CollectionAssert.AreEqual(physicalRows, report.Rows.RowIds)
        Assert.AreEqual(0.1R, report.ActualFitAlpha, 0.0R)
        Assert.AreEqual(0.8R, native.results.Coeffs_est(0), 0.00000000001R)
        Assert.AreEqual(2.1R, native.results.Coeffs_est(1), 0.00000000001R)
        Dim scope = If(ssType = 1, "type1", "type3")
        Dim y(4, 0) As Object, x(4, 0) As Object
        For row As Integer = 0 To 4
            y(row, 0) = response(row)
            x(row, 0) = selected(row, 1)
        Next
        Dim handle = Udfs.LinearModelUDFs.LM_FIT(y, x, "X", formula:="'X'", formulaAddressing:="names", alpha:=0.1R)
        Assert.IsInstanceOfType(handle, GetType(String))
        Try
            Dim summary = DirectCast(Udfs.LinearModelUDFs.LM_SUMMARY(handle), Object(,))
            Dim anova = DirectCast(Udfs.LinearModelUDFs.LM_ANOVA(handle, scope), Object(,))
            Assert.AreEqual(0.8R, CDbl(summary(1, 2)), 0.00000000001R)
            Assert.IsTrue(anova.Cast(Of Object)().Any(Function(value) TypeOf value Is Double AndAlso
                Math.Abs(CDbl(value) - 44.1R) < 0.00000000001R))
            Dim folder = Environment.GetEnvironmentVariable("BESHSTAT_LINEAR_MODEL_NATIVE_CAPTURES")
            If Not String.IsNullOrEmpty(folder) Then
                Directory.CreateDirectory(folder)
                Dim artifacts = OutputDocument.FromAnalysis(report.Document).Artifacts.ToList()
                artifacts.Add(New OutputTableArtifact("compiled-worksheet-coefficients", New ResultTableOutputModel(summary)))
                artifacts.Add(New OutputTableArtifact("compiled-worksheet-term-anova", New ResultTableOutputModel(anova)))
                Dim rows(4, 3) As Object
                For row As Integer = 0 To 4
                    rows(row, 0) = physicalRows(row)
                    rows(row, 1) = data(row, 1)
                    rows(row, 2) = native.Fitted(row)
                    rows(row, 3) = native.Residuals(row)
                Next
                artifacts.Add(New OutputTableArtifact("compiled-native-row-axis", New ResultTableOutputModel(rows)))
                File.WriteAllText(Path.Combine(folder, "native-" & scope & ".json"),
                    PortableOutputCodec.WriteDocument(New OutputDocument(artifacts)))
            End If
        Finally
            Udfs.LinearModelUDFs.LM_DROP(handle)
        End Try
    End Sub

    <TestMethod>
    Public Sub LinearModelWorksheetAnovaPreservesTinyOverallAndTermTails()
        Dim y(19, 0) As Object, x(19, 0) As Object
        For i As Integer = 0 To 19
            x(i, 0) = CDbl(i)
            y(i, 0) = 1.0R + 2.0R * i + If(i Mod 2 = 0, 0.01R, -0.01R)
        Next
        Dim handle = Udfs.LinearModelUDFs.LM_FIT(y, x, "X", formula:="'X'", formulaAddressing:="names")
        Assert.IsInstanceOfType(handle, GetType(String))
        Try
            Dim artifacts As New List(Of OutputArtifact)
            For Each scope In {"overall", "type1", "type3"}
                Dim table = DirectCast(Udfs.LinearModelUDFs.LM_ANOVA(handle, scope), Object(,))
                Assert.AreEqual(24117736.5R, CDbl(table(2, 4)), 0.00001R, scope)
                Dim displayedTail = PValuePresentation.FormatForDisplay(1.33258798660923825E-56R,
                    Global.BESHStatNG.AppInfrastructure.AppGlobals.PValuePresentation)
                Assert.AreEqual(displayedTail, CStr(table(2, 5)), scope)
                artifacts.Add(New OutputTableArtifact("compiled-worksheet-tail-" & scope, New ResultTableOutputModel(table)))
            Next
            Dim folder = Environment.GetEnvironmentVariable("BESHSTAT_LINEAR_MODEL_NATIVE_CAPTURES")
            If Not String.IsNullOrEmpty(folder) Then
                Directory.CreateDirectory(folder)
                File.WriteAllText(Path.Combine(folder, "native-tiny-tail.json"),
                    PortableOutputCodec.WriteDocument(New OutputDocument(artifacts)))
            End If
        Finally
            Udfs.LinearModelUDFs.LM_DROP(handle)
        End Try
    End Sub
End Class
