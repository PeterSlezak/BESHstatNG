Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class CoxApplicationServiceTests
    <DataTestMethod>
    <DataRow(TieMethod.Breslow)>
    <DataRow(TieMethod.Efron)>
    <DataRow(TieMethod.Exact)>
    Public Sub StratifiedHandControlRetainsRiskSetsAndEventFreeStratum(ties As TieMethod)
        Dim data = Range({
            Row(1, 1, 1, "A"), Row(2, 0, 0, "A"),
            Row(3, 1, 1, "B"), Row(4, 0, 0, "B"),
            Row(5, 1, 0, "C"), Row(6, 0, 1, "C"), Row(0, 0, 2, "D")})
        Dim fit = Run(data, Settings(ties, stratum:=3))
        Assert.AreEqual(CoxFitStatus.Converged, fit.FitStatus)
        Assert.IsNull(fit.WriteBlockReason)
        Assert.AreEqual(Math.Log(2), Number(fit, "coefficients", 1, 1), 0.000002R)
        Assert.AreEqual(2.0R, Number(fit, "coefficients", 1, 5), 0.000004R)
        Assert.AreEqual(1.5R, Number(fit, "covariance", 1, 1), 0.000003R)
        Assert.AreEqual(-3 * Math.Log(2), Number(fit, "fit", 12, 1), 0.000000000001R)
        Assert.AreEqual(2 * Math.Log(2) - 3 * Math.Log(3), Number(fit, "fit", 13, 1), 0.000000000001R)
        Assert.AreEqual("D", Cell(fit, "strata", 4, 0))
        Assert.AreEqual(1, Cell(fit, "strata", 4, 1))
        Assert.AreEqual(0, Cell(fit, "strata", 4, 2))
    End Sub

    <DataTestMethod>
    <DataRow(TieMethod.Breslow, 2.0R)>
    <DataRow(TieMethod.Efron, 2.0R)>
    <DataRow(TieMethod.Exact, 3.0R)>
    Public Sub BalancedTiesKeepTheTieSpecificInformationAndZeroStatistics(ties As TieMethod, variance As Double)
        Dim data = Range({Row(1, 1, 0), Row(1, 1, 1), Row(2, 0, 0), Row(2, 0, 1)})
        Dim fit = Run(data, Settings(ties))
        Assert.AreEqual(CoxFitStatus.Converged, fit.FitStatus)
        Assert.AreEqual(0.0R, Number(fit, "coefficients", 1, 1), 0.000000000001R)
        Assert.AreEqual(1.0R, Number(fit, "coefficients", 1, 5), 0.000000000001R)
        Assert.AreEqual(variance, Number(fit, "covariance", 1, 1), 0.000000000001R)
        Assert.AreEqual(0.0R, Number(fit, "tests", 2, 1), 0.000000000001R)
        Assert.AreEqual(1.0R, Number(fit, "tests", 2, 3), 0.000000000001R)
    End Sub

    <DataTestMethod>
    <DataRow(TieMethod.Breslow, 0.5R)>
    <DataRow(TieMethod.Efron, 7.0R / 12.0R)>
    <DataRow(TieMethod.Exact, 0.5R)>
    Public Sub FittedBaselineUsesAcceptedTiedIncrement(ties As TieMethod, expectedHazard As Double)
        Dim data = Range({Row(1, 1, 0), Row(1, 1, 1), Row(2, 0, 0), Row(2, 0, 1)})
        Dim request = Prediction({"X"}, {Row(1)}, {1.0R, 0.0R})
        Dim fit = Run(data, Settings(ties).WithPrediction(request))
        Assert.AreEqual("Overall", Cell(fit, "baseline", 1, 0))
        Assert.AreEqual(1.0R, Number(fit, "baseline", 1, 1))
        Assert.AreEqual(expectedHazard, Number(fit, "baseline", 1, 2), 0.000000000001R)
        Assert.AreEqual(Math.Exp(-expectedHazard), Number(fit, "baseline", 1, 3), 0.000000000001R)
        Assert.AreEqual(expectedHazard, Number(fit, "profile-predictions", 1, 7), 0.000000000001R)
        Assert.AreEqual(1.0R, Number(fit, "profile-predictions", 2, 8))
        If ties = TieMethod.Exact Then StringAssert.Contains(CStr(Cell(fit, "baseline", 3, 0)), "Breslow baseline approximation")
    End Sub

    <TestMethod>
    Public Sub RiskSetsProfileSlotsAndStepVerticesAreDistinctAxes()
        Dim beforeEvent = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(1.0R) - 1L)
        Dim afterEvent = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(1.0R) + 1L)
        Dim timeSlots = {1.0R, 0.0R, 1.0R, 2.0R, beforeEvent, afterEvent, 8.0R}
        Dim data = Range({Row(1, 1, 1, "A"), Row(2, 0, 0, "A"),
            Row(3, 1, 1, "B"), Row(4, 0, 0, "B"), Row(5, 1, 0, "C"), Row(6, 0, 1, "C"), Row(0, 0, 2, "D")})
        Dim request = Prediction({"Stratum", "X"}, {Row("A", 0), Row("A", 1), Row("B", 1), Row("D", 1)}, timeSlots)
        Dim options = Settings(TieMethod.Breslow, stratum:=3).WithPrediction(request)
        Dim fit = Run(data, options)
        Assert.AreEqual(CoxFitStatus.Converged, fit.FitStatus)
        Assert.AreEqual(1 / 3.0R, Number(fit, "baseline", 1, 2), 0.000001R)
        Assert.AreEqual(0.0R, Number(fit, "baseline", 7, 2), 0.000001R)
        Assert.AreEqual("D", Cell(fit, "baseline", 7, 0))
        Dim values = fit.Tables.Single(Function(table) table.Id = "table-cox-profile-predictions").Model.Values
        CollectionAssert.AreEqual(timeSlots, Enumerable.Range(1, 7).Select(Function(i) CDbl(values(i, 6))).ToArray())
        CollectionAssert.AreEqual(Enumerable.Range(1, 7).ToArray(),
                                  Enumerable.Range(1, 7).Select(Function(i) CInt(values(i, 5))).ToArray())
        Assert.AreEqual(81, CInt(values(1, 2)))
        Assert.AreEqual(2, CInt(values(1, 3)))
        Assert.AreEqual(82, CInt(values(8, 2)))
        Assert.AreEqual(3, CInt(values(8, 3)))
        Assert.AreEqual("Profiles", CStr(values(1, 1)))
        Assert.AreEqual(Math.Exp(-1 / 3.0R), CDbl(values(1, 8)), 0.000001R)
        Assert.AreEqual(1.0R, CDbl(values(5, 8)))
        Assert.AreEqual(Math.Exp(-1 / 3.0R), CDbl(values(6, 8)), 0.000001R)
        Assert.IsTrue(CBool(values(7, 9)))
        Assert.AreEqual(Math.Exp(-2 / 3.0R), CDbl(values(8, 8)), 0.000001R)
        Assert.AreEqual(1.0R, CDbl(values(15, 8)))
        Assert.AreEqual(1.0R, CDbl(values(28, 8)))
        Dim steps = fit.Tables.Single(Function(table) table.Id = "table-cox-survival-vertices").Model.Values
        CollectionAssert.AreEqual({0.0R, 1.0R, 1.0R, 2.0R, 2.0R},
                                  Enumerable.Range(1, 5).Select(Function(i) CDbl(steps(i, 3))).ToArray())
        Assert.AreEqual(1.0R, CDbl(steps(2, 5)))
        Assert.AreEqual(Math.Exp(-1 / 3.0R), CDbl(steps(3, 5)), 0.000001R)
        Assert.AreEqual(2.0R, CDbl(steps(5, 3)))

        Dim pooled = Run(data, Settings(TieMethod.Breslow))
        Assert.AreEqual(1 / 9.0R, Number(pooled, "baseline", 1, 2), 0.000001R)
        Assert.AreEqual(11 / 18.0R, Number(pooled, "baseline", 3, 2), 0.000001R)
    End Sub

    <TestMethod>
    Public Sub TimeZeroAndCoincidentCensorUsePostEventSurvival()
        Dim data = Range({Row(0, 1, 1, "A"), Row(0, 0, 0, "A"),
            Row(3, 1, 1, "B"), Row(4, 0, 0, "B"), Row(5, 1, 0, "C"), Row(6, 0, 1, "C")})
        Dim request = Prediction({"Stratum", "X"}, {Row("A", 1)}, {0.0R, Double.Epsilon})
        Dim fit = Run(data, Settings(TieMethod.Breslow, stratum:=3).WithPrediction(request))
        Assert.AreEqual(Math.Exp(-2 / 3.0R), Number(fit, "profile-predictions", 1, 8), 0.000001R)
        Assert.AreEqual(Number(fit, "profile-predictions", 1, 8), Number(fit, "profile-predictions", 2, 8))
        Assert.IsFalse(CBool(Cell(fit, "profile-predictions", 1, 9)))
        Assert.IsTrue(CBool(Cell(fit, "profile-predictions", 2, 9)))
        Assert.AreEqual(0.0R, Number(fit, "survival-vertices", 1, 3))
        Assert.AreEqual(0.0R, Number(fit, "survival-vertices", 2, 3))
        Assert.AreEqual(0.0R, Number(fit, "survival-vertices", 3, 3))
        Assert.AreEqual(1.0R, Number(fit, "survival-vertices", 2, 5))
        Assert.AreEqual(Math.Exp(-1 / 3.0R), Number(fit, "survival-vertices", 3, 5), 0.000001R)
    End Sub

    <TestMethod>
    Public Sub InvalidProfileRequestsPreserveUsableFitAndBaseline()
        Dim data = Range({Row(1, 1, 1, "A"), Row(2, 0, 0, "A"), Row(3, 1, 1, "B"),
            Row(4, 0, 0, "B"), Row(5, 1, 0, "C"), Row(6, 0, 1, "C")})
        Dim options = Settings(TieMethod.Breslow, stratum:=3)
        Dim refusals = {
            New With {.Request = Prediction({"Stratum", "X"}, {Row("a", 0)}, {1.0R}), .Code = "cox.prediction.stratum"},
            New With {.Request = Prediction({"Stratum", "X"}, {Row("A", Nothing)}, {1.0R}), .Code = "cox.prediction.design"},
            New With {.Request = Prediction({"Stratum", "X"}, {Row("A", "NaN")}, {1.0R}), .Code = "cox.prediction.design"},
            New With {.Request = Prediction({"Stratum", "X"}, {Row("A", 2000)}, {1.0R}), .Code = "cox.prediction.precision"},
            New With {.Request = Prediction({"NotStratum", "X"}, {Row("A", 1)}, {1.0R}), .Code = "cox.prediction.stratum-header"}}
        For Each refusal In refusals
            Dim fit = Run(data, options.WithPrediction(refusal.Request))
            Assert.AreEqual(CoxFitStatus.Converged, fit.FitStatus)
            Assert.IsNull(fit.WriteBlockReason)
            Assert.IsTrue(fit.Tables.Any(Function(table) table.Id = "table-cox-baseline"))
            Assert.IsFalse(fit.Tables.Any(Function(table) table.Id = "table-cox-profile-predictions"))
            Assert.IsTrue(fit.Document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(item) item.Code = refusal.Code), refusal.Code)
        Next
        Assert.ThrowsException(Of ArgumentException)(Sub() Prediction({"X"}, {Row(0)}, {Double.PositiveInfinity}))
    End Sub

    <TestMethod>
    Public Sub NewProfileUsesFittedFactorPolynomialAndInteractionOrder()
        Dim rows As New List(Of Object())()
        Dim candidateValues = {Row(1, "Reference"), Row(2, "Reference"), Row(0, "Active"), Row(1, "Active")}
        For i = 0 To candidateValues.Length - 1
            For j = 0 To 2
                Dim stratum = $"S{i}-{j}"
                Dim candidateEvent = j < 2
                rows.Add(Row(If(candidateEvent, 2, 1), If(candidateEvent, 0, 1), 0, stratum, "Reference"))
                rows.Add(Row(If(candidateEvent, 1, 2), If(candidateEvent, 1, 0), candidateValues(i)(0), stratum, candidateValues(i)(1)))
            Next
        Next
        Dim data = Range(rows.ToArray())
        data.Rows(0).Add(SpreadsheetCellValue.TextCell("Treatment"))
        Dim options = Settings(TieMethod.Breslow, stratum:=3)
        Dim config = options.Model
        config.PredictorColumnIndices = {2, 4}
        config.CategoricalColumnIndices = {4}
        config.FormulaText = "'X' + 'X'^2 + factor('Treatment', ref=1) + 'X':factor('Treatment', ref=1)"
        options = New CoxAnalysisOptions(config, 1, 3, options.Options)
        Dim request = Prediction({"Treatment", "Stratum", "X"}, {Row("Active", "S0-0", 3), Row("Reference", "S0-0", 0)}, {1.0R})
        Dim fit = Run(data, options.WithPrediction(request))
        Assert.AreEqual(CoxFitStatus.Converged, fit.FitStatus)
        ' eta(1, reference), eta(2, reference), eta(0, active), eta(1, active) all equal ln(2).
        ' The linear, quadratic and interaction slopes are 3ln(2)/2, -ln(2)/2 and -ln(2).
        ' Thus eta(3, active) is -2ln(2), its risk is 1/4, and S0-0 has H0 = 1/3.
        Assert.AreEqual(1 / 12.0R, Number(fit, "profile-predictions", 1, 7), 0.000002R)
        Assert.AreEqual(1 / 3.0R, Number(fit, "profile-predictions", 2, 7), 0.000002R)
    End Sub

    <TestMethod>
    Public Sub ReceiptRejectsForgedRowsTermsStrataAndProfileTimeSlots()
        Dim data = Range({Row(1, 1, 1, "A"), Row(2, 0, 0, "A"), Row(3, 1, 1, "B"),
            Row(4, 0, 0, "B"), Row(5, 1, 0, "C"), Row(6, 0, 1, "C"), Row(7, 0, Nothing, "A")})
        Dim request = Prediction({"X", "Stratum"}, {Row(1, "A"), Row(0, "B")}, {2.0R, 1.0R, 1.0R})
        Dim options = Settings(TieMethod.Efron, stratum:=3, residuals:=True).WithPrediction(request)
        Dim result = Run(data, options)
        Dim doc = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(result.Document))
        Assert.IsTrue(CoxApplicationService.ValidateArtifactReceipt(result.Input, request, doc))
        Dim otherTimes = Prediction({"X", "Stratum"}, {Row(1, "A"), Row(0, "B")}, {1.0R, 1.0R, 2.0R})
        Dim otherStratum = Prediction({"X", "Stratum"}, {Row(1, "C"), Row(0, "B")}, {2.0R, 1.0R, 1.0R})
        Assert.IsFalse(CoxApplicationService.ValidateArtifactReceipt(result.Input, otherTimes, doc))
        Assert.IsFalse(CoxApplicationService.ValidateArtifactReceipt(result.Input, otherStratum, doc))
        Assert.IsFalse(CoxApplicationService.ValidateArtifactReceipt(result.Input, Nothing, doc))
        Assert.IsFalse(CoxApplicationService.ValidateArtifactReceipt(result.Input, request,
            ChangeCell(doc, "profile-predictions", 1, 2, 82)))
        Assert.IsFalse(CoxApplicationService.ValidateArtifactReceipt(result.Input, request,
            ChangeCell(doc, "profile-predictions", 2, 8, 0.0R)))
        Assert.IsFalse(CoxApplicationService.ValidateArtifactReceipt(result.Input, request,
            ChangeCell(doc, "survival-vertices", 2, 3, 1.5R)))
        Assert.IsFalse(CoxApplicationService.ValidateArtifactReceipt(result.Input, request,
            ChangeCell(doc, "schoenfeld", 1, 0, 37)))
        Assert.IsFalse(CoxApplicationService.ValidateArtifactReceipt(result.Input, request,
            ChangeCell(doc, "observations", 1, 1, 37)))
        Assert.IsFalse(CoxApplicationService.ValidateArtifactReceipt(result.Input, request,
            ChangeCell(doc, "exclusions", 1, 0, 37)))
        Assert.IsFalse(CoxApplicationService.ValidateArtifactReceipt(result.Input, request,
            ChangeCell(doc, "coefficients", 1, 0, "Other term")))
    End Sub

    Private Shared Function ChangeCell(document As OutputDocument, key As String, row As Integer, column As Integer, value As Object) As OutputDocument
        Dim table = document.Artifacts.OfType(Of OutputTableArtifact)().Single(Function(artifact) artifact.Id = "table-cox-" & key)
        Dim model = table.Model
        model.Values(row, column) = value
        Dim changed As New OutputTableArtifact(table.Id, model, table.Caption)
        Return New OutputDocument(document.Artifacts.Select(Function(artifact) If(artifact.Id = table.Id, changed, artifact)))
    End Function

    <TestMethod>
    Public Sub JointOmissionsAndTiedEventKeysUsePhysicalWorksheetRows()
        Dim data = Range({
            Row(1, 1, 1, "A"), Row(2, 0, 0, "A"),
            Row(1, 1, 1, "B"), Row(2, 0, 0, "B"),
            Row(1, 1, 0, "C"), Row(2, 0, 1, "C"),
            Row(4, 0, Nothing, "A"), Row(5, 0, 1, Nothing),
            Row(6, 0, 8, "D")})
        Dim options = Settings(TieMethod.Efron, stratum:=3, residuals:=True)
        Dim prepared = CoxApplicationService.Prepare(data, options)
        Assert.IsTrue(prepared.Success)
        CollectionAssert.AreEqual({42, 43}, prepared.Data.ExcludedRowIds.ToArray())
        Dim fit = CoxApplicationService.Run(prepared.Data, options)
        Assert.AreEqual(CoxFitStatus.Converged, fit.FitStatus)
        Dim score = fit.Tables.Single(Function(table) table.Id = "table-cox-score").Model.Values
        CollectionAssert.AreEqual({36, 37, 38, 39, 40, 41, 44}, Enumerable.Range(1, 7).
            Select(Function(row) CInt(score(row, 0))).ToArray())
        Dim schoenfeld = fit.Tables.Single(Function(table) table.Id = "table-cox-schoenfeld").Model.Values
        CollectionAssert.AreEqual({36, 38, 40}, Enumerable.Range(1, 3).Select(Function(row) CInt(schoenfeld(row, 0))).ToArray())
        Assert.AreEqual("X", schoenfeld(0, 4))
        Assert.AreEqual(0.0R, Number(fit, "cox-snell", 7, 4), 0.000000000001R)
    End Sub

    <TestMethod>
    Public Sub InvalidCellsAndExactOptionsFailBeforeFit()
        Dim data = Range({Row(Nothing, 1.5R, 1), Row(-1, 1, 0), Row(0, SpreadsheetCellValue.ErrorCell("#N/A", "native"), 0)})
        Dim parsed = CoxApplicationService.Prepare(data, Settings(TieMethod.Breslow))
        Assert.IsFalse(parsed.Success)
        For Each expected In {"cox.status", "cox.time", "model.cell-error"}
            Assert.IsTrue(parsed.Validation.Issues.Any(Function(issue) issue.Code = expected))
        Next
        Assert.AreEqual(36, parsed.Validation.Issues.Single(Function(issue) issue.Code = "cox.status").WorksheetRow)
        Assert.AreEqual(9, parsed.Validation.Issues.Single(Function(issue) issue.Code = "cox.status").WorksheetColumn)
        Dim balanced = Range({Row(1, 1, 0), Row(1, 1, 1), Row(2, 0, 0), Row(2, 0, 1)})
        parsed = CoxApplicationService.Prepare(balanced, Settings(TieMethod.Exact, residuals:=True))
        Assert.IsFalse(parsed.Success)
        Assert.IsTrue(parsed.Validation.Issues.Any(Function(issue) issue.Code = "cox.exact-diagnostics"))
        parsed = CoxApplicationService.Prepare(balanced, Settings(TieMethod.Breslow, starts:={0.0R, 1.0R}))
        Assert.IsFalse(parsed.Success)
        Assert.IsTrue(parsed.Validation.Issues.Any(Function(issue) issue.Code = "survival.cox.starts.count"))
    End Sub

    <TestMethod>
    Public Sub FailedFitsKeepSampleAndBlockWriting()
        Dim data = Range({Row(1, 0, 0), Row(2, 0, 1)})
        Dim fit = Run(data, Settings(TieMethod.Breslow))
        AssertFailure(fit, CoxFitStatus.NoEvents)
        data = Range({Row(1, 1, 1), Row(2, 0, 0), Row(3, 0, 0)})
        fit = Run(data, Settings(TieMethod.Efron))
        AssertFailure(fit, CoxFitStatus.MonotoneLikelihood)
        data = Range({Row(1, 1, 1, "A"), Row(2, 0, 1, "A"), Row(3, 1, 0, "B"), Row(4, 0, 0, "B")})
        fit = Run(data, Settings(TieMethod.Breslow, stratum:=3))
        AssertFailure(fit, CoxFitStatus.NoInformation)
        data = Range({Row(1, 1, 1, "A"), Row(2, 0, 0, "A"), Row(3, 1, 1, "B"), Row(4, 0, 0, "B"), Row(5, 1, 0, "C"), Row(6, 0, 1, "C")})
        fit = Run(data, Settings(TieMethod.Breslow, stratum:=3, iterations:=1))
        AssertFailure(fit, CoxFitStatus.IterationLimit)
        Assert.AreEqual(1.0R, Number(fit, "fit", 10, 1))
    End Sub

    <TestMethod>
    Public Sub CapturedOptionsAndPreparedDesignCannotDrift()
        Dim source = Range({Row(1, 1, 0), Row(1, 1, 1), Row(2, 0, 0), Row(2, 0, 1)})
        Dim options = Settings(TieMethod.Breslow, starts:={0.2R})
        options.Starts(0) = Double.NaN
        options.Options.Ties = TieMethod.Exact
        options.Model.PredictorColumnIndices(0) = 0
        Dim parsed = CoxApplicationService.Prepare(source, options)
        Assert.IsTrue(parsed.Success)
        Dim changed = New CoxAnalysisOptions(New SpreadsheetModelParseOptions With {
            .Header = SpreadsheetHeaderMode.None, .IncludeIntercept = False, .PredictorColumnIndices = {2}}, 1, -1, New CoxOptions())
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() CoxApplicationService.Run(parsed.Data, changed))
        Dim token As New CancellationToken(True)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() CoxApplicationService.Run(parsed.Data, options, token))
    End Sub

    <TestMethod>
    Public Sub TextFactorReferencesRemainStableAcrossJointOmissions()
        Dim data = Range({Row(1, Nothing, "Dropped"), Row(1, 1, "Reference"), Row(1, 1, "Active"),
                          Row(2, 0, "Reference"), Row(2, 0, "Active")})
        Dim config As New SpreadsheetModelParseOptions With {
            .Header = SpreadsheetHeaderMode.Required, .Missing = SpreadsheetIncompleteObservationPolicy.Skip,
            .IncludeIntercept = False, .PredictorColumnIndices = {2}, .CategoricalColumnIndices = {2},
            .FormulaText = "factor(A, ref=2)", .MaximumExpandedColumns = 1}
        Dim options = New CoxAnalysisOptions(config, 1, -1, New CoxOptions())
        Dim fit = Run(data, options)
        Assert.AreEqual(CoxFitStatus.Converged, fit.FitStatus)
        Assert.AreEqual("X[3]", Cell(fit, "coefficients", 1, 0))
        Assert.AreEqual("Reference", Cell(fit, "coding", 1, 2))
        Assert.AreEqual(True, Cell(fit, "coding", 1, 3))
        Assert.AreEqual("Active", Cell(fit, "coding", 2, 2))

        config.FormulaText = "factor(A, ref=1)"
        Dim absent = CoxApplicationService.Prepare(data, New CoxAnalysisOptions(config, 1, -1, New CoxOptions()))
        Assert.IsFalse(absent.Success)
        Assert.IsTrue(absent.Validation.Issues.Any(Function(issue) issue.Code = "cox.reference-unavailable"))

        config.FormulaText = "factor(A) + factor(A)"
        Dim duplicate = CoxApplicationService.Prepare(data, New CoxAnalysisOptions(config, 1, -1, New CoxOptions()))
        Assert.IsFalse(duplicate.Success)
        StringAssert.Contains(duplicate.Validation.Issues.Single().Message, "redundant effect")
    End Sub

    <TestMethod>
    Public Sub Binary64NeighborIsNotTiedForExactCovariance()
        Dim adjacent = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(1.0R) + 1L)
        Dim data = Range({Row(1, 1, 0), Row(adjacent, 1, 1), Row(2, 0, 0), Row(2, 0, 1)})
        Dim fit = Run(data, Settings(TieMethod.Exact))
        Assert.AreEqual(CoxFitStatus.Converged, fit.FitStatus)
        ' Two event risk sets have denominators 2 + 2h and 1 + 2h.
        Dim h = 1 / Math.Sqrt(2)
        Dim first = h / (1 + h)
        Dim second = 2 * h / (1 + 2 * h)
        Dim variance = 1 / (first * (1 - first) + second * (1 - second))
        Assert.AreEqual(Math.Log(h), Number(fit, "coefficients", 1, 1), 0.000002R)
        Assert.AreEqual(variance, Number(fit, "covariance", 1, 1), 0.000000000001R)
    End Sub

    <TestMethod>
    Public Sub StratifiedSandwichAndNinetyPercentBoundsUseOneCapturedAlpha()
        Dim data = Range({Row(1, 1, 1, "A"), Row(2, 0, 0, "A"), Row(3, 1, 1, "B"),
            Row(4, 0, 0, "B"), Row(5, 1, 0, "C"), Row(6, 0, 1, "C")})
        Dim native = Settings(TieMethod.Efron, stratum:=3)
        Dim robust = native.Options
        robust.Alpha = 0.10R
        robust.RobustVariance = True
        robust.IterationDetails = True
        Dim fit = Run(data, New CoxAnalysisOptions(native.Model, 1, 3, robust, {0.4R}))
        Assert.AreEqual(CoxFitStatus.Converged, fit.FitStatus)
        Assert.AreEqual(5 / 6.0R, Number(fit, "covariance", 1, 1), 0.000003R)
        Dim expectedUpper = Math.Exp(Math.Log(2) + 1.6448536269514722R * Math.Sqrt(5 / 6.0R))
        Assert.AreEqual(expectedUpper, Number(fit, "coefficients", 1, 7), 0.00001R)
        Assert.AreEqual(0.9R, Number(fit, "fit", 9, 1), 0.000000000001R)
        Assert.AreEqual(-3 * Math.Log(2), Number(fit, "fit", 12, 1), 0.000000000001R)
        Assert.AreEqual(CInt(Number(fit, "fit", 10, 1)) + 1, fit.Tables.Single(Function(table) table.Id = "table-cox-iterations").RowCount)
    End Sub

    <DataTestMethod>
    <DataRow(TieMethod.Breslow)>
    <DataRow(TieMethod.Efron)>
    Public Sub MonotoneLikelihoodInFittedDirectionBlocksRobustReport(ties As TieMethod)
        Dim data = Range({Row(1, 1, 2, -1, "A"), Row(2, 0, 0, 0, "A"),
                          Row(1, 1, -1, 2, "B"), Row(2, 0, 0, 0, "B"),
                          Row(1, 1, 3, -1, "C"), Row(2, 0, 0, 0, "C"),
                          Row(1, 1, -1, 3, "D"), Row(2, 0, 0, 0, "D")})
        data.Rows(0).Add(SpreadsheetCellValue.TextCell("Site"))
        Dim config As New SpreadsheetModelParseOptions With {.Header = SpreadsheetHeaderMode.Required,
            .ResponseColumnIndex = 0, .PredictorColumnIndices = {2, 3}, .IncludeIntercept = False, .MinimumCompleteRows = 1}
        Dim options = New CoxAnalysisOptions(config, 1, 4, New CoxOptions With {.Ties = ties, .RobustVariance = True})
        AssertFailure(Run(data, options), CoxFitStatus.MonotoneLikelihood)
    End Sub

    <DataTestMethod>
    <DataRow(TieMethod.Breslow, False)>
    <DataRow(TieMethod.Efron, False)>
    <DataRow(TieMethod.Efron, True)>
    <DataRow(TieMethod.Exact, False)>
    Public Sub ProportionalHazardsReusesTheFitAndKeepsNumericProbabilityRoles(ties As TieMethod, robust As Boolean)
        Dim rows = SurvivalWorkflowFixture.Records("Cox|Efron|starts")
        Dim data = Range(rows.Select(Function(r) Row(r.Time, r.Censorship, r.Covariates(0), r.Covariates(1))).ToArray())
        data.Rows(0)(2) = SpreadsheetCellValue.TextCell("x1")
        data.Rows(0)(3) = SpreadsheetCellValue.TextCell("x2")
        Dim design As New SpreadsheetModelParseOptions With {
            .Header = SpreadsheetHeaderMode.Required, .ResponseColumnIndex = 0,
            .PredictorColumnIndices = {2, 3}, .IncludeIntercept = False}
        Dim core As New CoxOptions With {.Ties = ties, .RobustVariance = robust, .ReturnCovariance = True,
            .AllResiduals = ties <> TieMethod.Exact}
        Dim starts = {0.1R, -0.1R}
        Dim withoutPh = Run(data, New CoxAnalysisOptions(design, 1, -1, core, starts))
        core.PHScoreTest = True
        Dim options As New CoxAnalysisOptions(design, 1, -1, core, starts)
        Dim raw = Run(data, options)
        Dim prepared = CoxApplicationService.Prepare(data, options)
        Assert.IsTrue(prepared.Success)
        Dim fit = CoxApplicationService.Run(prepared.Data, options)
        Assert.AreEqual(CoxFitStatus.Converged, fit.FitStatus)
        Assert.IsNull(fit.WriteBlockReason)
        Assert.IsFalse(withoutPh.Tables.Any(Function(table) table.Id = "table-cox-ph"))
        For Each table In withoutPh.Tables
            CollectionAssert.AreEqual(table.Model.Values.Cast(Of Object)().ToArray(),
                fit.Tables.Single(Function(value) value.Id = table.Id).Model.Values.Cast(Of Object)().ToArray(), table.Id)
        Next
        Dim ph = fit.Tables.Single(Function(table) table.Id = "table-cox-ph").Model
        Dim rawPh = raw.Tables.Single(Function(table) table.Id = "table-cox-ph").Model
        CollectionAssert.AreEqual(rawPh.Values.Cast(Of Object)().ToArray(), ph.Values.Cast(Of Object)().ToArray())
        CollectionAssert.AreEqual({2, 4, 6, 8}, ph.PvalueColumns.ToArray())
        Assert.AreEqual("GLOBAL", ph.Values(3, 0))
        Assert.AreEqual(2, ph.Values(3, 9))
        Assert.AreEqual("Global", ph.Values(3, 10))
        Assert.AreEqual("KM p-value", ph.Values(0, 8))
        Dim referencePath = Path.Combine(RegressionWorkflowFixture.Root(), "BESHStat.Excel.Common.Tests", "TestData", "CoxPh",
                                "historical-ph-score-information-v1.csv")
        Dim key = "Cox|" & ties.ToString() & "|starts"
        Dim fixture = File.ReadAllLines(referencePath).Skip(1).Select(Function(line) line.Split(","c)).
            Where(Function(fields) fields(0) = key).ToArray()
        Dim transforms = {"identity", "log", "rank", "km"}
        For rowIndex = 1 To 3
            Dim label = CStr(ph.Values(rowIndex, 0))
            For j = 0 To 3
                Dim transform = transforms(j)
                Dim fields = fixture.Single(Function(entry) entry(1) = transform AndAlso entry(2) = label)
                Assert.AreEqual(Double.Parse(fields(3), CultureInfo.InvariantCulture), CDbl(ph.Values(rowIndex, 1 + j * 2)), 2.0E-9R)
                Assert.AreEqual(Double.Parse(fields(5), CultureInfo.InvariantCulture), CDbl(ph.Values(rowIndex, 2 + j * 2)), 2.0E-9R)
            Next
        Next
        If ties = TieMethod.Exact Then StringAssert.Contains(CStr(ph.Values(4, 0)), "Exact-fitted coefficients")
    End Sub

    <DataTestMethod>
    <DataRow(1, 0.77243169077322815R, 0.67962381618225054R)>
    <DataRow(3, 1.722565389474449R, 0.42261964250848438R)>
    Public Sub ProportionalHazardsUsesAuthoredFactorAndInteractionColumns(reference As Integer,
                                                                          interactionChi As Double, interactionP As Double)
        Dim rows = Enumerable.Range(0, 24).Select(Function(i) Row(1 + (7 * i) Mod 11, If(i Mod 4 = 0, 0, 1),
            ((5 * i) Mod 13 - 6) / 5.0R, {"A", "B", "C"}(i Mod 3), If(i Mod 5 = 0, "small", "large"))).ToArray()
        Dim data As New SpreadsheetRangeData With {.StartRow = 35, .StartColumn = 8, .RowCount = rows.Length + 1,
            .ColumnCount = 5, .WorkbookId = "workbook", .WorksheetId = "worksheet"}
        data.Rows.Add({"Time", "Status", "x1", "Treatment", "Stratum"}.Select(Function(name) SpreadsheetCellValue.TextCell(name)).ToList())
        AddRows(data, rows)
        Dim config As New SpreadsheetModelParseOptions With {
            .Header = SpreadsheetHeaderMode.Required, .ResponseColumnIndex = 0,
            .PredictorColumnIndices = {2, 3}, .CategoricalColumnIndices = {3}, .IncludeIntercept = False,
            .FormulaText = $"'x1' + factor('Treatment', ref={reference}) + 'x1':factor('Treatment', ref={reference})"}
        Dim options As New CoxAnalysisOptions(config, 1, 4,
            New CoxOptions With {.Ties = TieMethod.Efron, .PHScoreTest = True, .Epsilon = 1.0E-12R})
        Dim fit = Run(data, options)
        Assert.AreEqual(CoxFitStatus.Converged, fit.FitStatus)
        Dim model = fit.Tables.Single(Function(t) t.Id = "table-cox-ph").Model
        Dim terms = Enumerable.Range(1, model.Values.GetLength(0) - 2).
            Where(Function(row) Equals("Term", model.Values(row, 10))).ToArray()
        Assert.AreEqual(2, terms.Length)
        Assert.AreEqual(2, model.Values(terms(0), 9))
        Assert.AreEqual(2, model.Values(terms(1), 9))
        Assert.AreEqual("GLOBAL", model.Values(8, 0))
        Assert.AreEqual(5, model.Values(8, 9))
        ' survival 3.8-3 cox.zph(..., transform="km", terms=TRUE, singledf=FALSE).
        Assert.AreEqual(1.8853875761549088R, CDbl(model.Values(terms(0), 7)), 2.0E-9R)
        Assert.AreEqual(0.38957698277544894R, CDbl(model.Values(terms(0), 8)), 2.0E-9R)
        Assert.AreEqual(interactionChi, CDbl(model.Values(terms(1), 7)), 2.0E-9R)
        Assert.AreEqual(interactionP, CDbl(model.Values(terms(1), 8)), 2.0E-9R)
        Assert.AreEqual(13.464183869046648R, CDbl(model.Values(8, 7)), 2.0E-9R)
        Assert.AreEqual(0.0193962422239593R, CDbl(model.Values(8, 8)), 2.0E-9R)
    End Sub

    Private Shared Sub AssertFailure(fit As CoxAnalysisResult, expected As CoxFitStatus)
        Assert.AreEqual(expected, fit.FitStatus)
        Assert.IsNotNull(fit.WriteBlockReason)
        Assert.IsFalse(fit.Tables.Any(Function(table) table.Id = "table-cox-coefficients"))
        Assert.IsTrue(fit.Document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(
            Function(artifact) artifact.Code = CoxAnalysisResult.UnsafeWriteCode AndAlso artifact.Severity = OutputDiagnosticSeverity.Fault))
    End Sub

    Private Shared Function Settings(ties As TieMethod, Optional stratum As Integer = -1,
                                     Optional residuals As Boolean = False, Optional iterations As Integer = 50,
                                     Optional starts As Double() = Nothing) As CoxAnalysisOptions
        Return New CoxAnalysisOptions(New SpreadsheetModelParseOptions With {
            .Header = SpreadsheetHeaderMode.Required, .Missing = SpreadsheetIncompleteObservationPolicy.Skip,
            .ResponseColumnIndex = 0, .PredictorColumnIndices = {2}, .IncludeIntercept = False, .MinimumCompleteRows = 1},
            1, stratum, New CoxOptions With {.Ties = ties, .ReturnCovariance = True, .AllResiduals = residuals,
            .MaximumIterations = iterations}, starts)
    End Function

    Private Shared Function Run(data As SpreadsheetRangeData, options As CoxAnalysisOptions) As CoxAnalysisResult
        Return CoxApplicationService.RunRangeSet(New SpreadsheetRangeSetData With {.Ranges = New List(Of SpreadsheetRangeData) From {data}}, options)
    End Function

    Private Shared Function Cell(fit As CoxAnalysisResult, id As String, row As Integer, column As Integer) As Object
        Return fit.Tables.Single(Function(table) table.Id = "table-cox-" & id).Model.Values(row, column)
    End Function

    Private Shared Function Number(fit As CoxAnalysisResult, id As String, row As Integer, column As Integer) As Double
        Dim value = Cell(fit, id, row, column)
        Assert.IsNotNull(value)
        Return CDbl(value)
    End Function

    Private Shared Function Row(ParamArray values As Object()) As Object()
        Return values
    End Function

    Private Shared Function Range(rows As Object()()) As SpreadsheetRangeData
        Dim data As New SpreadsheetRangeData With {.StartRow = 35, .StartColumn = 8, .RowCount = rows.Length + 1,
            .ColumnCount = rows(0).Length, .WorkbookId = "workbook", .WorksheetId = "worksheet"}
        data.Rows.Add({"Time", "Status", "X", "Stratum"}.Take(data.ColumnCount).Select(Function(name) SpreadsheetCellValue.TextCell(name)).ToList())
        AddRows(data, rows)
        Return data
    End Function

    Private Shared Function Prediction(headers As String(), rows As Object()(), times As Double()) As CoxPredictionRequest
        Dim data As New SpreadsheetRangeData With {.StartRow = 80, .StartColumn = 6, .RowCount = rows.Length + 1,
            .ColumnCount = headers.Length, .WorkbookId = "workbook", .WorksheetId = "profiles", .WorksheetName = "Profiles"}
        data.Rows.Add(headers.Select(Function(name) SpreadsheetCellValue.TextCell(name)).ToList())
        AddRows(data, rows)
        Return New CoxPredictionRequest(New RegressionPredictionRequest(data), times)
    End Function

    Private Shared Sub AddRows(data As SpreadsheetRangeData, rows As Object()())
        For Each values In rows
            Dim cells As New List(Of SpreadsheetCellValue)
            For Each value In values
                If value Is Nothing Then
                    cells.Add(SpreadsheetCellValue.BlankCell())
                ElseIf TypeOf value Is SpreadsheetCellValue Then
                    cells.Add(DirectCast(value, SpreadsheetCellValue))
                ElseIf TypeOf value Is String Then
                    cells.Add(SpreadsheetCellValue.TextCell(CStr(value)))
                Else
                    cells.Add(SpreadsheetCellValue.NumberCell(CDbl(value)))
                End If
            Next
            data.Rows.Add(cells)
        Next
    End Sub
End Class
