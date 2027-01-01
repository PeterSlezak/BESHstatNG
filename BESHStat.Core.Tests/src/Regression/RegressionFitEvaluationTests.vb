Option Strict On

Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class RegressionFitEvaluationTests
    <TestMethod>
    Public Sub NoInterceptGlmAcceptsOneResidualDegreeOfFreedom()
        Dim fit As New GLM(New Gaussian(), New Identity())
        fit.setVarNames({"Y", "X"})
        fit.data(New Double(,) {{2, 1}, {5, 2}})
        fit.Fit(0)
        Assert.IsTrue(fit.Converged, fit.strError)
        Assert.AreEqual(1, fit.DFresid)
        Assert.AreEqual(2.4R, fit.results.Coeffs_est(0), 1.0E-12R)
    End Sub

    <TestMethod>
    Public Sub NonunitPoissonPriorsCannotBecomeLikelihoodThroughIdentityLink()
        Dim fit As New GLM(New Poisson(), New Identity())
        fit.setVarNames({"Y"})
        fit.data(New Double(,) {{1}, {2}, {4}, {5}}, Weights:={1.0R, 1.0R, 2.0R, 2.0R})
        fit.Fit(1)
        Assert.IsTrue(fit.Converged, fit.strError)
        Assert.AreEqual(3.5R, fit.results.Coeffs_est(0), 1.0E-12R)
        Assert.IsTrue(Double.IsNaN(fit.LogLikelihood))
        Assert.IsTrue(Double.IsNaN(fit.AIC))
    End Sub
    <TestMethod>
    Public Sub LogitLikelihoodUsesUnclippedLinearPredictor()
        Dim fit As New GLM(New Binomial(), New Logit())
        fit.setVarNames({"Y", "X"})
        fit.data(New Double(,) {{0, -100}, {0, -1}, {0, -1}, {1, -1}, {0, 1}, {1, 1}, {1, 1}, {1, 100}})
        fit.Fit(1)
        Assert.IsTrue(fit.Converged, fit.strError)
        ' At beta = log(2), the six interior outcomes contribute four log(2/3) and two log(1/3).
        ' The two correctly classified fixed tails have log probabilities within 2e-30 of zero.
        Assert.AreEqual(4.0R * Math.Log(2.0R / 3.0R) + 2.0R * Math.Log(1.0R / 3.0R), fit.LogLikelihood, 1.0E-10R)
    End Sub

    <TestMethod>
    Public Sub CancelledEvaluationClearsPreviousFitAndCanBeReused()
        Dim fit As New LinearModel()
        fit.Data(New Double(,) {{3, 0}, {2, 1}, {6, 2}, {7, 3}}, {"Y", "X"})
        fit.Fit()
        Dim expected = fit.FitEvaluation.LogLikelihood
        Using scope = BESHStatNG.Core.AppInfrastructure.CoreServices.Regression.UseRequestCancellation(New Threading.CancellationToken(True))
            Assert.ThrowsException(Of OperationCanceledException)(Sub() fit.FitForEvaluation(True))
            Assert.IsNull(fit.FitEvaluation)
        End Using
        Assert.AreEqual(expected, fit.FitForEvaluation(True).LogLikelihood, 1.0E-12R)
    End Sub

    <TestMethod>
    Public Sub LinearEvaluationMatchesFullAndIgnoresWeightUnits()
        Dim fit As New LinearModel()
        Dim data = New Double(,) {{3, 0}, {2, 1}, {6, 2}, {7, 3}}
        Dim weights = {1.0R, 3.0R, 2.0R, 4.0R}
        fit.Data(data, {"Y", "X"}, weights:=weights)
        Dim light = fit.FitForEvaluation(True)
        fit.Fit()
        Assert.AreEqual(light.LogLikelihood, fit.FitEvaluation.LogLikelihood, 1.0E-12R)
        Assert.AreEqual(3, light.ParameterCount)
        fit.Data(data, {"Y", "X"}, weights:=weights.Select(Function(value) value * 1.0E100R).ToArray())
        Assert.AreEqual(light.LogLikelihood, fit.FitForEvaluation(True).LogLikelihood, 1.0E-12R)
    End Sub

    <TestMethod>
    Public Sub BinomialScoreAndFullFitAgreeForNullAndReducedModels()
        For Each link As Link In New Link() {New Logit(), New Probit()}
            For Each matrix As Double(,) In New Double()(,) {New Double(,) {{0}, {1}, {1}, {1}},
                                               New Double(,) {{0, 0}, {1, 0}, {0, 1}, {1, 1}, {1, 1}}}
                Dim fit As New GLM(New Binomial(), link)
                fit.setVarNames(If(matrix.GetLength(1) = 1, {"Y"}, {"Y", "X"}))
                fit.data(matrix)
                Dim light = fit.FitForEvaluation(True)
                fit.Fit(1)
                Dim full = fit.GetFitEvaluation()
                Assert.IsNull(light.Failure)
                Assert.IsNull(full.Failure)
                Assert.AreEqual(matrix.GetLength(1), light.Rank)
                Assert.AreEqual(light.LogLikelihood, full.LogLikelihood, 1.0E-12R)
                Assert.IsTrue(fit.HasReportData)
            Next
        Next
    End Sub
    <DataTestMethod>
    <DataRow(1.0R, -3.5132510775R, -31.8498522605R)>
    <DataRow(1.0E-18R, -666.6577578598R, -694.9943590428R)>
    <DataRow(1000000000000.0R, 438.5830867773R, 410.2464855944R)>
    Public Sub SW1GammaInverseFitsAtNaturalScale(scale As Double, nullAic As Double, fullAic As Double)
        Dim responses = {1.01R, 1.03R, 1.05R, 1.07R, 1.31R, 1.33R, 1.35R, 1.37R}
        For width As Integer = 1 To 2
            Dim data(7, width - 1) As Double
            For row As Integer = 0 To 7
                data(row, 0) = scale * responses(row)
                If width = 2 Then data(row, 1) = If(row < 4, -1.0R, 1.0R)
            Next
            Dim fit As New GLM(New Gamma(), New Inverse())
            fit.setVarNames(If(width = 1, {"Y"}, {"Y", "X"}))
            fit.data(data)
            fit.settingInputs(0.05R, 50, 1.0E-6R)
            Dim light = fit.FitForEvaluation(True)
            fit.Fit(1)
            Dim full = fit.GetFitEvaluation()
            Console.WriteLine($"width={width}, scale={scale}, light AIC={-2 * light.LogLikelihood + 2 * light.ParameterCount}, means={String.Join(",", fit.PredictedResponses)}")
            Assert.IsTrue(fit.Converged, fit.strError)
            Assert.IsNull(light.Failure)
            Assert.IsNull(full.Failure)
            Assert.AreEqual(width + 1, full.ParameterCount)
            Assert.AreEqual(light.LogLikelihood, full.LogLikelihood, 1.0E-10R)
            Assert.AreEqual(If(width = 1, nullAic, fullAic), -2 * full.LogLikelihood + 2 * full.ParameterCount, 1.0E-7R)
            For row As Integer = 0 To 7
                Assert.AreEqual(If(width = 1, 1.19R, If(row < 4, 1.04R, 1.34R)), fit.PredictedResponses(row) / scale, 1.0E-7R)
                Assert.AreEqual(1.0R, fit.LinPred(row) * fit.PredictedResponses(row), 1.0E-12R)
            Next
        Next
    End Sub

    <DataTestMethod>
    <DataRow(False)>
    <DataRow(True)>
    Public Sub SW2LogCountRejectsJointRecessionDirection(fixedNb As Boolean)
        ' On positive rows B=A; on zero rows B=A-1. Neither column alone separates.
        Dim data = New Double(,) {{0, 0, -1}, {0, 1, 0}, {0, 2, 1}, {0, 3, 2},
                                  {2, 0, 0}, {3, 1, 1}, {4, 2, 2}, {5, 3, 3}}
        Dim fit As New GLM(If(fixedNb, DirectCast(New NegativeBinomial(), Family), New Poisson()), New Log())
        fit.setVarNames({"Y", "A", "B"})
        fit.data(data, Offset:={0.1R, -0.1R, 0.1R, -0.1R, 0.2R, 0.0R, -0.1R, -0.1R})
        fit.settingInputs(0.05R, 50, 1.0E-6R)
        Dim light = fit.FitForEvaluation(True)
        fit.Fit(1)
        Console.WriteLine($"NB={fixedNb}, converged={fit.Converged}, LL={fit.LogLikelihood}, light failure={light.Failure}, error={fit.strError}")
        Assert.IsFalse(fit.Converged)
        Assert.AreEqual(LogCountFitStatus.Boundary, fit.CountLikelihoodStatus)
        Assert.IsFalse(fit.HasReportData)
        Assert.IsTrue(Double.IsNaN(fit.LogLikelihood))
        StringAssert.Contains(light.Failure, "finite")
    End Sub

    <TestMethod>
    Public Sub SW3ZipRefusesPoissonBoundary()
        Dim data = New Double(,) {{0}, {0}, {0}, {0}, {0}, {1}, {1}, {1}, {1}, {1}}
        Dim fit As New ZeroInflatedPoisson()
        fit.dataInputs(data, data, {"Y"}, {"Y"})
        fit.settingInputs(0.05R, 50, 500, 1.0E-6R)
        Dim light = fit.FitForEvaluation()
        fit.Fit(1, 1)
        Console.WriteLine($"ZIP converged={fit.Converged}, LL={fit.LogLikelihood}, information={fit.ObservedInformationStatus}, light failure={light.Failure}")
        Assert.IsFalse(fit.Converged)
        Assert.IsFalse(fit.HasObservedLikelihood)
        StringAssert.Contains(light.Failure, "boundary")
    End Sub

    <TestMethod>
    Public Sub SW3ZipRejectsMisalignedAndFractionalCountsBeforeEstimation()
        Dim counts = New Double(,) {{0}, {1}, {2}, {0}}
        Dim reversed = New Double(,) {{0}, {2}, {1}, {0}}
        Dim fit As New ZeroInflatedPoisson()
        Assert.ThrowsException(Of ArgumentException)(Sub()
                                                        fit.dataInputs(counts, reversed, {"Y"}, {"Y"})
                                                        fit.FitForEvaluation()
                                                    End Sub)
        For Each invalid In {1.5R, CDbl(Integer.MaxValue) + 1.0R}
            counts(1, 0) = invalid
            Assert.ThrowsException(Of ArgumentException)(Sub()
                                                            fit.dataInputs(counts, counts, {"Y"}, {"Y"})
                                                            fit.FitForEvaluation()
                                                        End Sub)
        Next
    End Sub
    <DataTestMethod>
    <DataRow(10, 11.025066862681202R)>
    <DataRow(26, 33.20577632270781R)>
    <DataRow(40, 52.61389737838628R)>
    <DataRow(52, 69.24942971182497R)>
    Public Sub SW1GammaProfileAtNearlyExactMeans(power As Integer, expected As Double)
        Dim delta = Math.Pow(2.0R, -power)
        Assert.AreEqual(expected, GammaProfileLikelihood.Evaluate({1.0R - delta, 1.0R + delta}, {1.0R, 1.0R}), 1.0E-10R)
    End Sub

    <TestMethod>
    Public Sub SW1GammaProfileDomainsAndOffset()
        Assert.AreEqual(-691.3892335370938R, GammaProfileLikelihood.Evaluate({1.0R, 1.0E100R}, {1.0R, 1.0R}), 1.0E-9R)
        Assert.AreEqual(-6.808798825369466R, GammaProfileLikelihood.Evaluate({1.0R, 3.0R, 5.0R, 6.0R}, {1.2R, 1.5R, 4.0R, 7.0R}), 1.0E-9R)
        Assert.IsTrue(Double.IsNaN(GammaProfileLikelihood.Evaluate({1.0R, 1.0R}, {1.0R, 1.0R})))
        Assert.IsTrue(Double.IsNaN(GammaProfileLikelihood.Evaluate({1.0R, 2.0R}, {1.0R, 0.0R})))
        Dim fit As New GLM(New Gamma(), New Inverse())
        fit.setVarNames({"Y", "X"})
        fit.data(New Double(,) {{1.01E12R, -1}, {1.03E12R, -1}, {1.05E12R, -1}, {1.07E12R, -1},
                                {1.31E12R, 1}, {1.33E12R, 1}, {1.35E12R, 1}, {1.37E12R, 1}},
                 Offset:={-1.0E-13R, -1.0E-13R, -1.0E-13R, -1.0E-13R, 0.2E-13R, 0.2E-13R, 0.2E-13R, 0.2E-13R})
        fit.settingInputs(0.05R, 50, 1.0E-6R)
        fit.Fit(1)
        Assert.IsTrue(fit.Converged, fit.strError)
        Assert.AreEqual(1.04R, fit.PredictedResponses(0) / 1.0E12R, 1.0E-8R)
        Assert.AreEqual(1.34R, fit.PredictedResponses(7) / 1.0E12R, 1.0E-8R)
    End Sub

    <DataTestMethod>
    <DataRow(False)>
    <DataRow(True)>
    Public Sub SW2LogCountAcceptsMixedSupportAndIgnoresInactiveZeros(fixedNb As Boolean)
        Dim fit As New GLM(If(fixedNb, DirectCast(New NegativeBinomial(2.0R), Family), New Poisson()), New Log())
        fit.setVarNames({"Y", "X"})
        fit.data(New Double(,) {{0, -1}, {2, -1}, {0, 1}, {4, 1}}, Offset:={0.1R, -0.1R, 0.2R, -0.2R})
        fit.settingInputs(0.05R, 50, 1.0E-6R)
        Dim light = fit.FitForEvaluation(True)
        fit.Fit(1)
        Assert.AreEqual(LogCountFitStatus.Finite, fit.CountLikelihoodStatus)
        Assert.IsTrue(fit.HasReportData, fit.strError)
        Assert.AreEqual(light.LogLikelihood, fit.GetFitEvaluation().LogLikelihood, 1.0E-10R)
        fit.data(New Double(,) {{0, -1}, {2, -1}, {0, 1}, {4, 1}}, Weights:={0.0R, 1.0R, 0.0R, 1.0R})
        fit.Fit(1)
        Assert.AreEqual(LogCountFitStatus.Finite, fit.CountLikelihoodStatus)
        Assert.IsTrue(fit.Converged, fit.strError)
    End Sub

    <TestMethod>
    Public Sub SW3ZipReuseHonorsBudgetAndClearsInvalidAndCancelledFits()
        Dim ordinary = New Double(,) {{0}, {0}, {0}, {0}, {0}, {2}, {3}, {4}, {5}, {6}}
        Dim changed = New Double(,) {{0}, {0}, {0}, {0}, {0}, {3}, {4}, {5}, {6}, {7}}
        Dim fit As New ZeroInflatedPoisson()
        fit.dataInputs(ordinary, ordinary, {"Y"}, {"Y"})
        fit.settingInputs(0.05R, 50, 500, 1.0E-6R)
        Dim expected = fit.FitForEvaluation()
        Assert.AreEqual(ZipFitStatus.Interior, fit.FitStatus, expected.Failure)
        fit.Fit(1, 1)
        Assert.AreEqual(expected.LogLikelihood, fit.LogLikelihood, 1.0E-10R)

        fit.dataInputs(changed, changed, {"Y"}, {"Y"})
        fit.settingInputs(0.05R, 50, 1, 1.0E-6R)
        Assert.IsNotNull(fit.FitForEvaluation().Failure)
        Assert.AreEqual(1, fit.EMiterations)
        Assert.AreEqual(ZipFitStatus.Unresolved, fit.FitStatus)
        Assert.IsTrue(Double.IsNaN(fit.AIC))
        Using cancellation = BESHStatNG.Core.AppInfrastructure.CoreServices.Regression.UseRequestCancellation(New Threading.CancellationToken(True))
            Assert.ThrowsException(Of OperationCanceledException)(Sub() fit.Fit(1, 1))
        End Using
        Assert.AreEqual(0, fit.EMiterations)
        Assert.IsFalse(fit.HasObservedLikelihood)
        Assert.IsNull(fit.Predicted)
        Assert.ThrowsException(Of ArgumentException)(Sub() fit.dataInputs(changed, changed, {"Y"}, {"Y"}, RowNums:={1}))
        Assert.IsFalse(fit.HasObservedLikelihood)
        fit.dataInputs(ordinary, ordinary, {"Y"}, {"Y"})
        fit.settingInputs(0.05R, 50, 500, 1.0E-6R)
        Assert.AreEqual(expected.LogLikelihood, fit.FitForEvaluation().LogLikelihood, 1.0E-10R)
    End Sub
    <TestMethod>
    Public Sub SW5ThresholdUsesWholeTermAndRetainsAtEquality()
        Dim terms = {New StepwiseTerm("A", Array.Empty(Of String)()), New StepwiseTerm("Factor", Array.Empty(Of String)())}
        Dim evaluate As Func(Of IReadOnlyList(Of String), RegressionFitEvaluation) =
            Function(ids) New RegressionFitEvaluation(20, If(ids.Count = 2, 4, 2), If(ids.Count = 2, 4, 2),
                                                       If(ids.Count = 2, -10.0R, -10.25R))
        Dim comparison = StepwiseSearch.Run(terms, True, New StepwiseOptions(StepwiseDirection.Backward, StepwiseCriterion.Threshold,
            forced:={"A"}, fullTrace:=True), evaluate)
        Assert.AreEqual(2, comparison.Path(1).Degrees)
        Assert.AreEqual(0.5R, comparison.Path(1).Statistic, 1.0E-12R)
        Assert.AreEqual(Math.Exp(-0.25R), comparison.Path(1).Probability, 1.0E-12R)
        Dim sameCutoff = StepwiseSearch.Run(terms, True, New StepwiseOptions(StepwiseDirection.Backward, StepwiseCriterion.Threshold,
            forced:={"A"}, removal:=comparison.Path(1).Probability), evaluate)
        Assert.AreEqual(StepwiseStop.NoImprovement, sameCutoff.StopReason)
        Assert.AreEqual(1, sameCutoff.Path.Count)
        Dim entryEquality = StepwiseSearch.Run(terms, True, New StepwiseOptions(StepwiseDirection.Forward, StepwiseCriterion.Threshold,
            forced:={"A"}, entry:=comparison.Path(1).Probability), evaluate)
        Assert.AreEqual(StepwiseStop.NoImprovement, entryEquality.StopReason)
    End Sub

    <TestMethod>
    Public Sub SW5ThresholdBothCanDropThenAdd()
        Dim terms = {"A", "B", "C"}.Select(Function(id) New StepwiseTerm(id, Array.Empty(Of String)())).ToArray()
        Dim likelihood As New System.Collections.Generic.Dictionary(Of String, Double) From {
            {"A", -15.0R}, {"AB", -14.9R}, {"AC", -10.0R}, {"ABC", -9.99R}}
        Dim evaluate As Func(Of IReadOnlyList(Of String), RegressionFitEvaluation) =
            Function(ids) New RegressionFitEvaluation(20, ids.Count + 1, ids.Count + 1, likelihood(String.Concat(ids)))
        Dim run = StepwiseSearch.Run(terms, True, New StepwiseOptions(StepwiseDirection.Both, StepwiseCriterion.Threshold,
            forced:={"A"}, start:={"A", "B"}, fullTrace:=True), evaluate)
        Assert.AreEqual(StepwiseStop.NoImprovement, run.StopReason)
        CollectionAssert.AreEqual({"B", "C"}, run.Path.Skip(1).Select(Function(move) move.Term).ToArray())
        Assert.IsFalse(run.Path(1).Adding)
        Assert.IsTrue(run.Path(2).Adding)
        Assert.IsFalse(run.Trace.TakeWhile(Function(move) move.StepNumber = 1).Any(Function(move) move.Adding))

        likelihood("AB") = -10.1R
        likelihood("AC") = -9.992R
        Dim competingDrops = StepwiseSearch.Run(terms, True, New StepwiseOptions(StepwiseDirection.Both, StepwiseCriterion.Threshold,
            forced:={"A"}, fullTrace:=True), evaluate)
        Assert.AreEqual("B", competingDrops.Path(1).Term)
        Assert.IsTrue(competingDrops.Trace.Where(Function(move) move.StepNumber = 1 AndAlso move.Fit IsNot Nothing AndAlso
            move.Term IsNot Nothing).All(Function(move) move.Probability > 0.1R))

        Dim unresolved = StepwiseSearch.Run(terms, True, New StepwiseOptions(StepwiseDirection.Both, StepwiseCriterion.Threshold,
            forced:={"A"}), Function(ids)
            If String.Concat(ids) = "AB" Then Return RegressionFitEvaluation.Unavailable(20, "Unresolved nested fit.")
            Return evaluate(ids)
        End Function)
        Assert.AreEqual(StepwiseStop.IncompleteNeighborhood, unresolved.StopReason)
        Assert.AreEqual(1, unresolved.Path.Count)
    End Sub

    <TestMethod>
    Public Sub SW7TraceLimitDoesNotMakeASearchIncomplete()
        Dim upper = Enumerable.Range(1, 100).Select(Function(i) New StepwiseTerm($"X{i}", Array.Empty(Of String)())).ToArray()
        Dim result = StepwiseSearch.Run(upper, True, New StepwiseOptions(StepwiseDirection.Forward, fitBudget:=6000, fullTrace:=True),
            Function(ids) New RegressionFitEvaluation(200, ids.Count + 1, ids.Count + 1, -1000.0R + 3.0R * ids.Count))
        Assert.AreEqual(StepwiseStop.NoLegalMoves, result.StopReason)
        Assert.IsTrue(result.Complete)
        Assert.AreEqual(101, result.Path.Count)
        Assert.AreEqual(5000, result.Trace.Count)
        Assert.AreEqual(151, result.OmittedTraceEntries)
        Assert.AreEqual(5051, result.FitAttempts)
    End Sub

    <DataTestMethod>
    <DataRow(0)>
    <DataRow(1)>
    <DataRow(2)>
    <DataRow(3)>
    Public Sub SW8ZipGroupBoundaryAndPairedInterior(coding As Integer)
        For Each boundary In {True, False}
            Dim minus = If(boundary, New Double() {0, 1, 1, 1, 1, 1, 1, 1, 1, 1},
                New Double() {0, 0, 0, 0, 2, 2, 2, 2, 2, 3})
            Dim plus As Double() = {0, 0, 0, 0, 0, 0, 0, 0, 2, 2}
            Dim count(19, 0) As Double, zero(19, 1) As Double
            For row As Integer = 0 To 19
                Dim first = row < 10
                count(row, 0) = If(first, minus(row), plus(row - 10))
                zero(row, 0) = count(row, 0)
                Select Case coding
                    Case 0 : zero(row, 1) = If(first, -1.0R, 1.0R)
                    Case 1 : zero(row, 1) = If(first, 1.0R, 0.0R)
                    Case 2 : zero(row, 1) = If(first, 0.0R, 1.0R)
                    Case Else : zero(row, 1) = If(first, -1.0E6R, 1.0E6R)
                End Select
            Next
            Dim fit As New ZeroInflatedPoisson()
            fit.dataInputs(count, zero, {"Y"}, {"Y", "Z"})
            fit.settingInputs(0.05R, 50, 500, 1.0E-6R)
            Dim light = fit.FitForEvaluation()
            Console.WriteLine($"SW8 coding={coding} boundary={boundary} light={fit.FitStatus} EM={fit.EMiterations} LL={fit.LogLikelihood:R} change={fit.LastRelativeLogLikelihoodChange:R} information={fit.ObservedInformationStatus} reason={light.Failure}")
            fit.Fit(1, 1)
            Console.WriteLine($"SW8 ordinary={fit.FitStatus} EM={fit.EMiterations} LL={fit.LogLikelihood:R} change={fit.LastRelativeLogLikelihoodChange:R} information={fit.ObservedInformationStatus} fitted={If(fit.Predicted Is Nothing, "", String.Join(",", fit.Predicted))}")
            If boundary Then
                Assert.AreEqual(ZipFitStatus.Boundary, fit.FitStatus)
                Assert.IsFalse(fit.Converged)
                Assert.IsNotNull(light.Failure)
                Assert.IsTrue(Double.IsNaN(fit.AIC))
                Assert.IsNull(fit.CopyCovariance())
            Else
                Assert.AreEqual(ZipFitStatus.Interior, fit.FitStatus, fit.FitDiagnostic)
                Assert.AreEqual(0, fit.ObservedInformationStatus)
                Assert.AreEqual(3, light.ParameterCount)
                Assert.AreEqual(light.LogLikelihood, fit.LogLikelihood, 1.0E-10R)
                Dim mean = Math.Exp(fit.resultsPoisson.Coeffs_est(0))
                Assert.AreEqual(1.75906133R, mean, 1.0E-4R)
                Assert.AreEqual(0.27518161R, 1.0R - fit.Predicted(0) / mean, 1.0E-4R)
                Assert.AreEqual(0.75839387R, 1.0R - fit.Predicted(10) / mean, 1.0E-4R)
                Assert.AreEqual(1.275R, fit.Predicted(0), 0.002R)
                Assert.AreEqual(0.425R, fit.Predicted(10), 0.002R)
            End If
        Next
    End Sub

    <DataTestMethod>
    <DataRow(0)>
    <DataRow(1)>
    <DataRow(2)>
    Public Sub SW12ZipDivergingInflationSlopeAndPairedInterior(coding As Integer)
        For Each boundary In {True, False}
            Dim counts = If(boundary, New Double() {0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0},
                New Double() {0, 0, 0, 2, 3, 4, 0, 0, 0, 0, 0, 0, 0, 1, 2, 2, 3, 3, 4, 5, 0})
            Dim count(20, 0) As Double, inflation(20, 1) As Double
            For row As Integer = 0 To 20
                Dim z = If(row < 6, -1.0R, If(row < 20, 0.0R, 1.0R))
                count(row, 0) = counts(row)
                inflation(row, 0) = counts(row)
                inflation(row, 1) = If(coding = 0, z, If(coding = 1, 1.0R - z, 10.0R * z))
            Next
            Dim fit As New ZeroInflatedPoisson()
            fit.dataInputs(count, inflation, {"Y"}, {"Y", "Z"})
            fit.settingInputs(0.05R, 50, 500, 1.0E-6R)
            Dim light = fit.FitForEvaluation()
            Dim lightStatus = fit.FitStatus
            Console.WriteLine($"SW12 coding={coding} boundary={boundary} light={lightStatus} EM={fit.EMiterations} LL={fit.LogLikelihood:R} change={fit.LastRelativeLogLikelihoodChange:R} information={fit.ObservedInformationStatus} reason={light.Failure}")
            fit.Fit(1, 1)
            Console.WriteLine($"SW12 ordinary={fit.FitStatus} EM={fit.EMiterations} LL={fit.LogLikelihood:R} change={fit.LastRelativeLogLikelihoodChange:R} information={fit.ObservedInformationStatus} fitted={If(fit.Predicted Is Nothing, "", String.Join(",", fit.Predicted))}")
            If boundary Then
                Assert.AreEqual(ZipFitStatus.Boundary, lightStatus)
                Assert.AreEqual(ZipFitStatus.Boundary, fit.FitStatus)
                Assert.IsNotNull(light.Failure)
                Assert.IsTrue(Double.IsNaN(fit.AIC))
                Assert.IsNull(fit.CopyCovariance())
            Else
                Assert.AreEqual(ZipFitStatus.Interior, lightStatus)
                Assert.AreEqual(ZipFitStatus.Interior, fit.FitStatus, fit.FitDiagnostic)
                Assert.AreEqual(0, fit.ObservedInformationStatus)
                Assert.AreEqual(3, light.ParameterCount)
                Assert.AreEqual(light.LogLikelihood, fit.LogLikelihood, 1.0E-10R)
                Assert.AreEqual(-30.493328125913R, fit.LogLikelihood, 1.0E-7R)
                Assert.AreEqual(66.986656251827R, fit.AIC, 2.0E-7R)
                Dim mean = Math.Exp(fit.resultsPoisson.Coeffs_est(0))
                Assert.AreEqual(2.70473166674R, mean, 0.00015R)
                Assert.AreEqual(0.39949970R, 1.0R - fit.Predicted(0) / mean, 0.00015R)
                Assert.AreEqual(0.51765579R, 1.0R - fit.Predicted(6) / mean, 0.00015R)
                Assert.AreEqual(0.63386994R, 1.0R - fit.Predicted(20) / mean, 0.00015R)
            End If
        Next
    End Sub

    <DataTestMethod>
    <DataRow(0)>
    <DataRow(1)>
    <DataRow(2)>
    Public Sub SW9ZipCountBlockCanHaveAnExactlyFittedGroup(coding As Integer)
        Dim count(25, 1) As Double, zero(25, 0) As Double
        For row As Integer = 0 To 25
            Dim last = row >= 20
            count(row, 0) = If(last, 9.0R, If(row < 12, 0.0R, If(row < 16, 2.0R, 4.0R)))
            count(row, 1) = If(coding = 0, If(last, 1.0R, 0.0R), If(coding = 1, If(last, 0.0R, 1.0R), If(last, 1.0R, -1.0R)))
            zero(row, 0) = count(row, 0)
        Next
        Dim fit As New ZeroInflatedPoisson()
        fit.dataInputs(count, zero, {"Y", "X"}, {"Y"})
        fit.settingInputs(0.05R, 50, 500, 1.0E-6R)
        Dim light = fit.FitForEvaluation()
        Console.WriteLine($"SW9 coding={coding} light={fit.FitStatus} EM={fit.EMiterations} LL={fit.LogLikelihood:R} change={fit.LastRelativeLogLikelihoodChange:R} information={fit.ObservedInformationStatus} reason={light.Failure}")
        fit.Fit(1, 1)
        Console.WriteLine($"SW9 ordinary={fit.FitStatus} EM={fit.EMiterations} LL={fit.LogLikelihood:R} change={fit.LastRelativeLogLikelihoodChange:R} information={fit.ObservedInformationStatus} fitted={If(fit.Predicted Is Nothing, "", String.Join(",", fit.Predicted))}")
        Assert.AreEqual(ZipFitStatus.Interior, fit.FitStatus, fit.FitDiagnostic)
        Assert.AreEqual(3, light.ParameterCount)
        Assert.AreEqual(0, fit.ObservedInformationStatus)
        Assert.AreEqual(-42.375228558315R, fit.LogLikelihood, 1.0E-6R)
        Assert.AreEqual(fit.LogLikelihood, light.LogLikelihood, 1.0E-10R)
        Dim beta = fit.resultsPoisson.Coeffs_est
        Assert.AreEqual(9.0R, Math.Exp(beta(0) + count(20, 1) * beta(1)), 1.0E-9R)
        Assert.AreEqual(2.64661106R, Math.Exp(beta(0) + count(0, 1) * beta(1)), 1.0E-3R)
        For row As Integer = 20 To 25
            Assert.AreEqual(9.0R * (1.0R - 0.420453823586R), fit.Predicted(row), 0.002R)
        Next
        fit.settingInputs(0.05R, 50, 1, 1.0E-6R)
        Dim early = fit.FitForEvaluation()
        Assert.AreEqual(ZipFitStatus.Unresolved, fit.FitStatus)
        Assert.AreEqual(1, fit.EMiterations)
        Assert.IsNotNull(early.Failure)
        Assert.IsNull(fit.CopyCovariance())
        fit.dataInputs(zero, zero, {"Y"}, {"Y"})
        fit.settingInputs(0.05R, 50, 500, 1.0E-6R)
        Dim interceptOnly = fit.FitForEvaluation()
        Assert.AreEqual(2, interceptOnly.ParameterCount)
        Assert.AreEqual(-54.209827604286R, interceptOnly.LogLikelihood, 1.0E-6R)
    End Sub
End Class
