Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class FactorApplicationTests
    <DataTestMethod>
    <DataRow(0, 2.0)>
    <DataRow(1, 1.0)>
    <DataRow(2, 70.0)>
    Public Sub FactorSpectrumRetentionAndDiagnosticsFollowIndependentBlocks(retention As Integer, cutoff As Double)
        Dim options = PrincipalComponents()
        options.Model.Retention = CType(retention, FactorAnalysisRetentionMethod)
        options.Model.RetentionValue = cutoff
        ' Both inactive values must be ignored, even when invalid outside their active setting.
        options.Model.Communality = CType(999, FactorAnalysisCommunalityInitialization)
        options.Model.PromaxPower = Double.NaN
        Dim result = FactorApplicationService.Run(Source(BlockRows(), headers:=False), options)
        Dim fit = result.Fit
        Dim variance = Table(result, FactorReport.VarianceTableId)
        Dim expectedEigenvalues() As Double = {1.8, 1.6, 0.4, 0.2}
        For i = 0 To expectedEigenvalues.Length - 1
            Assert.AreEqual(expectedEigenvalues(i), CDbl(variance(i + 2, 1)), 0.00000001)
        Next
        Assert.AreEqual(85.0, CDbl(variance(3, 3)), 0.00000001)
        Assert.AreEqual(2, fit.NumberOfFactors)
        Assert.AreEqual(4, CInt(Measure(result, FactorReport.StatusTableId, "Effective rank of working matrix")))
        Dim coefficients = Table(result, FactorReport.CoefficientsTableId)
        Dim unrotated = Table(result, "factor-unrotated")
        For k = 0 To 1
            Dim direction = Math.Sign(CDbl(unrotated(2 + 2 * k, k + 1)))
            Dim loading = direction * Math.Sqrt(expectedEigenvalues(k) / 2.0)
            For j = 0 To 3
                Dim expected = If(j \ 2 = k, loading, 0.0)
                Assert.AreEqual(expected, CDbl(unrotated(j + 2, k + 1)), 0.00000001)
                Assert.AreEqual(expected / expectedEigenvalues(k), CDbl(coefficients(j + 2, k + 1)), 0.00000001)
            Next
        Next
        Dim determinant = (1 - 0.8 ^ 2) * (1 - 0.6 ^ 2)
        Dim chi = -(7.0 - 13.0 / 6.0) * Math.Log(determinant)
        Dim halfChi = chi / 2
        Assert.AreEqual(determinant, CDbl(Measure(result, "factor-factorability", "Determinant of correlation matrix")), 0.00000001)
        Assert.AreEqual(0.5, CDbl(Measure(result, "factor-factorability", "Overall KMO")), 0.00000001)
        Assert.AreEqual(chi, CDbl(Measure(result, "factor-factorability", "Bartlett Chi-square")), 0.00000001)
        Assert.AreEqual(6, CInt(Measure(result, "factor-factorability", "Bartlett df")))
        Assert.AreEqual(Math.Exp(-halfChi) * (1 + halfChi + halfChi * halfChi / 2),
                        CDbl(Measure(result, "factor-factorability", "Bartlett p-value")), 0.00000001)
        For i = 0 To 3
            Assert.AreEqual(0.5, CDbl(Table(result, "factor-msa")(i + 2, 1)), 0.00000001)
        Next
        Assert.AreEqual(0.8, CDbl(Table(result, "factor-anti-image")(2, 2)), 0.00000001)
        Assert.AreEqual(Math.Sqrt(0.05 / 6), CDbl(Measure(result, "factor-summary", "RMSR")), 0.00000001)
        Console.WriteLine($"retention={retention} eigenvalues={String.Join(",", fit.InitialEigenvalues)} cumulative={variance(3, 3)} KMO={fit.KmoOverall} Bartlett={fit.BartlettChiSquare}/{fit.BartlettDegreesOfFreedom}/{fit.BartlettPValue} RMSR={fit.RMSR}")
    End Sub

    <TestMethod>
    Public Sub FactorCumulativeEndpointPreservesRankAndInitialVarianceReportAcrossOrders()
        Dim rows = Enumerable.Range(0, 8).Select(Function(i)
            Dim a = Sign(i, 4), b = Sign(i, 2), c = Sign(i, 1)
            Return New Double() {a, b, a + b, a + c}
        End Function).ToArray()
        Dim options = PrincipalComponents(headers:=True)
        options.Model.Retention = FactorAnalysisRetentionMethod.Variance
        options.Model.RetentionValue = 100.0
        For Each order In {New Integer() {0, 1, 2, 3}, New Integer() {1, 2, 0, 3}}
            options.Variables = order
            Dim result = FactorApplicationService.Run(Source(rows, firstRow:=12, firstColumn:=3), options)
            Assert.AreEqual(100.0, CDbl(Measure(result, FactorReport.StatusTableId, "Requested count or cutoff")))
            Assert.AreEqual(3, CInt(Measure(result, FactorReport.StatusTableId, "Count selected by rule")))
            Assert.AreEqual(3, CInt(Measure(result, FactorReport.StatusTableId, "Factors fitted")))
            Assert.AreEqual(3, CInt(Measure(result, FactorReport.StatusTableId, "Effective rank of working matrix")))
            Dim pattern = Table(result, FactorReport.PatternTableId)
            CollectionAssert.AreEqual(order.Select(Function(i) $"X{i + 1}").ToArray(),
                Enumerable.Range(2, 4).Select(Function(row) CStr(pattern(row, 0))).ToArray())
            Dim variance = Table(result, FactorReport.VarianceTableId)
            Assert.AreEqual(6, variance.GetLength(0))
            Dim expectedEigenvalues() As Double = {2.40680325, 1.26465829, 0.32853846, 0.0}
            For i = 0 To 3
                Assert.AreEqual(expectedEigenvalues(i), CDbl(variance(i + 2, 1)), 5.0E-7)
            Next
            Assert.IsNull(variance(5, 4))
            Assert.AreEqual(CDbl(variance(4, 3)), CDbl(variance(4, 6)), 2.0E-12)
            Assert.AreEqual(4, Plot(result, FactorReport.ScreePlotId).Data.PreparedXY.Series.Single().Points.Count)
        Next
    End Sub

    <TestMethod>
    Public Sub FactorObliqueRegressionSolvesStructureAndPublishesObservationScores()
        Dim rows = Enumerable.Range(0, 16).Select(Function(i) New Double() {
            0.9 * Sign(i, 1) + 0.4 * Sign(i, 4),
            0.75 * Sign(i, 1) + 0.25 * Sign(i, 2) + 0.35 * Sign(i, 8),
            0.9 * Sign(i, 2) + 0.3 * Sign(i, 5),
            0.45 * Sign(i, 1) + 0.75 * Sign(i, 2) + 0.38 * Sign(i, 6)}).ToArray()
        Dim options = PrincipalComponents(headers:=True)
        options.Model.Rotation = FactorAnalysisRotationMethod.Promax
        options.Model.Scores = FactorAnalysisScoreMethod.Regression
        Dim result = FactorApplicationService.Run(Source(rows, firstRow:=12, firstColumn:=3), options)
        Dim fit = result.Fit
        Assert.AreEqual("Available", CStr(Measure(result, FactorReport.StatusTableId, "Scores")))
        Assert.AreEqual(4, CInt(Measure(result, FactorReport.StatusTableId, "Effective rank of working matrix")))
        Assert.IsTrue(Math.Abs(fit.FactorCorrelationMatrix(0, 1)) > 0.1)
        Dim coefficient = Table(result, FactorReport.CoefficientsTableId)
        Dim score = Table(result, FactorReport.ScoresTableId)
        Dim z(15, 3) As Double
        For j = 0 To 3
            Dim column = j
            Dim sd = Math.Sqrt(rows.Sum(Function(row) row(column) ^ 2) / 15.0)
            For i = 0 To 15
                z(i, j) = rows(i)(j) / sd
            Next
        Next
        Const tolerance As Double = 2.0E-12
        Dim maximumResidual As Double
        For factor = 0 To 1
            For j = 0 To 3
                Dim fromWeights = 0.0
                For k = 0 To 3
                    Dim sampleCorrelation = 0.0
                    For row = 0 To 15
                        sampleCorrelation += z(row, j) * z(row, k) / 15.0
                    Next
                    fromWeights += sampleCorrelation * CDbl(coefficient(k + 2, factor + 1))
                Next
                Dim fromStructure = fit.PatternMatrix(j, 0) * fit.FactorCorrelationMatrix(0, factor) +
                                    fit.PatternMatrix(j, 1) * fit.FactorCorrelationMatrix(1, factor)
                maximumResidual = Math.Max(maximumResidual, Math.Abs(fromWeights - fromStructure))
                Assert.AreEqual(fromStructure, fromWeights, tolerance)
            Next
            For row = 0 To 15
                Dim expected = 0.0
                For j = 0 To 3
                    expected += z(row, j) * CDbl(coefficient(j + 2, factor + 1))
                Next
                Assert.AreEqual(13 + row, CInt(score(row + 2, 0)))
                Assert.AreEqual(expected, CDbl(score(row + 2, factor + 1)), tolerance)
            Next
        Next
        Console.WriteLine($"Promax Phi12={fit.FactorCorrelationMatrix(0, 1):R}; maximum independent equation residual={maximumResidual:R}")
    End Sub

    <DataTestMethod>
    <DataRow(1, False)>
    <DataRow(1, True)>
    <DataRow(2, False)>
    <DataRow(4, True)>
    <DataRow(5, False)>
    Public Sub CommonExtractionUsesExpectedStartsAndOneFactorCovariance(extraction As Integer, useOne As Boolean)
        Const r As Double = 0.49
        Dim rows = CommonFactorRows({0.7, 0.7, 0.7, 0.7}, {0.51, 0.51, 0.51, 0.51})
        Dim options = PrincipalComponents(headers:=True)
        options.Model.Extraction = CType(extraction, FactorAnalysisExtractionMethod)
        options.Model.Communality = If(useOne, FactorAnalysisCommunalityInitialization.One,
            FactorAnalysisCommunalityInitialization.SquaredMultipleCorrelation)
        options.Model.RetentionValue = 1
        options.Model.Scores = FactorAnalysisScoreMethod.None
        Dim result = FactorApplicationService.Run(Source(rows), options)
        Dim initial = 3 * r * r / (1 + 2 * r)
        Dim load = Math.Sqrt(r)
        If extraction = CInt(FactorAnalysisExtractionMethod.Image) Then
            ' Inverse of an equicorrelation matrix has constant off-diagonal entries.
            Dim inverseOff = -r / ((1 - r) * (1 + 3 * r))
            Dim uniqueness = 1 - initial
            Dim imageCorrelation = (r + uniqueness * uniqueness * inverseOff) / initial
            load = Math.Sqrt((1 + 3 * imageCorrelation) / 4)
        ElseIf useOne Then
            initial = 1.0
        End If
        Dim tolerance = If(extraction = CInt(FactorAnalysisExtractionMethod.MaximumLikelihood), 0.025, 0.0001)
        Dim matrix = Table(result, "factor-unrotated")
        Dim signedLoad = Math.Sign(CDbl(matrix(2, 1))) * load
        For i = 0 To 3
            Assert.AreEqual(initial, CDbl(Table(result, "factor-communalities")(i + 2, 1)), 0.00000003)
            Assert.AreEqual(signedLoad, CDbl(matrix(i + 2, 1)), tolerance)
            Assert.AreEqual(load * load, CDbl(Table(result, "factor-common")(i + 2, 1)), 2 * tolerance)
        Next
        Assert.AreEqual(1, result.Fit.NumberOfFactors)
        Assert.IsFalse(result.Output.Artifacts.Any(Function(artifact) artifact.Id = FactorReport.ScoresTableId OrElse
                                                                   artifact.Id = FactorReport.CoefficientsTableId))
        Assert.AreEqual(ChartAvailability.ScientificUnavailable, Plot(result, FactorReport.LoadingPlotId).Data.PreparedXY.Availability)
        Console.WriteLine($"extraction={options.Model.Extraction} initial={result.Fit.InitialCommunalities(0)} loading={matrix(2, 1)} termination={Measure(result, FactorReport.StatusTableId, "Extraction termination")}")
    End Sub

    <DataTestMethod>
    <DataRow(0, True, 4.0)>
    <DataRow(1, True, 4.0)>
    <DataRow(1, False, 4.0)>
    <DataRow(2, False, 4.0)>
    <DataRow(3, True, 4.0)>
    <DataRow(4, False, 4.0)>
    Public Sub FactorRotationPreservesLinkedAxesCoordinatesAndCommonCovariance(rotation As Integer, kaiser As Boolean, power As Double)
        Dim rows = Enumerable.Range(0, 16).Select(Function(i) New Double() {
            0.9 * Sign(i, 1) + 0.4 * Sign(i, 4),
            0.75 * Sign(i, 1) + 0.25 * Sign(i, 2) + 0.35 * Sign(i, 8),
            0.9 * Sign(i, 2) + 0.3 * Sign(i, 5),
            0.45 * Sign(i, 1) + 0.75 * Sign(i, 2) + 0.38 * Sign(i, 6)}).ToArray()
        Dim options = PrincipalComponents(headers:=True)
        options.Model.Rotation = CType(rotation, FactorAnalysisRotationMethod)
        options.Model.KaiserNormalization = kaiser
        options.Model.PromaxPower = power
        options.Model.Scores = FactorAnalysisScoreMethod.Bartlett
        Dim result = FactorApplicationService.Run(Source(rows), options)
        Dim lambda = Table(result, "factor-unrotated")
        Dim pattern = Table(result, FactorReport.PatternTableId)
        Dim structureValues = Table(result, "factor-structure")
        Dim phi = Table(result, "factor-phi")
        Dim transform = Table(result, "factor-transform")
        Dim common = Table(result, "factor-common")
        Dim mode = options.Model.Rotation
        If mode = FactorAnalysisRotationMethod.Promax Then
            ' Reconstruct the two-factor oblique reference from a direct objective
            ' search over plane rotations and a well-conditioned 2-by-2 LS solve.
            Dim expected = TwoFactorPromaxReference(result.Fit.UnrotatedLoadings, kaiser, power)
            Dim alignment = AlignTwoColumns(expected.Pattern, result.Fit.PatternMatrix)
            For j = 0 To 1
                For k = 0 To 1
                    Assert.AreEqual(alignment.Signs(j) * alignment.Signs(k) * expected.Phi(alignment.Order(j), alignment.Order(k)),
                                    result.Fit.FactorCorrelationMatrix(j, k), 0.00000005)
                Next
            Next
            Assert.IsTrue(Math.Abs(expected.Phi(0, 1)) > 0.01)
        ElseIf mode <> FactorAnalysisRotationMethod.None Then
            Dim gamma = If(mode = FactorAnalysisRotationMethod.Quartimax, 0.0, 1.0)
            Dim initialWork = RotationWorkingRows(result.Fit.UnrotatedLoadings, kaiser)
            Dim fittedWork = RotationWorkingRows(result.Fit.PatternMatrix, kaiser)
            Dim angle = ObjectiveMaximizingAngle(initialWork, gamma, 0, 1)
            Dim expected = PairRotated(result.Fit.UnrotatedLoadings, 0, 1, angle)
            Dim achieved = Objective(fittedWork, gamma)
            Assert.AreEqual(Objective(PairRotated(initialWork, 0, 1, angle), gamma), achieved, 0.000000005)
            AlignTwoColumns(expected, result.Fit.PatternMatrix)
            If mode = FactorAnalysisRotationMethod.Varimax Then
                Assert.AreEqual(If(kaiser, 1.449218827, 1.252470359), achieved, 0.000000006)
            End If
            AssertPairStationarity(fittedWork, gamma, 0, 1)
            Console.WriteLine($"Orthomax {mode}, Kaiser={kaiser}, objective={achieved:R}, independent angle degrees={angle * 180.0 / Math.PI:R}")
        End If
        For i = 0 To 3
            For k = 0 To 1
                Dim transformed = CDbl(lambda(i + 2, 1)) * CDbl(transform(2, k + 1)) +
                    CDbl(lambda(i + 2, 2)) * CDbl(transform(3, k + 1))
                Assert.AreEqual(transformed, CDbl(pattern(i + 2, k + 1)), 0.00000001)
                Dim implied = CDbl(pattern(i + 2, 1)) * CDbl(phi(2, k + 1)) + CDbl(pattern(i + 2, 2)) * CDbl(phi(3, k + 1))
                Assert.AreEqual(implied, CDbl(structureValues(i + 2, k + 1)), 0.00000001)
            Next
            For j = 0 To 3
                Dim implied = CDbl(pattern(i + 2, 1)) * CDbl(structureValues(j + 2, 1)) +
                    CDbl(pattern(i + 2, 2)) * CDbl(structureValues(j + 2, 2))
                Assert.AreEqual(implied, CDbl(common(i + 2, j + 1)), 0.00000001)
            Next
        Next
        If rotation = CInt(FactorAnalysisRotationMethod.Promax) Then
            Assert.IsTrue(Math.Abs(CDbl(phi(2, 2))) > 0.001)
        Else
            Assert.AreEqual(0.0, CDbl(phi(2, 2)), 0.00000001)
            Assert.AreEqual(1.0, CDbl(phi(2, 1)), 0.00000001)
        End If
        Dim score = Table(result, FactorReport.ScoresTableId)
        Dim coefficients = Table(result, FactorReport.CoefficientsTableId)
        For k = 0 To 1
            Dim column = k + 1
            Dim independentScore = Enumerable.Range(0, 4).Sum(Function(j)
                Dim sd = Math.Sqrt(rows.Sum(Function(row) row(j) ^ 2) / (rows.Length - 1))
                Return rows(0)(j) / sd * CDbl(coefficients(j + 2, column))
            End Function)
            Assert.AreEqual(independentScore, CDbl(score(2, column)), 0.00000001)
        Next
        Dim chart = Plot(result, FactorReport.LoadingPlotId).Data.PreparedXY
        Assert.AreEqual(FactorReport.PatternTableId, chart.Dependencies.Single().TableId)
        StringAssert.StartsWith(chart.XAxis.Title, "Factor 1")
        StringAssert.StartsWith(chart.YAxis.Title, "Factor 2")
        For j = 0 To 3
            Dim point = chart.Series.Single().Points(j)
            Assert.AreEqual("X" & (j + 1), point.Label)
            Assert.AreEqual(CDbl(pattern(j + 2, 1)), point.X.Value, 0.0)
            Assert.AreEqual(CDbl(pattern(j + 2, 2)), point.Y.Value, 0.0)
        Next
        Console.WriteLine($"rotation={options.Model.Rotation} Kaiser={kaiser} Phi12={phi(2, 2)} termination={Measure(result, FactorReport.StatusTableId, "Rotation termination")}")
    End Sub

    <TestMethod>
    Public Sub EquamaxThreeFactorMaximizesEachResolvedPair()
        Dim rows = Enumerable.Range(0, 16).Select(Function(i) New Double() {
            0.9 * Sign(i, 1) + 0.4 * Sign(i, 4),
            0.75 * Sign(i, 1) + 0.25 * Sign(i, 2) + 0.35 * Sign(i, 8),
            0.9 * Sign(i, 2) + 0.3 * Sign(i, 5),
            0.45 * Sign(i, 1) + 0.75 * Sign(i, 2) + 0.38 * Sign(i, 6),
            0.85 * Sign(i, 4) + 0.3 * Sign(i, 2) + 0.2 * Sign(i, 8)}).ToArray()
        Dim options = PrincipalComponents(headers:=True)
        options.Model.RetentionValue = 3
        options.Model.Rotation = FactorAnalysisRotationMethod.Equamax
        options.Model.KaiserNormalization = True
        options.Model.Epsilon = 0.00000001
        options.Model.Scores = FactorAnalysisScoreMethod.None
        Dim fit = FactorApplicationService.Run(Source(rows), options).Fit
        Dim work = RotationWorkingRows(fit.PatternMatrix, kaiser:=True)
        Assert.IsTrue(fit.RotationConverged)
        Assert.IsTrue(Objective(work, 1.5) > Objective(RotationWorkingRows(fit.UnrotatedLoadings, kaiser:=True), 1.5))
        For j = 0 To 1
            For k = j + 1 To 2
                AssertPairStationarity(work, 1.5, j, k)
            Next
        Next
        Console.WriteLine($"Equamax three-factor objective={Objective(work, 1.5):R}, sweeps={fit.RotationIterations}")
    End Sub

    <TestMethod>
    Public Sub CovariancePromaxNormalizesFactorCorrelationsAndScoresAtBothScales()
        Dim options = PrincipalComponents()
        options.Model.MatrixType = FactorAnalysisMatrixType.Covariance
        options.Model.Rotation = FactorAnalysisRotationMethod.Promax
        options.Model.PromaxPower = 4
        options.Model.Scores = FactorAnalysisScoreMethod.Regression
        Dim rows = BlockRows()
        Dim originalResult = FactorApplicationService.Run(Source(rows, headers:=False), options)
        Dim original = originalResult.Fit
        Const multiplier As Double = 20.0
        Dim scaledRows = rows.Select(Function(row) row.Select(Function(value) value * multiplier).ToArray()).ToArray()
        Dim scaledResult = FactorApplicationService.Run(Source(scaledRows, headers:=False), options)
        Dim scaled = scaledResult.Fit
        ' Both covariance blocks are independent. Compare the same factor signs
        ' across the two input scales and all fitted outputs.
        For j = 0 To 1
            Dim sign = Math.Sign(original.PatternMatrix(2 * j, j)) * Math.Sign(scaled.PatternMatrix(2 * j, j))
            Assert.AreNotEqual(0, sign)
            Console.WriteLine($"Covariance Promax diagonal {j}: scale 1={original.FactorCorrelationMatrix(j, j):R}, scale 20={scaled.FactorCorrelationMatrix(j, j):R}")
            Assert.AreEqual(1.0, original.FactorCorrelationMatrix(j, j), 0.00000001)
            Assert.AreEqual(1.0, scaled.FactorCorrelationMatrix(j, j), 0.00000001)
            Assert.AreEqual(0.0, original.FactorCorrelationMatrix(j, 1 - j), 0.00000001)
            Assert.AreEqual(0.0, scaled.FactorCorrelationMatrix(j, 1 - j), 0.00000001)
            For i = 0 To 3
                Assert.AreEqual(sign * multiplier * original.PatternMatrix(i, j), scaled.PatternMatrix(i, j), 0.0000001)
                Assert.AreEqual(sign * multiplier * original.StructureMatrix(i, j), scaled.StructureMatrix(i, j), 0.0000001)
                Assert.AreEqual(sign * original.ScoreCoefficientMatrix(i, j) / multiplier,
                                scaled.ScoreCoefficientMatrix(i, j), 0.00000001)
            Next
            For i = 0 To rows.Length - 1
                Assert.AreEqual(sign * original.Scores(i, j), scaled.Scores(i, j), 0.00000001)
            Next
        Next
        Dim originalCommon = Table(originalResult, "factor-common"), scaledCommon = Table(scaledResult, "factor-common")
        For i = 0 To 3
            For j = 0 To 3
                Assert.AreEqual(multiplier ^ 2 * CDbl(originalCommon(i + 2, j + 1)),
                                CDbl(scaledCommon(i + 2, j + 1)), 0.0000001)
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub PromaxRefusesRankLostTargetWithResolvedUnrotatedFactors()
        Dim rows = Enumerable.Range(0, 8).Select(Function(i) New Double() {
            10.0 * (Sign(i, 1) + Sign(i, 2)), Sign(i, 1), Sign(i, 1), Sign(i, 2), Sign(i, 2)}).ToArray()
        Dim options = PrincipalComponents()
        options.Model.MatrixType = FactorAnalysisMatrixType.Covariance
        options.Model.Rotation = FactorAnalysisRotationMethod.Varimax
        options.Model.KaiserNormalization = True
        options.Model.Scores = FactorAnalysisScoreMethod.None
        Dim varimax = FactorApplicationService.Run(Source(rows, headers:=False), options).Fit
        ' Both Varimax columns have their largest absolute loading in the first
        ' variable. All other loadings are one tenth or smaller. Power 32 leaves
        ' two numerically indistinguishable target columns up to their signs.
        For j = 0 To 1
            Assert.IsTrue(Math.Abs(varimax.PatternMatrix(0, j)) > 1.0)
            For i = 1 To 4
                Assert.IsTrue(Math.Abs(varimax.PatternMatrix(i, j) / varimax.PatternMatrix(0, j)) < 0.11)
            Next
        Next
        options.Model.Rotation = FactorAnalysisRotationMethod.Promax
        options.Model.PromaxPower = 32
        Dim issue = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
            Sub() FactorApplicationService.Run(Source(rows, headers:=False), options))
        Assert.AreEqual("FactorIssueRotationUnresolved", issue.Report.Issues.Single().Code)
        StringAssert.Contains(issue.Message, "rank-deficient or ill-conditioned")
    End Sub

    <DataTestMethod>
    <DataRow(False)>
    <DataRow(True)>
    Public Sub OneRetainedFactorBypassesRequestedRotation(dynamicRetention As Boolean)
        Dim options = PrincipalComponents()
        options.Model.Retention = If(dynamicRetention, FactorAnalysisRetentionMethod.Eigenvalue, FactorAnalysisRetentionMethod.Fixed)
        options.Model.RetentionValue = If(dynamicRetention, 1.7, 1.0)
        Dim fit = FactorApplicationService.Run(Source(BlockRows(), headers:=False), options)
        Assert.AreEqual("NOT_REQUESTED", CStr(Measure(fit, FactorReport.StatusTableId, "Rotation termination")))
        For Each requested In {FactorAnalysisRotationMethod.Promax, FactorAnalysisRotationMethod.Varimax,
                               FactorAnalysisRotationMethod.Quartimax, FactorAnalysisRotationMethod.Equamax}
            options.Model.Rotation = requested
            Dim bypassed = FactorApplicationService.Run(Source(BlockRows(), headers:=False), options)
            Assert.AreEqual(1, bypassed.Fit.NumberOfFactors)
            Console.WriteLine($"One factor with {requested}: iterations={bypassed.Fit.RotationIterations}, Phi={bypassed.Fit.FactorCorrelationMatrix(0, 0):R}")
            Assert.AreEqual(0, bypassed.Fit.RotationIterations)
            Assert.AreEqual("ONE_FACTOR", CStr(Measure(bypassed, FactorReport.StatusTableId, "Rotation termination")))
            Assert.AreEqual(1.0, bypassed.Fit.FactorCorrelationMatrix(0, 0), 0.0)
            Assert.AreEqual(1.0, bypassed.Fit.RotationTransform(0, 0), 0.0)
            For i = 0 To 3
                Assert.AreEqual(bypassed.Fit.UnrotatedLoadings(i, 0), bypassed.Fit.PatternMatrix(i, 0), 0.0)
                Assert.AreEqual(bypassed.Fit.UnrotatedLoadings(i, 0), bypassed.Fit.StructureMatrix(i, 0), 0.0)
            Next
        Next
    End Sub

    Private Shared Function RotationWorkingRows(loadings(,) As Double, kaiser As Boolean) As Double(,)
        Dim working = DirectCast(loadings.Clone(), Double(,))
        If kaiser Then
            For i = 0 To working.GetUpperBound(0)
                Dim scaleSquared = 0.0
                For j = 0 To working.GetUpperBound(1)
                    scaleSquared += working(i, j) ^ 2
                Next
                If scaleSquared = 0.0 Then Continue For
                For j = 0 To working.GetUpperBound(1)
                    working(i, j) /= Math.Sqrt(scaleSquared)
                Next
            Next
        End If
        Return working
    End Function

    Private Shared Function Objective(work(,) As Double, gamma As Double) As Double
        Dim value = 0.0
        For j = 0 To work.GetUpperBound(1)
            Dim sums = 0.0, fourth = 0.0
            For i = 0 To work.GetUpperBound(0)
                sums += work(i, j) ^ 2
                fourth += work(i, j) ^ 4
            Next
            value += fourth - gamma / work.GetLength(0) * sums ^ 2
        Next
        Return value
    End Function

    Private Shared Function PairRotated(work(,) As Double, j As Integer, k As Integer, angle As Double) As Double(,)
        Dim value = DirectCast(work.Clone(), Double(,))
        For i = 0 To work.GetUpperBound(0)
            value(i, j) = work(i, j) * Math.Cos(angle) + work(i, k) * Math.Sin(angle)
            value(i, k) = -work(i, j) * Math.Sin(angle) + work(i, k) * Math.Cos(angle)
        Next
        Return value
    End Function

    Private Shared Function ObjectiveMaximizingAngle(work(,) As Double, gamma As Double, j As Integer, k As Integer) As Double
        ' For one pair, Q(angle)=a+b cos(4 angle)+c sin(4 angle). Recover
        ' the coefficients solely by evaluating the published objective.
        Dim q0 = Objective(work, gamma)
        Dim q45 = Objective(PairRotated(work, j, k, Math.PI / 4.0), gamma)
        Dim q22 = Objective(PairRotated(work, j, k, Math.PI / 8.0), gamma)
        Return Math.Atan2(q22 - (q0 + q45) / 2.0, (q0 - q45) / 2.0) / 4.0
    End Function

    Private Shared Sub AssertPairStationarity(work(,) As Double, gamma As Double, j As Integer, k As Integer)
        Const stepSize As Double = 0.00001
        Dim derivative = (Objective(PairRotated(work, j, k, stepSize), gamma) -
                          Objective(PairRotated(work, j, k, -stepSize), gamma)) / (2 * stepSize)
        Assert.AreEqual(0.0, derivative, 0.000002, $"Pair ({j},{k}) derivative")
        Dim best = ObjectiveMaximizingAngle(work, gamma, j, k)
        Assert.AreEqual(Objective(PairRotated(work, j, k, best), gamma), Objective(work, gamma), 0.00000001)
    End Sub

    Private Shared Function AlignTwoColumns(expected(,) As Double, fitted(,) As Double) As (Order As Integer(), Signs As Integer())
        Dim inner(1, 1) As Double
        For j = 0 To 1
            For k = 0 To 1
                For i = 0 To expected.GetUpperBound(0)
                    inner(j, k) += fitted(i, j) * expected(i, k)
                Next
            Next
        Next
        Dim order = If(Math.Abs(inner(0, 0)) + Math.Abs(inner(1, 1)) >= Math.Abs(inner(0, 1)) + Math.Abs(inner(1, 0)),
            New Integer() {0, 1}, New Integer() {1, 0})
        Dim signs() As Integer = {Math.Sign(inner(0, order(0))), Math.Sign(inner(1, order(1)))}
        For j = 0 To 1
            Assert.AreNotEqual(0, signs(j))
            For i = 0 To expected.GetUpperBound(0)
                Assert.AreEqual(signs(j) * expected(i, order(j)), fitted(i, j), 0.00000005)
            Next
        Next
        Return (order, signs)
    End Function

    Private Shared Function TwoFactorPromaxReference(initial(,) As Double, kaiser As Boolean, power As Double) As (Pattern As Double(,), Phi As Double(,))
        Dim angle = ObjectiveMaximizingAngle(RotationWorkingRows(initial, kaiser), 1.0, 0, 1)
        Dim orthogonal = PairRotated(initial, 0, 1, angle)
        Dim xx = 0.0, xy = 0.0, yy = 0.0
        Dim targetProducts(1, 1) As Double
        For i = 0 To initial.GetUpperBound(0)
            Dim x = orthogonal(i, 0), y = orthogonal(i, 1)
            xx += x * x
            xy += x * y
            yy += y * y
            For axis = 0 To 1
                Dim a = orthogonal(i, axis)
                Dim target = Math.Sign(a) * Math.Abs(a) ^ power
                targetProducts(0, axis) += x * target
                targetProducts(1, axis) += y * target
            Next
        Next
        Dim determinant = xx * yy - xy * xy
        Assert.IsTrue(determinant > 0.01)
        Dim t(1, 1) As Double
        For j = 0 To 1
            t(0, j) = (yy * targetProducts(0, j) - xy * targetProducts(1, j)) / determinant
            t(1, j) = (xx * targetProducts(1, j) - xy * targetProducts(0, j)) / determinant
        Next
        Dim tDet = t(0, 0) * t(1, 1) - t(0, 1) * t(1, 0)
        Assert.IsTrue(Math.Abs(tDet) > 0.01)
        Dim scale0 = Math.Sqrt(t(1, 1) ^ 2 + t(0, 1) ^ 2) / Math.Abs(tDet)
        Dim scale1 = Math.Sqrt(t(1, 0) ^ 2 + t(0, 0) ^ 2) / Math.Abs(tDet)
        Dim correlation = -(t(1, 1) * t(1, 0) + t(0, 1) * t(0, 0)) / (tDet ^ 2 * scale0 * scale1)
        Dim pattern(initial.GetUpperBound(0), 1) As Double
        For i = 0 To initial.GetUpperBound(0)
            pattern(i, 0) = scale0 * (orthogonal(i, 0) * t(0, 0) + orthogonal(i, 1) * t(1, 0))
            pattern(i, 1) = scale1 * (orthogonal(i, 0) * t(0, 1) + orthogonal(i, 1) * t(1, 1))
        Next
        Return (pattern, New Double(,) {{1.0, correlation}, {correlation, 1.0}})
    End Function

    <TestMethod>
    Public Sub CovarianceGlsMatchesIndependentJointOneFactorModel()
        Dim lambda() As Double = {1.0, 0.8, 1.2, 0.75}
        Dim uniqueness() As Double = {0.6, 1.0, 1.3, 1.4}
        Dim options = PrincipalComponents(headers:=True)
        options.Model.MatrixType = FactorAnalysisMatrixType.Covariance
        options.Model.Extraction = FactorAnalysisExtractionMethod.GeneralizedLeastSquares
        options.Model.RetentionValue = 1
        options.Model.Scores = FactorAnalysisScoreMethod.None
        Dim fitted = FactorApplicationService.Run(Source(CommonFactorRows(lambda, uniqueness)), options)
        Dim fit = fitted.Fit
        Dim summary = "factor-summary"
        Dim diagnostics = fit.GeneralizedLeastSquaresDiagnostics
        Assert.AreEqual(2, CInt(Measure(fitted, summary, "GLS nominal model degrees of freedom")))
        Assert.AreEqual(4, diagnostics.StartsAttempted)
        Assert.IsTrue(diagnostics.Objective < 0.00000001, diagnostics.Objective.ToString("R"))
        Assert.IsTrue(CDbl(Measure(fitted, FactorReport.StatusTableId, "GLS selected spectral gap")) > 0.01)
        Dim direction = Math.Sign(fit.PatternMatrix(0, 0))
        For i = 0 To lambda.Length - 1
            Assert.AreEqual(direction * lambda(i), fit.PatternMatrix(i, 0), 0.0005)
            Assert.AreEqual(uniqueness(i), fit.Uniquenesses(i), 0.0005)
            For j = 0 To lambda.Length - 1
                Dim expected = lambda(i) * lambda(j) + If(i = j, uniqueness(i), 0.0)
                Assert.AreEqual(expected, CDbl(Table(fitted, "factor-working-matrix")(i + 2, j + 1)), 0.00000001)
                Assert.AreEqual(expected, CDbl(Table(fitted, "factor-reproduced")(i + 2, j + 1)), 0.001)
            Next
        Next
        Console.WriteLine($"GLS objective={diagnostics.Objective:R} gradient={diagnostics.ProjectedGradient:R} curvature={diagnostics.MinimumFreeCurvature:R} gap={Measure(fitted, FactorReport.StatusTableId, "GLS selected spectral gap")} termination={diagnostics.Termination}")
    End Sub

    <TestMethod>
    Public Sub CovarianceGlsMatchesArchivedOrdinaryOneJointCriterion()
        ' Archived campaign12 factor/reference-v2 ordinary_one covariance and lavaan
        ' joint GLS result. Orthogonal sign contrasts synthesize observations with
        ' that sample covariance without recomputing the reference fit.
        Dim covariance(,) As Double = {
            {1, 0.46, 0.31, 0.28, 0.19},
            {0.46, 1, 0.36, 0.3, 0.22},
            {0.31, 0.36, 1, 0.4, 0.25},
            {0.28, 0.3, 0.4, 1, 0.35},
            {0.19, 0.22, 0.25, 0.35, 1}}
        Dim expectedLoadings() As Double = {0.587311485516149, 0.639362089097228, 0.593299143228724,
                                            0.588586274929244, 0.425085504890948}
        Dim expectedUniqueness() As Double = {0.618027047826254, 0.556155574712382, 0.636776051087806,
                                              0.603816200605351, 0.78074535617878}
        Dim options = PrincipalComponents(headers:=True)
        options.Model.MatrixType = FactorAnalysisMatrixType.Covariance
        options.Model.Extraction = FactorAnalysisExtractionMethod.GeneralizedLeastSquares
        options.Model.RetentionValue = 1
        options.Model.Scores = FactorAnalysisScoreMethod.None
        Dim fitted = FactorApplicationService.Run(Source(RowsFromCovariance(covariance)), options)
        Dim fit = fitted.Fit
        Dim diagnostics = fit.GeneralizedLeastSquaresDiagnostics
        Assert.IsTrue(fit.ExtractionConverged)
        Assert.AreEqual("PROJECTED_STATIONARITY_AND_TESTED_CURVATURE", diagnostics.Termination)
        Assert.AreEqual(0.058890064331786, diagnostics.Objective, 0.00000000005)
        Assert.IsTrue(diagnostics.ProjectedGradient <= diagnostics.EffectiveTolerance)
        Dim direction = Math.Sign(fit.PatternMatrix(0, 0))
        For i = 0 To expectedLoadings.Length - 1
            Assert.AreEqual(direction * expectedLoadings(i), fit.PatternMatrix(i, 0), 0.000002)
            Assert.AreEqual(expectedUniqueness(i), fit.Uniquenesses(i), 0.000002)
            For j = 0 To expectedLoadings.Length - 1
                Dim expected = expectedLoadings(i) * expectedLoadings(j) + If(i = j, expectedUniqueness(i), 0.0)
                Assert.AreEqual(expected, CDbl(Table(fitted, "factor-reproduced")(i + 2, j + 1)), 0.000004)
            Next
        Next
        Console.WriteLine($"archived ordinary_one GLS objective={diagnostics.Objective:R} gradient={diagnostics.ProjectedGradient:R} curvature={diagnostics.MinimumFreeCurvature:R} gap={Measure(fitted, FactorReport.StatusTableId, "GLS selected spectral gap")} termination={diagnostics.Termination}")
    End Sub

    <TestMethod>
    Public Sub FactorOriginalAndRetainedRowsStayAlignedWithDuplicateHeadings()
        Dim selectedRange = Source({New Double() {0, 2}, New Double() {1, 4}, New Double() {2, 0},
                             New Double() {4, 1}, New Double() {5, 7}}, firstRow:=12, firstColumn:=3)
        selectedRange.Rows(0)(0) = SpreadsheetCellValue.TextCell("Reading")
        selectedRange.Rows(0)(1) = SpreadsheetCellValue.TextCell("Reading")
        selectedRange.Rows(3)(1) = SpreadsheetCellValue.BlankCell()
        selectedRange.WorkbookName = ""
        Dim options = PrincipalComponents(headers:=True)
        options.Variables = {1, 0}
        options.Model.Missing = FactorAnalysisMissingValuePolicy.ListwiseDeletion
        options.RequestedRows = 10
        options.RequestedColumns = 2
        Dim result = FactorApplicationService.Run(selectedRange, options)
        CollectionAssert.AreEqual(New Integer() {13, 14, 16, 17}, result.Fit.AnalysisRowIds)
        CollectionAssert.AreEqual(New Integer() {15}, result.Input.ExcludedRows.ToArray())
        Dim scores = Table(result, FactorReport.ScoresTableId)
        CollectionAssert.AreEqual(New Integer() {13, 14, 16, 17}, Enumerable.Range(2, 4).Select(Function(i) CInt(scores(i, 0))).ToArray())
        Dim original = Table(result, FactorReport.DataTableId)
        Assert.AreEqual(7, original.GetLength(0))
        Assert.AreEqual(3, original.GetLength(1))
        Assert.AreEqual("OriginalRow", original(1, 0))
        Assert.AreEqual("Reading", original(1, 1))
        Assert.AreEqual("Reading", original(1, 2))
        Assert.AreEqual(2.0, CDbl(original(2, 1)))
        Assert.AreEqual(0.0, CDbl(original(2, 2)))
        Assert.AreEqual(15, CInt(original(4, 0)))
        Assert.IsNull(original(4, 1))
        Dim mapping = Table(result, FactorReport.RowsTableId)
        Assert.IsNull(mapping(4, 1))
        Assert.AreEqual(3, CInt(mapping(5, 1)))
        Assert.AreEqual("C12:D17", CStr(Measure(result, "factor-source", "Admitted range")))
        Assert.AreEqual("Unavailable", CStr(Measure(result, "factor-source", "Source workbook")))
        Assert.AreEqual(10, CInt(Measure(result, "factor-source", "Requested worksheet rows")))
        Assert.AreEqual(6, CInt(Measure(result, "factor-source", "Admitted worksheet rows")))
        Assert.AreEqual(1, CInt(Measure(result, "factor-summary", "Rows removed")))
        CollectionAssert.AreEqual(New String() {"column-2", "column-1"},
            Plot(result, FactorReport.LoadingPlotId).Data.PreparedXY.Series.Single().Points.Select(Function(point) point.ObservationKey).ToArray())
        options.Model.Missing = FactorAnalysisMissingValuePolicy.ErrorOnMissing
        Dim blank = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() FactorApplicationService.Run(selectedRange, options))
        Assert.AreEqual("FactorIssueBlank", blank.Report.Issues.Single().Code)
        Assert.AreEqual(15, blank.Report.Issues.Single().WorksheetRow)
        options.Model.Missing = FactorAnalysisMissingValuePolicy.ListwiseDeletion
        selectedRange.Rows(3)(1) = SpreadsheetCellValue.ErrorCell("Divided by zero", "#DIV/0!")
        Dim cellError = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() FactorApplicationService.Run(selectedRange, options))
        Assert.AreEqual("FactorIssueCellError", cellError.Report.Issues.Single().Code)
        StringAssert.Contains(cellError.Message, "#DIV/0!")
    End Sub

    <TestMethod>
    Public Sub FactorRankAndNonScoreResultsAreInvariantAcrossEstimators()
        Dim rows = Enumerable.Range(0, 8).Select(Function(i)
            Dim a = Sign(i, 4), b = Sign(i, 2), c = Sign(i, 1)
            Return New Double() {a, b, a + b, a + c}
        End Function).ToArray()
        Dim options = PrincipalComponents()
        options.Model.Extraction = FactorAnalysisExtractionMethod.PrincipalAxis
        options.Model.Communality = FactorAnalysisCommunalityInitialization.One
        options.Model.RetentionValue = 1.0
        Const tolerance As Double = 2.0E-12
        Dim root = 1.0 / Math.Sqrt(2.0)
        Dim correlation(,) As Double = {{1, 0, root, root}, {0, 1, root, 0},
                                        {root, root, 1, 0.5}, {root, 0, 0.5, 1}}
        Dim baseline As FactorAnalysisResult = Nothing
        For Each choice In {FactorAnalysisScoreMethod.None, FactorAnalysisScoreMethod.Bartlett, FactorAnalysisScoreMethod.Regression}
            options.Model.Scores = choice
            Dim result = FactorApplicationService.Run(Source(rows, headers:=False), options)
            Assert.AreEqual(3, CInt(Measure(result, FactorReport.StatusTableId, "Effective rank of working matrix")))
            Assert.AreEqual(1, CInt(Measure(result, FactorReport.StatusTableId, "Count selected by rule")))
            Assert.AreEqual(1, result.Fit.NumberOfFactors)
            Dim codes = result.Output.Artifacts.OfType(Of OutputDiagnosticArtifact)().Select(Function(item) item.Code).ToArray()
            CollectionAssert.Contains(codes, "factor.rank-deficient")
            CollectionAssert.Contains(codes, "factor.initial-spectrum-rank")
            For i = 0 To 3
                For j = 0 To 3
                    Assert.AreEqual(correlation(i, j), result.Fit.WorkingMatrix(i, j), tolerance)
                Next
            Next
            If baseline Is Nothing Then
                baseline = result
            Else
                Dim sign = Math.Sign(result.Fit.PatternMatrix(0, 0) * baseline.Fit.PatternMatrix(0, 0))
                Assert.AreNotEqual(0, sign)
                For i = 0 To 3
                    Assert.AreEqual(baseline.Fit.PatternMatrix(i, 0), sign * result.Fit.PatternMatrix(i, 0), tolerance)
                Next
                Assert.AreEqual(baseline.Fit.RMSR, result.Fit.RMSR, tolerance)
                Dim diagnostics = Table(result, "factor-factorability")
                Dim baselineDiagnostics = Table(baseline, "factor-factorability")
                For i = 0 To diagnostics.GetUpperBound(0)
                    Assert.AreEqual(baselineDiagnostics(i, 1), diagnostics(i, 1))
                Next
            End If
        Next
    End Sub

    <TestMethod>
    Public Sub FitRefusesUnresolvedCountsAndGlsDynamicOutsideItsDomain()
        Dim options = PrincipalComponents()
        Dim collinear = Enumerable.Range(1, 5).Select(Function(i) New Double() {i, 2 * i}).ToArray()
        Dim rank = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
            Sub() FactorApplicationService.Run(Source(collinear, headers:=False), options))
        Assert.AreEqual("FactorIssueRetentionRank", rank.Report.Issues.Single().Code)
        StringAssert.Contains(rank.Message, "numerical rank")
        options.Model.Extraction = FactorAnalysisExtractionMethod.GeneralizedLeastSquares
        options.Model.Retention = FactorAnalysisRetentionMethod.Eigenvalue
        options.Model.RetentionValue = 1
        Dim nominal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
            Sub() FactorApplicationService.Run(Source(BlockRows(), headers:=False), options))
        StringAssert.Contains(nominal.Message, "nominal common-factor parameter count")
        options.Model.Retention = FactorAnalysisRetentionMethod.Fixed
        options.Model.RetentionValue = 1
        Dim nearSingular = Enumerable.Range(0, 16).Select(Function(i) New Double() {
            Sign(i, 1), Sign(i, 1) + 0.000001 * Sign(i, 2), Sign(i, 4), Sign(i, 8)}).ToArray()
        Dim condition = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
            Sub() FactorApplicationService.Run(Source(nearSingular, headers:=False), options))
        StringAssert.Contains(condition.Message, "condition exceeds 1e12")
        options.Model.Extraction = FactorAnalysisExtractionMethod.PrincipalComponents
        options.Model.RetentionValue = 3
        Dim eligible = FactorApplicationService.Run(Source(BlockRows(), headers:=False), options)
        Assert.AreEqual(ChartAvailability.UnsupportedProjection, Plot(eligible, FactorReport.Loading3DPlotId).Data.PreparedXY.Availability)
    End Sub

    <TestMethod>
    Public Sub ProvisionalExtractionAndInsufficientPositiveRankAreReportedSeparately()
        Dim options = PrincipalComponents()
        options.Model.Extraction = FactorAnalysisExtractionMethod.PrincipalAxis
        options.Model.MaximumIterations = 1
        Dim provisional = FactorApplicationService.Run(Source(BlockRows(), headers:=False), options)
        Assert.IsFalse(provisional.Fit.ExtractionConverged)
        Assert.AreEqual(1, provisional.Fit.ExtractionIterations)
        Assert.AreEqual("ITERATION_LIMIT", CStr(Measure(provisional, FactorReport.StatusTableId, "Extraction termination")))
        Assert.AreEqual("NOT_REQUESTED", CStr(Measure(provisional, FactorReport.StatusTableId, "Rotation termination")))
        Assert.IsTrue(provisional.Output.Artifacts.Any(Function(artifact) artifact.Id = "factor-warning-extraction-unconverged"))
        options.Model.MaximumIterations = 250
        options.Model.Scores = FactorAnalysisScoreMethod.Bartlett
        Dim rows = Enumerable.Range(0, 16).Select(Function(i) New Double() {Sign(i, 1), Sign(i, 2), Sign(i, 4), Sign(i, 8)}).ToArray()
        ' For identity with SMC starts the entire reduced matrix is zero.
        Dim refused = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
            Sub() FactorApplicationService.Run(Source(rows, headers:=False), options))
        Assert.AreEqual("FactorIssuePositiveRank", refused.Report.Issues.Single().Code)
        options.Model.Extraction = FactorAnalysisExtractionMethod.PrincipalComponents
        Dim available = FactorApplicationService.Run(Source(rows, headers:=False), options)
        Assert.AreEqual("Available", CStr(Measure(available, FactorReport.StatusTableId, "Scores")))
        Assert.IsTrue(available.Output.Artifacts.Any(Function(artifact) artifact.Id = FactorReport.ScoresTableId))
        Assert.IsTrue(available.Output.Artifacts.Any(Function(artifact) artifact.Id = FactorReport.CoefficientsTableId))
        options.Model.Extraction = FactorAnalysisExtractionMethod.Alpha
        Dim unavailable = FactorApplicationService.Run(Source(rows, headers:=False), options)
        Assert.AreEqual("Unavailable", CStr(Measure(unavailable, FactorReport.StatusTableId, "Scores")))
        Assert.IsFalse(unavailable.Output.Artifacts.Any(Function(artifact) artifact.Id = FactorReport.ScoresTableId OrElse
                                                                        artifact.Id = FactorReport.CoefficientsTableId))
        Assert.IsTrue(unavailable.Output.Artifacts.Any(Function(artifact) artifact.Id = "factor-warning-scores-unavailable"))
        Dim token As New CancellationToken(canceled:=True)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() FactorApplicationService.Run(Source(rows, headers:=False), options, token))
    End Sub

    Private Shared Function BlockRows() As Double()()
        Return Enumerable.Range(0, 8).Select(Function(i)
            Dim a = Sign(i, 1), b = Sign(i, 2), c = Sign(i, 4)
            Return New Double() {a, 0.8 * a + 0.6 * b, c, 0.6 * c + 0.8 * a * b}
        End Function).ToArray()
    End Function

    Private Shared Function CommonFactorRows(loadings() As Double, uniqueness() As Double) As Double()()
        Dim contrasts() As Integer = {2, 4, 8, 3}
        ' Products of distinct sign contrasts sum to zero. Scaling gives exact sample
        ' covariance Lambda * Lambda' + Psi under the denominator n - 1.
        Return Enumerable.Range(0, 16).Select(Function(i) loadings.Select(Function(loading, j)
            Return Math.Sqrt(15.0 / 16) * (loading * Sign(i, 1) + Math.Sqrt(uniqueness(j)) * Sign(i, contrasts(j)))
        End Function).ToArray()).ToArray()
    End Function

    Private Shared Function RowsFromCovariance(covariance(,) As Double) As Double()()
        Dim dimension = covariance.GetLength(0)
        Dim lower(dimension - 1, dimension - 1) As Double
        For i = 0 To dimension - 1
            For j = 0 To i
                Dim remainder = covariance(i, j)
                For k = 0 To j - 1
                    remainder -= lower(i, k) * lower(j, k)
                Next
                lower(i, j) = If(i = j, Math.Sqrt(remainder), remainder / lower(j, j))
            Next
        Next
        Return Enumerable.Range(0, 16).Select(Function(row) Enumerable.Range(0, dimension).Select(Function(i)
            Return Math.Sqrt(15.0 / 16) * Enumerable.Range(0, i + 1).Sum(Function(j) lower(i, j) * Sign(row, j + 1))
        End Function).ToArray()).ToArray()
    End Function

    Private Shared Function Sign(i As Integer, mask As Integer) As Double
        Dim value = 1.0
        For bit = 0 To 3
            If (i And mask And (1 << bit)) <> 0 Then value = -value
        Next
        Return value
    End Function

    Private Shared Function PrincipalComponents(Optional headers As Boolean = False) As FactorInputAnalysisOptions
        Return New FactorInputAnalysisOptions With {
            .Header = If(headers, SpreadsheetHeaderMode.Required, SpreadsheetHeaderMode.None),
            .Model = New MultivariateFactorOptions With {
                .RetentionValue = 2, .Extraction = FactorAnalysisExtractionMethod.PrincipalComponents,
                .Rotation = FactorAnalysisRotationMethod.None}}
    End Function

    Private Shared Function Source(rows As Double()(), Optional headers As Boolean = True,
                                   Optional firstRow As Integer = 1, Optional firstColumn As Integer = 1) As SpreadsheetRangeData
        Dim width = rows(0).Length
        Dim height = rows.Length + If(headers, 1, 0)
        Dim first = SpreadsheetRangeAddress.ColumnLetters(firstColumn)
        Dim last = SpreadsheetRangeAddress.ColumnLetters(firstColumn + width - 1)
        Dim input As New SpreadsheetRangeData With {.WorkbookId = "factor-book", .WorkbookName = "Factor.xlsx",
            .WorksheetId = "factor-sheet", .WorksheetName = "Factor inputs", .StartRow = firstRow, .StartColumn = firstColumn,
            .Address = $"{first}{firstRow}:{last}{firstRow + height - 1}", .ColumnCount = width, .RowCount = height}
        If headers Then input.Rows.Add(Enumerable.Range(1, width).Select(Function(i) SpreadsheetCellValue.TextCell("X" & i)).ToList())
        For Each row In rows
            input.Rows.Add(row.Select(AddressOf SpreadsheetCellValue.NumberCell).ToList())
        Next
        Return input
    End Function

    Private Shared Function Plot(result As FactorAnalysisResult, id As String) As OutputPlotArtifact
        Return result.Output.Artifacts.OfType(Of OutputPlotArtifact)().Single(Function(artifact) artifact.Id = id)
    End Function

    Private Shared Function Table(result As FactorAnalysisResult, id As String) As Object(,)
        Return result.Output.Artifacts.OfType(Of OutputTableArtifact)().Single(Function(artifact) artifact.Id = id).Model.Values
    End Function

    Private Shared Function Measure(result As FactorAnalysisResult, id As String, name As String) As Object
        Dim values = Table(result, id)
        For i = 2 To values.GetUpperBound(0)
            If CStr(values(i, 0)) = name Then Return values(i, 1)
        Next
        Assert.Fail("Missing factor report measure " & name)
        Return Nothing
    End Function
End Class
