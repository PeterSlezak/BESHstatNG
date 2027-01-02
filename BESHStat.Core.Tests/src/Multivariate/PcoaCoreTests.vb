Option Explicit On
Option Strict On

Imports System
Imports System.IO
Imports System.Text.Json
Imports System.Threading
Imports BESHStatNG.Core.Multivariate
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PcoaCoreTests
    Private Const Precision As Double = 1.0E-10
    Private Shared ReadOnly Rectangle As Double(,) = {{0.0, 0.0}, {4.0, 0.0}, {0.0, 3.0}, {4.0, 3.0}}
    Private Shared ReadOnly Triangle As Double(,) = {{0.0, 1.0, 3.0}, {1.0, 0.0, 1.0}, {3.0, 1.0, 0.0}}

    <TestMethod>
    Public Sub RectangleAgreesAcrossRoutesAndDimensionRules()
        Dim condensed = PcoaDistances.ExpandCondensed({4.0, 3.0, 5.0, 5.0, 3.0, 4.0}, PcoaCorrection.None)
        Dim square As Double(,) = {{0.0, 4.0, 3.0, 5.0}, {4.0, 0.0, 5.0, 3.0},
                                    {3.0, 5.0, 0.0, 4.0}, {5.0, 3.0, 4.0, 0.0}}
        Dim raw = RawDistances(Rectangle)
        For Each route As Double(,) In {raw, square, condensed}
            Dim fit = PcoaFit.Fit(route, 0.8)
            Assert.AreEqual(2, fit.RetainedDimensions)
            Assert.AreEqual(16.0, fit.EffectiveSpectrum.Eigenvalue(0), Precision)
            Assert.AreEqual(9.0, fit.EffectiveSpectrum.Eigenvalue(1), Precision)
            Assert.AreEqual(2, fit.EffectiveSpectrum.ZeroCount)
            Assert.AreEqual(0.64, fit.EffectiveSpectrum.PositiveShare(0), Precision)
            Assert.AreEqual(0.36, fit.EffectiveSpectrum.PositiveShare(1), Precision)
            Assert.AreEqual(1.0, fit.Gof1, Precision)
            Assert.AreEqual(1.0, fit.Gof2, Precision)
            For i = 0 To 3
                For j = 0 To 3
                    Assert.AreEqual(square(i, j), fit.MatrixValue(PcoaMatrix.Original, i, j), Precision)
                    Assert.AreEqual(square(i, j), fit.MatrixValue(PcoaMatrix.Fitted, i, j), Precision)
                    Assert.AreEqual(0.0, fit.MatrixValue(PcoaMatrix.Residuals, i, j), Precision)
                Next
            Next
        Next
        Dim one = PcoaFit.Fit(raw, 1)
        Assert.AreEqual(0.64, one.Gof1, Precision)
        Assert.AreEqual(0.64, one.Gof2, Precision)
        Assert.AreEqual(3.0, one.MatrixValue(PcoaMatrix.Residuals, 0, 2), Precision)
        Dim three = PcoaFit.Fit(raw, 3)
        Assert.AreEqual(3, three.RequestedDimensions)
        Assert.AreEqual(2, three.RetainedDimensions)
    End Sub

    <TestMethod>
    Public Sub IndefiniteTriangleHasSignedRootsAndBothCorrections()
        Dim original = PcoaFit.Fit(Triangle, 0)
        Assert.AreEqual(1, original.RetainedDimensions)
        Assert.AreEqual(4.5, original.OriginalSpectrum.Eigenvalue(0), Precision)
        Assert.AreEqual(PcoaAxisKind.Zero, original.OriginalSpectrum.Kind(1))
        Assert.AreEqual(-5.0 / 6.0, original.OriginalSpectrum.Eigenvalue(2), Precision)
        Assert.AreEqual(27.0 / 32.0, original.Gof1, Precision)
        Assert.AreEqual(1.0, original.Gof2, Precision)
        Assert.AreEqual(5.0 / 27.0, original.OriginalSpectrum.NegativeRatio, Precision)
        Dim negative = original.NegativeCoordinate(0, 0)
        Assert.AreEqual(original.MatrixValue(PcoaMatrix.CenteredGram, 0, 0),
                        original.PositiveCoordinate(0, 0) ^ 2 - negative ^ 2, Precision)
        Dim lingoes = PcoaFit.Fit(Triangle, correction:=PcoaCorrection.Lingoes)
        Assert.AreEqual(5.0 / 6.0, lingoes.CorrectionConstant, Precision)
        Assert.AreEqual(5.0 / 3.0, lingoes.SquaredDistanceAddition, Precision)
        Assert.AreEqual(16.0 / 3.0, lingoes.EffectiveSpectrum.Eigenvalue(0), Precision)
        Assert.AreEqual(Math.Sqrt(8.0 / 3.0), lingoes.MatrixValue(PcoaMatrix.Effective, 0, 1), Precision)
        Dim cailliez = PcoaFit.Fit(Triangle, correction:=PcoaCorrection.Cailliez)
        Assert.AreEqual(1.0, cailliez.CorrectionConstant, Precision)
        Assert.AreEqual(0.0, cailliez.SquaredDistanceAddition)
        Assert.AreEqual(8.0, cailliez.EffectiveSpectrum.Eigenvalue(0), Precision)
        Assert.AreEqual(2.0, cailliez.MatrixValue(PcoaMatrix.Effective, 0, 1), Precision)
        Assert.AreEqual(4.0, cailliez.MatrixValue(PcoaMatrix.Effective, 0, 2), Precision)
        Assert.AreEqual(2.0, cailliez.MatrixValue(PcoaMatrix.Effective, 1, 2), Precision)
        Assert.AreEqual(0, cailliez.EffectiveSpectrum.NegativeCount)
    End Sub

    <TestMethod>
    Public Sub ManhattanSquarePreservesTiedGeometry()
        Dim square = PcoaDistances.FromObservations({{0.0, 0.0}, {1.0, 0.0}, {1.0, 1.0}, {0.0, 1.0}},
                                                    PcoaMetric.Manhattan, False, 2.0, PcoaCorrection.None)
        Dim original = PcoaFit.Fit(square, 1)
        Assert.IsTrue(original.SplitsTie)
        Assert.AreEqual(2.0, original.OriginalSpectrum.Eigenvalue(0), Precision)
        Assert.AreEqual(2.0, original.OriginalSpectrum.Eigenvalue(1), Precision)
        Assert.AreEqual(-1.0, original.OriginalSpectrum.Eigenvalue(3), Precision)
        For Each method In {PcoaCorrection.Lingoes, PcoaCorrection.Cailliez}
            Dim fit = PcoaFit.Fit(square, 0, method)
            Dim constant = If(method = PcoaCorrection.Lingoes, 1.0, Math.Sqrt(2.0))
            Dim root = If(method = PcoaCorrection.Lingoes, 3.0, 3.0 + 2.0 * Math.Sqrt(2.0))
            Assert.AreEqual(constant, fit.CorrectionConstant, Precision)
            Assert.AreEqual(root, fit.EffectiveSpectrum.Eigenvalue(0), Precision)
            Assert.AreEqual(root, fit.EffectiveSpectrum.Eigenvalue(1), Precision)
            For i = 0 To 3
                For j = 0 To 3
                    Dim expected = If(i = j, 0.0, If(method = PcoaCorrection.Lingoes,
                                      Math.Sqrt(square(i, j) ^ 2 + 2.0 * constant), square(i, j) + constant))
                    Assert.AreEqual(expected, fit.MatrixValue(PcoaMatrix.Effective, i, j), Precision)
                    Assert.AreEqual(expected, fit.MatrixValue(PcoaMatrix.Fitted, i, j), Precision)
                Next
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub SuppliedWeightUnitsScaleRootsWithoutChangingGeometry()
        Dim raw = RawDistances({{0.0}, {1.0}, {3.0}})
        Dim fit = PcoaFit.Fit(raw, weights:={1.0, 2.0, 1.0})
        Dim scaled = PcoaFit.Fit(raw, weights:={10.0, 20.0, 10.0})
        Assert.AreEqual(4.75, fit.EffectiveSpectrum.Eigenvalue(0), Precision)
        Assert.AreEqual(47.5, scaled.EffectiveSpectrum.Eigenvalue(0), Precision)
        Dim scores = {-1.25, -0.25, 1.75}
        Dim weights = {1.0, 2.0, 1.0}
        For i = 0 To 2
            Assert.AreEqual(scores(i), fit.PositiveCoordinate(i, 0), Precision)
            Assert.AreEqual(scores(i), scaled.PositiveCoordinate(i, 0), Precision)
            For j = 0 To 2
                Dim gram = scores(i) * scores(j)
                Dim weighted = gram * Math.Sqrt(weights(i) * weights(j))
                Assert.AreEqual(gram, fit.MatrixValue(PcoaMatrix.CenteredGram, i, j), Precision)
                Assert.AreEqual(weighted, fit.MatrixValue(PcoaMatrix.WeightedGram, i, j), Precision)
                Assert.AreEqual(-2.0 * gram, fit.MatrixValue(PcoaMatrix.CenteredSquaredDistances, i, j), Precision)
                Assert.AreEqual(-2.0 * weighted, fit.MatrixValue(PcoaMatrix.WeightedCenteredSquaredDistances, i, j), Precision)
            Next
        Next
        Assert.AreEqual(fit.Gof1, scaled.Gof1, Precision)
        Assert.AreEqual(fit.Gof2, scaled.Gof2, Precision)
    End Sub

    <TestMethod>
    Public Sub RawMetricsUseSpecifiedConventions()
        Dim data As Double(,) = {{0.0, 0.0, 1.0, 1.0, 1.0, 1.0}, {1.0, 0.0, 1.0, 1.0, 0.0, 1.0}}
        Dim expected = {Math.Sqrt(2.0), 2.0, 1.0, Math.Pow(2.0, 1.0 / 1.5), 2.4, 0.4, 0.25}
        For Each metric As PcoaMetric In [Enum].GetValues(GetType(PcoaMetric))
            Dim distances = PcoaDistances.FromObservations(data, metric, False, 1.5, PcoaCorrection.None)
            Assert.AreEqual(expected(CInt(metric)), distances(0, 1), Precision, metric.ToString())
        Next
        Assert.AreEqual(2.0, PcoaDistances.FromObservations(data, PcoaMetric.Minkowski, False, 1.0, PcoaCorrection.None)(0, 1))
        Assert.AreEqual(Math.Sqrt(2.0), PcoaDistances.FromObservations(data, PcoaMetric.Minkowski, False, 2.0, PcoaCorrection.None)(0, 1))
        Dim zero As Double(,) = {{0.0}, {0.0}}
        Assert.AreEqual(0.0, PcoaDistances.FromObservations(zero, PcoaMetric.Binary, False, 2.0, PcoaCorrection.None)(0, 1))
        Assert.ThrowsException(Of ArgumentException)(Sub() PcoaDistances.FromObservations(zero, PcoaMetric.Canberra, False, 2.0, PcoaCorrection.None))
        Assert.ThrowsException(Of ArgumentException)(Sub() PcoaDistances.FromObservations(zero, PcoaMetric.BrayCurtis, False, 2.0, PcoaCorrection.None))
        Dim standardized = PcoaDistances.FromObservations({{10.0, 10.0}, {20.0, 200.0}},
                                                           PcoaMetric.Euclidean, True, 2.0, PcoaCorrection.None)
        Assert.AreEqual(2.0, standardized(0, 1), Precision)
    End Sub

    <TestMethod>
    Public Sub RescalingAndPermutingRetainEuclideanGeometry()
        Dim original = RawDistances(Rectangle)
        Dim permutation = {1, 3, 0, 2}
        For Each factor In {1.0E-140, 1.0E+140}
            Dim matrix(3, 3) As Double
            For i = 0 To 3
                For j = 0 To 3
                    matrix(i, j) = original(permutation(i), permutation(j)) * factor
                Next
            Next
            Dim fit = PcoaFit.Fit(matrix, 0, PcoaCorrection.Cailliez)
            Assert.AreEqual(0.0, fit.CorrectionConstant)
            Assert.AreEqual(16.0, fit.EffectiveSpectrum.Eigenvalue(0) / factor / factor, Precision)
            Assert.AreEqual(9.0, fit.EffectiveSpectrum.Eigenvalue(1) / factor / factor, Precision)
            For i = 0 To 3
                For j = 0 To 3
                    Assert.AreEqual(original(permutation(i), permutation(j)),
                                    fit.MatrixValue(PcoaMatrix.Fitted, i, j) / factor, Precision)
                Next
            Next
        Next
        Dim duplicates = PcoaFit.Fit(RawDistances({{0.0}, {1.0}, {1.0}}))
        Assert.AreEqual(0.0, duplicates.MatrixValue(PcoaMatrix.Fitted, 1, 2), Precision)
        Dim two = PcoaFit.Fit(RawDistances({{1002.0}, {1005.0}}))
        Assert.AreEqual(1, two.RetainedDimensions)
        Assert.AreEqual(4.5, two.EffectiveSpectrum.Eigenvalue(0), Precision)
    End Sub

    <TestMethod>
    Public Sub ValidationRejectsInvalidInputsAndChecksCapacityBeforeExpansion()
        Assert.ThrowsException(Of ArgumentException)(Sub() PcoaFit.Fit(New Double(2, 1) {}))
        Assert.ThrowsException(Of ArgumentException)(Sub() PcoaFit.Fit({{0.0, 1.0}, {2.0, 0.0}}))
        Assert.ThrowsException(Of ArgumentException)(Sub() PcoaFit.Fit({{0.0, 1.0}, {1.0, 0.01}}))
        Assert.ThrowsException(Of ArgumentException)(Sub() PcoaFit.Fit({{0.0, 1.0}, {-1.0, 0.0}}))
        Assert.ThrowsException(Of ArgumentException)(Sub() PcoaFit.Fit({{0.0, 1.0}, {Double.NaN, 0.0}}))
        Assert.ThrowsException(Of ArgumentException)(Sub() PcoaFit.Fit({{0.0, 0.0}, {0.0, 0.0}}))
        Assert.ThrowsException(Of ArgumentException)(Sub() PcoaFit.Fit(Triangle, 1.5))
        Assert.ThrowsException(Of ArgumentException)(Sub() PcoaFit.Fit(Triangle, weights:={1.0, 0.0, 2.0}))
        Assert.ThrowsException(Of ArgumentException)(Sub() PcoaFit.Fit(Triangle, weights:={1.0, 2.0}))
        Assert.ThrowsException(Of ArithmeticException)(Sub() PcoaFit.Fit({{0.0, 1.0E+200}, {1.0E+200, 0.0}}))
        Assert.ThrowsException(Of ArgumentException)(Sub() PcoaDistances.CondensedOrder(2, PcoaCorrection.None))
        Assert.AreEqual(128, PcoaDistances.CondensedOrder(8128, PcoaCorrection.None))
        Assert.ThrowsException(Of ArgumentException)(Sub() PcoaDistances.CondensedOrder(8129, PcoaCorrection.None))
        Assert.AreEqual(48, PcoaDistances.CondensedOrder(1128, PcoaCorrection.Cailliez))
        Assert.ThrowsException(Of ArgumentException)(Sub() PcoaDistances.CondensedOrder(1129, PcoaCorrection.Cailliez))
        Assert.ThrowsException(Of ArgumentException)(Sub() PcoaDistances.FromObservations({{1.0}, {1.0}}, PcoaMetric.Euclidean, True, 2, PcoaCorrection.None))
        Assert.IsTrue(PcoaFit.Fit({{1.0E-13, 1.0}, {1.0 + 1.0E-13, 0.0}}).NormalizedInput)
        Assert.ThrowsException(Of OperationCanceledException)(
            Sub() PcoaFit.Fit(Triangle, correction:=PcoaCorrection.Cailliez, cancellation:=New CancellationToken(True)))
    End Sub

    <TestMethod>
    Public Sub IrregularWeightedGeometryMatchesIndependentControls()
        Dim distances As Double(,) = {{0.0, 1.0, 3.0, 2.0, 2.0}, {1.0, 0.0, 1.0, 4.0, 0.0},
                                      {3.0, 1.0, 0.0, 2.0, 3.0}, {2.0, 4.0, 2.0, 0.0, 1.0},
                                      {2.0, 0.0, 3.0, 1.0, 0.0}}
        Dim weights = {1.0, 2.0, 0.5, 4.0, 3.0}
        Dim roots As Double(,) = {{22.708790300829889, 4.214551107159991, 2.721438046614782},
                                  {39.4864872864677, 14.869718341168705, 7.635981753391654},
                                  {144.94742186491558, 55.013321090322179, 29.334797958062506}}
        Dim constants = {0.0, 5.673974593759944, 5.868016713951461}
        Dim gof1 = {0.664320251799735, 0.876823482506627, 0.872065554169872}
        Dim gof2 = {0.908198404687674, 0.876823482506627, 0.872065554169872}
        For Each correction As PcoaCorrection In [Enum].GetValues(GetType(PcoaCorrection))
            Dim fit = PcoaFit.Fit(distances, 2, correction, weights)
            Dim stage = CInt(correction)
            Assert.AreEqual(constants(stage), fit.CorrectionConstant, Precision)
            For axis = 0 To 2
                Assert.AreEqual(roots(stage, axis), fit.EffectiveSpectrum.Eigenvalue(axis), Precision)
            Next
            Assert.AreEqual(-10.882874692699822, fit.OriginalSpectrum.Eigenvalue(4), Precision)
            Assert.AreEqual(gof1(stage), fit.Gof1, Precision)
            Assert.AreEqual(gof2(stage), fit.Gof2, Precision)
            Dim expectedZeroPair = If(correction = PcoaCorrection.Lingoes, Math.Sqrt(2.0 * constants(stage)), constants(stage))
            Assert.AreEqual(0.0, fit.MatrixValue(PcoaMatrix.Original, 1, 4))
            Assert.AreEqual(expectedZeroPair, fit.MatrixValue(PcoaMatrix.Effective, 1, 4), Precision)
        Next
    End Sub

    <TestMethod>
    Public Sub CapacityBoundsFitFullOrdinationsAndRefuseOversizedInputs()
        Dim ordinary = PcoaDistances.MaximumObjects
        Dim line(ordinary - 1, 0) As Double
        For i = 0 To ordinary - 1
            line(i, 0) = i
        Next
        Dim fit = PcoaFit.Fit(RawDistances(line), 0)
        Assert.AreEqual(ordinary, fit.ObjectCount)
        Assert.AreEqual(1, fit.RetainedDimensions)
        Assert.AreEqual(ordinary - 1.0, fit.MatrixValue(PcoaMatrix.Fitted, 0, ordinary - 1), Precision)
        Assert.ThrowsException(Of ArgumentException)(Sub() RawDistances(New Double(ordinary, 0) {}))

        Dim correctionLimit = PcoaDistances.MaximumCailliezObjects
        Dim distances(correctionLimit - 1, correctionLimit - 1) As Double
        For i = 0 To correctionLimit - 2
            For j = i + 1 To correctionLimit - 1
                Dim value = 0.5 + CDbl((i * j + i + 3 * j) Mod 23) / 5.0
                distances(i, j) = value
                distances(j, i) = value
            Next
        Next
        Dim corrected = PcoaFit.Fit(distances, 0, PcoaCorrection.Cailliez)
        Assert.AreEqual(correctionLimit, corrected.ObjectCount)
        Assert.IsTrue(corrected.CorrectionConstant > 0)
        Assert.AreEqual(0, corrected.EffectiveSpectrum.NegativeCount)
        Assert.ThrowsException(Of ArgumentException)(
            Sub() PcoaFit.Fit(New Double(correctionLimit, correctionLimit) {}, correction:=PcoaCorrection.Cailliez))
    End Sub

    <TestMethod>
    Public Sub SignedGramPreservingPerturbationFailsWeightedOrthogonality()
        ' A hyperbolic rotation preserves the signed Gram and the centroid.
        ' It mixes positive and negative axes, destroying weighted orthogonality.
        Dim scores As Double(,) = {{1.0, 0.0, 0.5}, {-1.0, 0.0, 0.5}, {0.0, 0.0, -1.0}}
        Dim gram(2, 2) As Double
        Dim perturbed(2, 2) As Double
        Dim cosine = Math.Cosh(0.25)
        Dim sine = Math.Sinh(0.25)
        For i = 0 To 2
            For j = 0 To 2
                gram(i, j) = scores(i, 0) * scores(j, 0) - scores(i, 2) * scores(j, 2)
            Next
            perturbed(i, 0) = cosine * scores(i, 0) + sine * scores(i, 2)
            perturbed(i, 2) = sine * scores(i, 0) + cosine * scores(i, 2)
        Next
        Dim spectrum As New PcoaSpectrum({2.0, 0.0, -1.5}, 1.0E-13, 1.0, 1.0)
        Dim factors = {1.0, 1.0, 1.0}
        PcoaFit.VerifyGeometry(gram, scores, spectrum, factors, CancellationToken.None)
        Dim failure = Assert.ThrowsException(Of ArithmeticException)(
            Sub() PcoaFit.VerifyGeometry(gram, perturbed, spectrum, factors, CancellationToken.None))
        StringAssert.Contains(failure.Message, "orthogonality")
    End Sub

    <TestMethod>
    Public Sub AllArchivedCasesMatchCompiledSignedOutputs()
        Using controls = JsonDocument.Parse(File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "TestData", "Pcoa", "independent-controls.json")))
            Assert.AreEqual(15, controls.RootElement.GetArrayLength())
            For Each fixture In controls.RootElement.EnumerateArray()
                Dim name = fixture.GetProperty("name").GetString()
                Dim method = fixture.GetProperty("correction").GetString()
                Dim distances = fixture.GetProperty("distances")
                Dim weights = fixture.GetProperty("weights").EnumerateArray().Select(Function(value) value.GetDouble()).ToArray()
                Dim n = weights.Length
                Dim matrix(n - 1, n - 1) As Double
                For i = 0 To n - 1
                    For j = 0 To n - 1
                        matrix(i, j) = distances(i)(j).GetDouble()
                    Next
                Next
                Dim fit = PcoaFit.Fit(matrix, fixture.GetProperty("k").GetInt32(), [Enum].Parse(Of PcoaCorrection)(method, True), weights)
                Dim original = fixture.GetProperty("original")
                Dim effective = fixture.GetProperty("eigenvalues")
                Dim errors(7) As Double
                For i = 0 To n - 1
                    errors(0) = Math.Max(errors(0), Math.Abs(fit.OriginalSpectrum.Eigenvalue(i) - original(i).GetDouble()))
                    errors(1) = Math.Max(errors(1), Math.Abs(fit.EffectiveSpectrum.Eigenvalue(i) - effective(i).GetDouble()))
                Next
                errors(2) = Math.Abs(fit.CorrectionConstant - fixture.GetProperty("constant").GetDouble())
                errors(3) = Math.Abs(fit.Gof1 - fixture.GetProperty("gof")(0).GetDouble())
                errors(4) = Math.Abs(fit.Gof2 - fixture.GetProperty("gof")(1).GetDouble())
                Dim kinds = {PcoaMatrix.Effective, PcoaMatrix.Fitted, PcoaMatrix.Residuals}
                Dim quantities = {"effective", "fitted", "residuals"}
                For quantity = 0 To kinds.Length - 1
                    Dim expected = fixture.GetProperty(quantities(quantity))
                    For i = 0 To n - 1
                        For j = 0 To n - 1
                            errors(5 + quantity) = Math.Max(errors(5 + quantity),
                                Math.Abs(fit.MatrixValue(kinds(quantity), i, j) - expected(i)(j).GetDouble()))
                        Next
                    Next
                Next
                For i = 0 To n - 1
                    Assert.AreEqual(0.0, fit.MatrixValue(PcoaMatrix.Effective, i, i))
                Next
                Console.WriteLine("PC1 " & name & " " & method & " " & JsonSerializer.Serialize(errors))
                For Each difference In errors
                    Assert.AreEqual(0.0, difference, Precision, name & " " & method)
                Next
            Next
        End Using
    End Sub

    <TestMethod>
    Public Sub TranslatedRotatedRectangleMatchesSampleCovariancePca()
        Dim rotated As Double(,) = {{0.0, 0.0}, {2.4, 3.2}, {-2.4, 1.8}, {0.0, 5.0}}
        Dim centered(3, 1) As Double
        For i = 0 To 3
            centered(i, 0) = rotated(i, 0)
            centered(i, 1) = rotated(i, 1) - 2.5
            rotated(i, 0) += 132.0
            rotated(i, 1) -= 217.0
        Next
        Dim a = 0.0, b = 0.0, c = 0.0
        For i = 0 To 3
            a += centered(i, 0) ^ 2 / 3.0
            b += centered(i, 0) * centered(i, 1) / 3.0
            c += centered(i, 1) ^ 2 / 3.0
        Next
        Dim span = Math.Sqrt((a - c) ^ 2 + 4.0 * b ^ 2)
        Dim fit = PcoaFit.Fit(RawDistances(rotated), 2)
        Assert.AreEqual(3.0 * (a + c + span) / 2.0, fit.EffectiveSpectrum.Eigenvalue(0), Precision)
        Assert.AreEqual(3.0 * (a + c - span) / 2.0, fit.EffectiveSpectrum.Eigenvalue(1), Precision)
        For i = 0 To 3
            For j = 0 To 3
                Dim expected = centered(i, 0) * centered(j, 0) + centered(i, 1) * centered(j, 1)
                Dim reconstructed = fit.PositiveCoordinate(i, 0) * fit.PositiveCoordinate(j, 0) +
                                    fit.PositiveCoordinate(i, 1) * fit.PositiveCoordinate(j, 1)
                Assert.AreEqual(expected, reconstructed, Precision)
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub RelativeZeroClassificationPreservesResolvableSignedRoots()
        For Each offset In {-5.0E-13, -3.0E-14, 3.0E-14, 5.0E-13}
            Dim edge = 2.0 + offset
            Dim fit = PcoaFit.Fit({{0.0, 1.0, edge}, {1.0, 0.0, 1.0}, {edge, 1.0, 0.0}}, 1)
            Dim eigenvalue = (4.0 - edge * edge) / 6.0
            Dim material = Math.Abs(offset) > 1.0E-13
            Dim axis = If(offset < 0.0, 1, 2)
            Assert.AreEqual(eigenvalue, fit.EffectiveSpectrum.Eigenvalue(axis), 2.0E-15)
            Assert.AreEqual(If(material, If(offset < 0.0, PcoaAxisKind.Positive, PcoaAxisKind.Negative), PcoaAxisKind.Zero),
                            fit.EffectiveSpectrum.Kind(axis))
        Next
    End Sub

    <TestMethod>
    Public Sub WeightedSignedGeometrySurvivesTruncationAndExtremeScale()
        Dim weights = {1.0, 2.0, 3.0}
        For Each factor In {1.0E-120, 1.0, 1.0E+120}
            Dim scaled = {{0.0, factor, 3.0 * factor}, {factor, 0.0, factor}, {3.0 * factor, factor, 0.0}}
            For Each weightUnit In {1.0, 10.0}
                Dim fit = PcoaFit.Fit(scaled, 1, weights:=weights.Select(Function(value) value * weightUnit).ToArray())
                Dim cross = 0.0, pNorm = 0.0, nNorm = 0.0, pCenter = 0.0, nCenter = 0.0
                For i = 0 To 2
                    Dim x = fit.PositiveCoordinate(i, 0) / factor
                    Dim y = fit.NegativeCoordinate(i, 0) / factor
                    cross += weights(i) * x * y
                    pNorm += weights(i) * x * x
                    nNorm += weights(i) * y * y
                    pCenter += weights(i) * x
                    nCenter += weights(i) * y
                    For j = 0 To 2
                        Dim expected = fit.MatrixValue(PcoaMatrix.CenteredGram, i, j) / factor / factor
                        Assert.AreEqual(expected, x * (fit.PositiveCoordinate(j, 0) / factor) -
                            y * (fit.NegativeCoordinate(j, 0) / factor), Precision)
                    Next
                Next
                Assert.AreEqual(0.0, cross, Precision)
                Assert.AreEqual(0.0, pCenter, Precision)
                Assert.AreEqual(0.0, nCenter, Precision)
                Assert.AreEqual(fit.EffectiveSpectrum.Eigenvalue(0) / factor / factor / weightUnit, pNorm, Precision)
                Assert.AreEqual(-fit.EffectiveSpectrum.Eigenvalue(2) / factor / factor / weightUnit, nNorm, Precision)
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub InProgressCancellationPropagatesDuringOrdinaryFitAndCailliezSearch()
        For Each stage In {PcoaFit.FitStage.OriginalSolved, PcoaFit.FitStage.CailliezTrialSolved}
            Dim correction = If(stage = PcoaFit.FitStage.OriginalSolved, PcoaCorrection.None, PcoaCorrection.Cailliez)
            Using attempt As New CancellationTokenSource()
                Dim completed As PcoaFitResult = Nothing
                Dim visits = 0
                Dim failure = Assert.ThrowsException(Of OperationCanceledException)(
                    Sub() completed = PcoaFit.FitWithProgress(Triangle, 1, correction, Nothing, attempt.Token,
                        Sub(observed)
                            If observed <> stage Then Return
                            visits += 1
                            attempt.Cancel()
                        End Sub))
                Assert.AreEqual(attempt.Token, failure.CancellationToken)
                Assert.AreEqual(1, visits)
                Assert.IsNull(completed)
            End Using
            Using retry As New CancellationTokenSource()
                Assert.AreEqual(1, PcoaFit.Fit(Triangle, 1, correction, cancellation:=retry.Token).RetainedDimensions)
            End Using
        Next
    End Sub

    Private Shared Function RawDistances(data As Double(,)) As Double(,)
        Return PcoaDistances.FromObservations(data, PcoaMetric.Euclidean, False, 2.0, PcoaCorrection.None)
    End Function
End Class
