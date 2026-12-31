Option Strict On

Imports System
Imports System.IO
Imports System.Linq
Imports System.Text.Json
Imports System.Globalization
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ManovaTests
    Private Const Tolerance As Double = 1.0E-10
    Private Shared ReadOnly Folder As String = Path.Combine(AppContext.BaseDirectory, "Manova")

    Private Shared Sub Near(expected As Double, actual As Double)
        Assert.IsTrue(Math.Abs(expected - actual) <= Tolerance * (1 + Math.Abs(expected)), $"{expected:R} vs {actual:R}")
    End Sub

    Private Shared Function ReadData(name As String, Optional recode As Boolean = False) As (Y As Double(,), A As Integer(), B As Integer())
        Dim rows = File.ReadAllLines(Path.Combine(Folder, name & ".csv")).Skip(1).Select(Function(line) line.Split(","c)).ToArray()
        Dim two = name = "two" OrElse name = "unbalanced"
        Dim width = If(name = "repeated", 3, 2)
        Dim y(rows.Length - 1, width - 1) As Double
        Dim a(rows.Length - 1) As Integer, b(rows.Length - 1) As Integer
        For i = 0 To rows.Length - 1
            a(i) = Integer.Parse(rows(i)(1).Substring(1), CultureInfo.InvariantCulture) - 1
            If recode Then a(i) = (a(i) + 1) Mod 3
            If two Then b(i) = Integer.Parse(rows(i)(2).Substring(1), CultureInfo.InvariantCulture) - 1
            For j = 0 To width - 1
                y(i, j) = Double.Parse(rows(i)(j + If(two, 3, 2)), CultureInfo.InvariantCulture)
            Next
        Next
        Return (y, a, b)
    End Function

    <DataTestMethod>
    <DataRow("one")>
    <DataRow("two")>
    <DataRow("unbalanced")>
    <DataRow("repeated")>
    Public Sub ManovaFrozenCriteria(name As String)
        Dim data = ReadData(name)
        Dim two = name = "two" OrElse name = "unbalanced"
        Dim repeated = name = "repeated"
        Dim fit = ManovaFit.Fit(data.Y, data.A, 3, data.B, 2, If(two, ManovaDesign.Crossed, ManovaDesign.OneWay))
        Using doc = JsonDocument.Parse(File.ReadAllText(Path.Combine(Folder, "expected.json")))
            Dim reference = doc.RootElement.GetProperty(name)
            Assert.AreEqual(reference.GetProperty("v").GetInt32(), fit.ResidualDf)
            If Not repeated Then CheckMatrix(reference.GetProperty("E"), fit.ErrorSscp)
            Dim terms = reference.GetProperty("terms")
            For Each effect In fit.Effects(ManovaSumsOfSquares.TypeIII, repeated)
                If effect.Key.StartsWith("Average:", StringComparison.Ordinal) Then Continue For
                Dim key = If(effect.Key = "Occasion:A", "A", effect.Key)
                CheckEffect(terms.GetProperty(key), effect)
            Next
            If two Then
                For j = 0 To 1
                    CheckEffect(terms.GetProperty($"A within B{j + 1}"), fit.SimpleEffect(True, j))
                Next
                For j = 0 To 2
                    CheckEffect(terms.GetProperty($"B within A{j + 1}"), fit.SimpleEffect(False, j))
                Next
            End If
            If Not repeated Then
                For Each family In reference.GetProperty("families").EnumerateObject()
                    Dim pairs = family.Value.EnumerateArray().Select(Function(row, i) New ManovaContrast(i.ToString(CultureInfo.InvariantCulture),
                        row.GetProperty("weights").EnumerateArray().Select(Function(value) value.GetDouble()).ToArray())).ToArray()
                    Dim actual = fit.Compare(pairs, 0.05)
                    Dim holm = ManovaFit.Adjust(actual.Select(Function(pair) pair.P), ManovaAdjustment.Holm)
                    For i = 0 To pairs.Length - 1
                        Dim row = family.Value(i)
                        Near(row.GetProperty("T2").GetDouble(), actual(i).TSquared)
                        Near(row.GetProperty("c").GetDouble(), actual(i).Mean.VarianceMultiplier)
                        Near(row.GetProperty("F").GetDouble(), actual(i).F)
                        Near(row.GetProperty("p").GetDouble(), actual(i).P)
                        Near(row.GetProperty("Holm").GetDouble(), holm(i))
                        For j = 0 To 1
                            Dim difference = actual(i).Mean.Estimate(j)
                            Near(row.GetProperty("difference")(j).GetDouble(), difference)
                            Near(row.GetProperty("hotelling")(0)(j).GetDouble(), difference - actual(i).HotellingHalfWidths(j))
                            Near(row.GetProperty("hotelling")(1)(j).GetDouble(), difference + actual(i).HotellingHalfWidths(j))
                            Near(row.GetProperty("bonferroni")(0)(j).GetDouble(), difference - actual(i).BonferroniHalfWidths(j))
                            Near(row.GetProperty("bonferroni")(1)(j).GetDouble(), difference + actual(i).BonferroniHalfWidths(j))
                        Next
                    Next
                Next
            End If
        End Using
    End Sub

    <TestMethod>
    Public Sub ManovaCanonicalNormalizationAndRankOneHeContour()
        Dim data = ReadData("two")
        Dim fit = ManovaFit.Fit(data.Y, data.A, 3, data.B, 2, ManovaDesign.Crossed)
        Dim main = fit.Effects(ManovaSumsOfSquares.TypeIII)(0)
        Dim display = fit.CanonicalDisplay(main)
        Assert.AreEqual(2, display.Coefficients.GetLength(1))
        Dim e = fit.ErrorSscp
        For axis = 0 To 1
            For other = 0 To 1
                Dim variance = 0.0
                For j = 0 To 1
                    For k = 0 To 1
                        variance += display.Coefficients(j, axis) * e(j, k) * display.Coefficients(k, other) / fit.ResidualDf
                    Next
                Next
                Near(If(axis = other, 1.0, 0.0), variance)
            Next
        Next
        Dim interaction = fit.Effects(ManovaSumsOfSquares.TypeIII)(2)
        Assert.AreEqual(2, interaction.Rank)
        Assert.AreEqual(1, fit.CanonicalDisplay(interaction).Coordinates.GetLength(1))
        Assert.AreEqual(2, ManovaFit.SscpContour(interaction.Hypothesis, 0, 1, interaction.Rank).GetLength(0))
        Assert.AreEqual(1, ManovaFit.SscpContour(New Double(1, 1) {}, 0, 1, 1).GetLength(0))
    End Sub

    Private Shared Sub CheckEffect(expected As JsonElement, effect As ManovaEffect)
        Assert.IsNull(effect.Qualification, effect.Key & ": " & effect.Qualification)
        Assert.AreEqual(expected.GetProperty("q").GetInt32(), effect.Rank)
        CheckMatrix(expected.GetProperty("H"), effect.Hypothesis)
        Assert.AreEqual(expected.GetProperty("roots").GetArrayLength(), effect.Roots.Length)
        For i = 0 To effect.Roots.Length - 1
            Near(expected.GetProperty("roots")(i).GetDouble(), effect.Roots(i))
        Next
        For i = 0 To 3
            Dim actual = effect.Criteria(i)
            Near(expected.GetProperty("statistic")(i).GetDouble(), actual.Statistic)
            Near(expected.GetProperty("df1")(i).GetDouble(), actual.Df1)
            Near(expected.GetProperty("df2")(i).GetDouble(), actual.Df2)
            Near(expected.GetProperty("F")(i).GetDouble(), actual.F)
            Near(expected.GetProperty("p")(i).GetDouble(), actual.P)
        Next
    End Sub

    Private Shared Sub CheckMatrix(expected As JsonElement, matrix As Double(,))
        For j = 0 To matrix.GetUpperBound(0)
            For k = 0 To matrix.GetUpperBound(1)
                Near(expected(j)(k).GetDouble(), matrix(j, k))
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub ManovaUnbalancedTypeIAndRecoding()
        Dim data = ReadData("unbalanced")
        Dim fit = ManovaFit.Fit(data.Y, data.A, 3, data.B, 2, ManovaDesign.Crossed)
        Dim sequential = fit.Effects(ManovaSumsOfSquares.TypeI)
        Near(0.36695299932885983, sequential(0).Criteria(0).Statistic)
        Near(0.39716025549863337, sequential(1).Criteria(0).Statistic)
        Near(0.66898438623650813, sequential(2).Criteria(0).Statistic)
        Using reference = JsonDocument.Parse(File.ReadAllText(Path.Combine(Folder, "expected.json")))
            Dim two = reference.RootElement.GetProperty("unbalanced")
            Dim hypotheses = fit.Effects(ManovaSumsOfSquares.TypeII)
            For i = 0 To 2
                CheckEffect(two.GetProperty("typeII").GetProperty(hypotheses(i).Key), hypotheses(i))
                CheckEffect(two.GetProperty("typeI").GetProperty(sequential(i).Key), sequential(i))
            Next
        End Using
        Dim recoded = ReadData("unbalanced", True)
        Dim third = fit.Effects(ManovaSumsOfSquares.TypeIII)
        Dim another = ManovaFit.Fit(recoded.Y, recoded.A, 3, recoded.B, 2, ManovaDesign.Crossed).Effects(ManovaSumsOfSquares.TypeIII)
        For i = 0 To 2
            Near(third(i).Criteria(0).P, another(i).Criteria(0).P)
        Next
        Dim second = fit.Effects(ManovaSumsOfSquares.TypeII)
        Assert.AreNotEqual(sequential(0).Criteria(0).P, second(0).Criteria(0).P)
        Near(sequential(1).Criteria(0).P, second(1).Criteria(0).P)
    End Sub

    <TestMethod>
    Public Sub ManovaThreeCoordinatesFourHypothesisDegreesAndRepeatedRoots()
        Dim centres = New Double(,) {{1, 1, 1}, {1, -1, -1}, {-1, 1, -1}, {-1, -1, 1}, {0, 0, 0}}
        Dim y(39, 2) As Double, changed(39, 2) As Double, groups(39) As Integer
        For i = 0 To 39
            Dim group = i \ 8
            groups(i) = group
            For j = 0 To 2
                y(i, j) = centres(group, j) + If((i And (1 << j)) = 0, -1, 1)
            Next
            changed(i, 0) = (y(i, 0) + 10) * 1.0E125
            changed(i, 1) = (y(i, 1) + y(i, 2) / 2) * 1.0E-120
            changed(i, 2) = y(i, 2) - 2 * y(i, 0)
        Next
        Dim model = ManovaFit.Fit(y, groups, 5, Nothing, 0, ManovaDesign.OneWay)
        Dim effect = model.Effects(ManovaSumsOfSquares.TypeIII)(0)
        Dim rescaled = ManovaFit.Fit(changed, groups, 5, Nothing, 0, ManovaDesign.OneWay).
            Effects(ManovaSumsOfSquares.TypeIII)(0)
        Assert.AreEqual(4, effect.Rank)
        Assert.AreEqual(35, model.ResidualDf)
        Assert.AreEqual(3, effect.Roots.Length)
        For i = 0 To 2
            Near(0.8, effect.Roots(i))
            Near(effect.Roots(i), rescaled.Roots(i))
        Next
        For i = 0 To 3
            Near(effect.Criteria(i).P, rescaled.Criteria(i).P)
        Next
        Assert.IsTrue(effect.Criteria(3).IsBound)
    End Sub

    <TestMethod>
    Public Sub ManovaNullAndRankOneMatchScalarAndIndependentHotelling()
        Dim y(15, 2) As Double, first(7, 2) As Double, second(7, 2) As Double
        Dim groups(15) As Integer
        For i = 0 To y.GetUpperBound(0)
            groups(i) = i \ 8
            For j = 0 To 2
                y(i, j) = If((i And (1 << j)) = 0, -1, 1)
            Next
        Next
        Dim noEffect = ManovaFit.Fit(y, groups, 2, Nothing, 0, ManovaDesign.OneWay).Effects(ManovaSumsOfSquares.TypeIII)(0)
        For Each criterion In noEffect.Criteria
            Near(0, criterion.F)
            Near(1, criterion.P)
        Next
        For i = 0 To 7
            y(i + 8, 0) += 2
            For j = 0 To 2
                first(i, j) = y(i, j)
                second(i, j) = y(i + 8, j)
            Next
        Next
        Dim effect = ManovaFit.Fit(y, groups, 2, Nothing, 0, ManovaDesign.OneWay).Effects(ManovaSumsOfSquares.TypeIII)(0)
        Dim hotelling = HotellingMeanTest.Fit(first, HotellingMeanTestMode.Independent, second)
        Assert.AreEqual(1, effect.Rank)
        For Each criterion In effect.Criteria
            Near(effect.Criteria(0).F, criterion.F)
            Near(effect.Criteria(0).P, criterion.P)
        Next
        Near(hotelling.Primary.FStatistic, effect.Criteria(0).F)
    End Sub

    <TestMethod>
    Public Sub ManovaRankDeficiencyRetainsSscpAndMeans()
        Dim data = ReadData("one")
        For i = 0 To data.Y.GetUpperBound(0)
            data.Y(i, 1) = data.Y(i, 0) * 2
        Next
        Dim fit = ManovaFit.Fit(data.Y, data.A, 3, Nothing, 0, ManovaDesign.OneWay)
        Assert.AreEqual("singular-residual", fit.Effects(ManovaSumsOfSquares.TypeIII)(0).Qualification)
        Near(6, fit.ErrorSscp(0, 0))
        Near(2, fit.RawMean(1, 0))
    End Sub

    <TestMethod>
    Public Sub ManovaRepeatedInvarianceAndScalarReduction()
        Dim data = ReadData("repeated")
        Dim y2(data.Y.GetUpperBound(0), 1) As Double
        For i = 0 To data.Y.GetUpperBound(0)
            y2(i, 0) = data.Y(i, 0)
            y2(i, 1) = data.Y(i, 1)
        Next
        Dim first = ManovaFit.Fit(y2, data.A, 3, Nothing, 0, ManovaDesign.OneWay).Effects(ManovaSumsOfSquares.TypeIII, True)
        For i = 0 To y2.GetUpperBound(0)
            y2(i, 0) += 4 * i
            y2(i, 1) += 4 * i
        Next
        Dim second = ManovaFit.Fit(y2, data.A, 3, Nothing, 0, ManovaDesign.OneWay).Effects(ManovaSumsOfSquares.TypeIII, True)
        For j = 0 To 1
            For k = 0 To 3
                Near(first(j).Criteria(0).P, second(j).Criteria(k).P)
                Near(first(j).Criteria(0).F, first(j).Criteria(k).F)
            Next
        Next
        Assert.AreNotEqual(first(2).Criteria(0).P, second(2).Criteria(0).P)
    End Sub

    <TestMethod>
    Public Sub ExactFitAndNearbySmallVarianceRemainDistinct()
        Dim a = {0, 0, 0, 0, 1, 1, 1, 1}
        Dim y As Double(,) = {{0, -1}, {0, 1}, {0, -1}, {0, 1}, {1, -1}, {1, 1}, {1, -1}, {1, 1}}
        Dim fit = ManovaFit.Fit(y, a, 2, Nothing, 0, ManovaDesign.OneWay)
        Dim effect = fit.Effects(ManovaSumsOfSquares.TypeIII)(0)
        Assert.AreEqual(6, fit.ResidualDf)
        Assert.AreEqual(0.0, fit.ErrorSscp(0, 0))
        Assert.AreEqual(8.0, fit.ErrorSscp(1, 1))
        Assert.AreEqual(0.0, effect.Hypothesis(1, 1))
        Assert.AreEqual("singular-residual", effect.Qualification)
        Assert.AreEqual(0, effect.Criteria.Length)
        Assert.IsNull(fit.CanonicalDisplay(effect))
        Dim test = fit.Compare({New ManovaContrast("A1 - A2", {1.0, -1.0})}, 0.05)(0)
        Assert.IsTrue(Double.IsNaN(test.P))
        Assert.IsTrue(Double.IsNaN(test.BonferroniHalfWidths(0)))
        Assert.AreEqual(1.0, test.ComponentP(1))
        For i = 4 To 7
            y(i, 0) += If(i = 4 OrElse i = 7, -1.0E-12, 1.0E-12)
        Next
        Dim expected = (y(5, 0) - y(4, 0)) ^ 2
        fit = ManovaFit.Fit(y, a, 2, Nothing, 0, ManovaDesign.OneWay)
        Assert.AreEqual(4, fit.Effects(ManovaSumsOfSquares.TypeIII)(0).Criteria.Length)
        Assert.AreEqual(1.0, fit.ErrorSscp(0, 0) / expected, 1.0E-12)
        Dim p = fit.Effects(ManovaSumsOfSquares.TypeIII)(0).Criteria(0).P
        For i = 0 To 7
            Dim first = y(i, 0)
            y(i, 0) = y(i, 1) * 1.0E100
            y(i, 1) = first * 2 ^ (-450)
        Next
        fit = ManovaFit.Fit(y, a, 2, Nothing, 0, ManovaDesign.OneWay)
        Assert.AreEqual(Math.Log(p), Math.Log(fit.Effects(ManovaSumsOfSquares.TypeIII)(0).Criteria(0).P), 1.0E-10)
    End Sub

    <TestMethod>
    Public Sub AdditiveResidualSscpIncludesCellLackOfFit()
        Dim a = {0, 0, 0, 0, 1, 1, 1, 1}, b = {0, 0, 1, 1, 0, 0, 1, 1}
        Dim y As Double(,) = {{0, -1}, {0, 1}, {1, -1}, {1, 1}, {1, -1}, {1, 1}, {2, -1}, {2, 1}}
        Dim fit = ManovaFit.Fit(y, a, 2, b, 2, ManovaDesign.Additive)
        Assert.AreEqual(0.0, fit.ErrorSscp(0, 0))
        Assert.AreEqual("singular-residual", fit.Effects(ManovaSumsOfSquares.TypeII)(0).Qualification)
        y(6, 0) = 3
        y(7, 0) = 3
        fit = ManovaFit.Fit(y, a, 2, b, 2, ManovaDesign.Additive)
        Near(0.5, fit.ErrorSscp(0, 0))
        Near(0, fit.WithinCellSscp(0, 0))
        Near(0.5, Enumerable.Range(0, 8).Sum(Function(i) fit.Residual(i, 0) ^ 2))
        Assert.AreEqual(4, fit.Effects(ManovaSumsOfSquares.TypeII)(0).Criteria.Length)
        Dim pairs = fit.Compare({New ManovaContrast("interaction", {1.0, -1.0, -1.0, 1.0}),
                                New ManovaContrast("comparison", {1.0, 0.0, -1.0, 0.0})}, 0.05)
        Assert.AreEqual("zero-model-contrast", pairs(0).Qualification)
        Dim holm = ManovaFit.Adjust(pairs.Select(Function(pair) pair.P), ManovaAdjustment.Holm)
        Assert.IsTrue(Double.IsNaN(holm(0)))
        Near(Math.Min(1, 2 * pairs(1).P), holm(1))
    End Sub

    <TestMethod>
    Public Sub RepeatedShiftPreservesAllKeyedPairsAndCriteria()
        Dim data = ReadData("repeated")
        Using doc = JsonDocument.Parse(File.ReadAllText(Path.Combine(Folder, "expected.json")))
            Dim reference = doc.RootElement.GetProperty("repeated").GetProperty("report")
            For Each shift In {0.0, -57000000000000.0, 57000000000000.0, 128.0}
                Dim shifted = DirectCast(data.Y.Clone(), Double(,))
                For i = 0 To shifted.GetUpperBound(0)
                    For j = 0 To 2
                        shifted(i, j) += shift
                    Next
                Next
                Dim fit = ManovaFit.Fit(shifted, data.A, 3, Nothing, 0, ManovaDesign.OneWay)
                For Each term In fit.Effects(ManovaSumsOfSquares.TypeIII, True)
                    CheckEffect(reference.GetProperty("terms").GetProperty(term.Key), term)
                Next
                Dim raw As New List(Of Double), rows As New List(Of JsonElement)
                For Each group In {"grand", "A1", "A2", "A3"}
                    Dim weights = If(group = "grand", New Double() {1.0 / 3, 1.0 / 3, 1.0 / 3}, fit.CellWeights(Integer.Parse(group.Substring(1)) - 1))
                    For i = 0 To 1
                        For j = i + 1 To 2
                            Dim expected = reference.GetProperty("pairs").GetProperty($"{group}:T{i + 1}-T{j + 1}")
                            Dim mean = fit.EstimateOccasion(weights, i, j)
                            Dim reverse = fit.EstimateOccasion(weights, j, i)
                            Dim result = fit.OccasionDifference("Occasion", weights, i, j).Criteria(0)
                            Near(expected.GetProperty("difference").GetDouble(), mean.Estimate(0))
                            Near(-mean.Estimate(0), reverse.Estimate(0))
                            Near(expected.GetProperty("SE").GetDouble(), mean.StandardError(0))
                            Near(expected.GetProperty("F").GetDouble(), result.F)
                            Near((mean.Estimate(0) / mean.StandardError(0)) ^ 2, result.F)
                            Assert.AreEqual(1.0, result.Df1)
                            Assert.AreEqual(9.0, result.Df2)
                            Near(Math.Log(expected.GetProperty("p").GetDouble()), Math.Log(result.P))
                            Dim width = Distributions.T_Inv_2T(0.05 / 12, 9) * mean.StandardError(0)
                            Near(expected.GetProperty("interval")(0).GetDouble(), mean.Estimate(0) - width)
                            Near(expected.GetProperty("interval")(1).GetDouble(), mean.Estimate(0) + width)
                            raw.Add(result.P)
                            rows.Add(expected)
                        Next
                    Next
                Next
                Dim holm = ManovaFit.Adjust(raw, ManovaAdjustment.Holm)
                Assert.AreEqual(12, holm.Length)
                For i = 0 To holm.Length - 1
                    Near(Math.Log(rows(i).GetProperty("Holm").GetDouble()), Math.Log(holm(i)))
                    Assert.AreEqual(rows(i).GetProperty("reject").GetBoolean(), holm(i) < 0.05)
                Next
            Next
        End Using
    End Sub

    <TestMethod>
    Public Sub ReversingPlannedCoefficientsPreservesFamilyInference()
        Dim source = ReadData("unbalanced")
        Dim fit = ManovaFit.Fit(source.Y, source.A, 3, source.B, 2, ManovaDesign.Crossed)
        Dim original = {New ManovaContrast("change", {-1.0, 1.0, 1.0, -1.0, 0.0, 0.0}),
                        New ManovaContrast("A1 vs mean", {0.5, 0.5, -0.25, -0.25, -0.25, -0.25})}
        Dim reversed = original.Select(Function(item) New ManovaContrast(item.Label, item.Weights.Select(Function(weight) -weight).ToArray()))
        Dim forward = fit.Compare(original, 0.05)
        Dim backward = fit.Compare(reversed, 0.05)
        Dim first = ManovaFit.Adjust(forward.Select(Function(item) item.P), ManovaAdjustment.Holm)
        Dim second = ManovaFit.Adjust(backward.Select(Function(item) item.P), ManovaAdjustment.Holm)
        For i = 0 To original.Length - 1
            Dim a = forward(i), b = backward(i)
            Near(a.TSquared, b.TSquared)
            Near(a.F, b.F)
            Near(Math.Log(a.P), Math.Log(b.P))
            Near(Math.Log(first(i)), Math.Log(second(i)))
            For j = 0 To 1
                Dim d = a.Mean.Estimate(j), reverse = b.Mean.Estimate(j)
                Near(-d, reverse)
                Near(a.Mean.StandardError(j), b.Mean.StandardError(j))
                Near(-a.ComponentT(j), b.ComponentT(j))
                Near(a.ComponentP(j), b.ComponentP(j))
                Near(-(d - a.HotellingHalfWidths(j)), reverse + b.HotellingHalfWidths(j))
                Near(-(d + a.HotellingHalfWidths(j)), reverse - b.HotellingHalfWidths(j))
                Near(-(d - a.BonferroniHalfWidths(j)), reverse + b.BonferroniHalfWidths(j))
                Near(-(d + a.BonferroniHalfWidths(j)), reverse - b.BonferroniHalfWidths(j))
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub CrossedRepeatedWithIndependentBasisAndSubjectOffsets()
        Dim source = ReadData("two")
        Dim n = source.Y.GetLength(0)
        Dim y(n - 1, 2) As Double, rotated(n - 1, 1) As Double
        For i = 0 To n - 1
            y(i, 0) = 57000000000000.0 + 16 * i
            y(i, 1) = y(i, 0) + source.Y(i, 0)
            y(i, 2) = y(i, 1) + source.Y(i, 1)
            rotated(i, 0) = source.Y(i, 0) + source.Y(i, 1)
            rotated(i, 1) = source.Y(i, 0) - source.Y(i, 1)
        Next
        Dim repeated = ManovaFit.Fit(y, source.A, 3, source.B, 2, ManovaDesign.Crossed)
        Dim basis = ManovaFit.Fit(rotated, source.A, 3, source.B, 2, ManovaDesign.Crossed)
        Assert.AreEqual(basis.ResidualDf, repeated.ResidualDf)
        For Each ss In {ManovaSumsOfSquares.TypeI, ManovaSumsOfSquares.TypeII, ManovaSumsOfSquares.TypeIII}
            Dim transformed = repeated.Effects(ss, True).ToDictionary(Function(effect) effect.Key)
            For Each reference In basis.Effects(ss)
                Dim actual = transformed("Occasion:" & reference.Key)
                Assert.AreEqual(reference.Rank, actual.Rank)
                For j = 0 To 3
                    Near(reference.Criteria(j).F, actual.Criteria(j).F)
                    Near(Math.Log(reference.Criteria(j).P), Math.Log(actual.Criteria(j).P))
                Next
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub DiagnosticsMatchIndependentUnequalCellReferences()
        Dim data = ReadData("unbalanced")
        Dim fit = ManovaFit.Fit(data.Y, data.A, 3, data.B, 2, ManovaDesign.Crossed)
        Using doc = JsonDocument.Parse(File.ReadAllText(Path.Combine(Folder, "expected.json")))
            Dim reference = doc.RootElement.GetProperty("unbalanced").GetProperty("diagnostics")
            Dim expected = reference.GetProperty("box"), actual = fit.BoxM()
            Near(expected.GetProperty("M").GetDouble(), actual(0).Statistic)
            Near(expected.GetProperty("F").GetDouble(), actual(1).Statistic)
            Near(expected.GetProperty("df1").GetDouble(), actual(1).Df1)
            Near(expected.GetProperty("df2").GetDouble(), actual(1).Df2)
            Near(expected.GetProperty("p").GetDouble(), actual(1).P)
            For Each test In fit.BrownForsythe()
                Dim row = reference.GetProperty("brownForsythe")(test.Item)
                Near(row.GetProperty("F").GetDouble(), test.Statistic)
                Near(row.GetProperty("p").GetDouble(), test.P)
            Next
            For Each test In fit.HenzeZirkler()
                Dim row = reference.GetProperty("HZ")(test.Item)
                Near(row.GetProperty("statistic").GetDouble(), test.Statistic)
                Near(Math.Log(row.GetProperty("p").GetDouble()), Math.Log(test.P))
            Next
            For Each item In fit.WithinDistances(0.05)
                Dim row = reference.GetProperty("distances").GetProperty(item.Row.ToString(CultureInfo.InvariantCulture))
                Near(row.GetProperty("D2").GetDouble(), item.Squared)
                Near(row.GetProperty("cutoff").GetDouble(), item.Cutoff)
                Assert.AreEqual(row.GetProperty("flag").GetBoolean(), item.Squared > item.Cutoff)
            Next
        End Using
    End Sub

    <DataTestMethod>
    <DataRow("repeated-constant", 0)>
    <DataRow("repeated-constant-20", 20)>
    <DataRow("repeated-constant-39", 39)>
    <DataRow("repeated-middle", 0)>
    <DataRow("repeated-middle-shift", 0)>
    <DataRow("repeated-crossed", 0)>
    Public Sub DirectOccasionPairsMatchIndependentOracle(name As String, exponent As Integer)
        Using reference = JsonDocument.Parse(File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "ManovaRepeated", "repeated-oracle.json")))
            Dim sample = reference.RootElement.GetProperty("fixtures").GetProperty(name)
            Dim acquired = sample.GetProperty("acquired")
            Dim y(acquired.GetArrayLength() - 1, 2) As Double
            Dim crossed = name = "repeated-crossed"
            Dim a(y.GetUpperBound(0)) As Integer, b(y.GetUpperBound(0)) As Integer
            For i = 0 To y.GetUpperBound(0)
                a(i) = i \ If(crossed, 8, 4)
                b(i) = If(crossed, (i \ 4) Mod 2, 0)
                For j = 0 To 2
                    y(i, j) = acquired(i)(j).GetDouble()
                Next
            Next
            If exponent > 0 Then Assert.AreEqual(2.0 ^ -exponent, y(0, 2) - 2)
            For Each reverseRows In {False, True}
                Dim values = y
                If reverseRows Then
                    values = DirectCast(y.Clone(), Double(,))
                    For i = 0 To y.GetUpperBound(0)
                        For j = 0 To 2
                            values(i, j) = y(y.GetUpperBound(0) - i, j)
                        Next
                    Next
                End If
                Dim fit = ManovaFit.Fit(values, If(reverseRows,a.Reverse().ToArray(),a), If(crossed,3,2),
                    If(reverseRows,b.Reverse().ToArray(),b), 2, If(crossed,ManovaDesign.Crossed,ManovaDesign.OneWay))
                Dim count = If(crossed,6,2)
                Dim grid = {Enumerable.Repeat(1.0/count,count).ToArray()}.
                    Concat(Enumerable.Range(0,count).Select(Function(k) fit.CellWeights(k))).ToArray()
                Dim raw As New List(Of Double), expected As New List(Of JsonElement)
                For i = 0 To 1
                    For j = i + 1 To 2
                        Dim forward = fit.CompareOccasion(i,j,grid)
                        Dim backward = fit.CompareOccasion(j,i,grid)
                        For k = 0 To grid.Length - 1
                            Dim label = If(k=0,"grand",If(crossed,$"A{(k+1) \ 2} / B{(k-1) Mod 2+1}",$"A{k}"))
                            Dim row = sample.GetProperty("pairs").GetProperty($"{label}:T{i+1}-T{j+1}")
                            Dim m = forward(k).Mean, e = forward(k).Effect
                            Dim reverse = backward(k).Mean
                            Near(row.GetProperty("estimate").GetDouble(),m.Estimate(0))
                            Near(-m.Estimate(0),reverse.Estimate(0))
                            Near(m.Estimate(0),fit.EstimateOccasion(grid(k),i,j).Estimate(0))
                            Dim sse = row.GetProperty("SSE").GetDouble()
                            If sse = 0 Then
                                Assert.AreEqual(0.0,e.ErrorSscp(0,0))
                                Assert.AreEqual(0,e.Criteria.Length)
                                Assert.AreEqual("occasion-zero-variance",e.Qualification)
                                Assert.IsTrue(Double.IsNaN(m.StandardError(0)))
                                raw.Add(Double.NaN)
                            Else
                                Assert.IsTrue(e.ErrorSscp(0,0)>0)
                                Near(1.0,e.ErrorSscp(0,0)/sse)
                                Near(1.0,m.StandardError(0)/row.GetProperty("SE").GetDouble())
                                Near(m.StandardError(0),reverse.StandardError(0))
                                Dim test = e.Criteria(0)
                                Near(1.0,test.F/If(row.GetProperty("F").GetDouble()=0,1.0,row.GetProperty("F").GetDouble()) +
                                    If(row.GetProperty("F").GetDouble()=0,1.0,0.0))
                                Near(test.F,(m.Estimate(0)/m.StandardError(0))^2)
                                Assert.AreEqual(1.0,test.Df1)
                                Assert.AreEqual(CDbl(fit.ResidualDf),test.Df2)
                                Near(Math.Log(row.GetProperty("p").GetDouble()),Math.Log(test.P))
                                Near(test.P,fit.OccasionDifference("Occasion",grid(k),i,j).Criteria(0).P)
                                raw.Add(test.P)
                            End If
                            expected.Add(row)
                        Next
                    Next
                Next
                Dim adjusted = ManovaFit.Adjust(raw,ManovaAdjustment.Holm)
                Assert.AreEqual(If(crossed,21,9),adjusted.Length)
                For k = 0 To adjusted.Length - 1
                    If expected(k).GetProperty("Holm").ValueKind = JsonValueKind.Null Then
                        Assert.IsTrue(Double.IsNaN(adjusted(k)))
                    Else
                        Near(Math.Log(expected(k).GetProperty("Holm").GetDouble()),Math.Log(adjusted(k)))
                    End If
                Next
            Next
        End Using
    End Sub

    <TestMethod>
    Public Sub DirectOccasionScalarRetainsAdditiveLackOfFitAndOrder()
        Dim a = {0,0,0,0,1,1,1,1}, b = {0,0,1,1,0,0,1,1}
        Dim differences = {-1.0,-1.0,-1.0,-1.0,-1.0,-1.0,-3.0,-3.0}
        Dim y(7,2) As Double, reordered(7,1) As Double
        For i = 0 To 7
            y(i,0)=i
            y(i,1)=57000000000000.0+i
            y(i,2)=i-differences(i)
            reordered(i,0)=y(i,2)
            reordered(i,1)=y(i,0)
        Next
        Dim fit = ManovaFit.Fit(y,a,2,b,2,ManovaDesign.Additive)
        Dim swap = ManovaFit.Fit(reordered,a,2,b,2,ManovaDesign.Additive)
        Dim weights = {0.25,0.25,0.25,0.25}
        Dim effect = fit.OccasionDifference("Occasion",weights,0,2)
        Near(2.0,effect.ErrorSscp(0,0))
        Near(-1.5,fit.EstimateOccasion(weights,0,2).Estimate(0))
        Near(1.5,swap.EstimateOccasion(weights,0,1).Estimate(0))
        Near(effect.Criteria(0).F,swap.Effects(ManovaSumsOfSquares.TypeIII,True)(0).Criteria(0).F)
    End Sub
End Class
