Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG, BESHStatNG.Core
Imports BESHStatNG.Core.Multivariate

' Direct Core tests: keep the Framework originals for boundary/integration checks.

<TestClass>
Public Class DiscriminantAnalysisCoreTests
    ' Closed-form scores and posteriors below use 1e-12 absolute tolerance.
    Private Const HandTolerance As Double = 0.000000000001

    <DataTestMethod>
    <DataRow("ABC")>
    <DataRow("ACB")>
    <DataRow("BAC")>
    <DataRow("BCA")>
    <DataRow("CAB")>
    <DataRow("CBA")>
    Public Sub MulticlassLdaKeepsNearbyPosteriorsAcrossEncounterOrders(order As String)
        CheckMulticlassOrder(order, 0.0, custom:=False)
    End Sub

    <DataTestMethod>
    <DataRow("ABC")>
    <DataRow("ACB")>
    <DataRow("BAC")>
    <DataRow("BCA")>
    <DataRow("CAB")>
    <DataRow("CBA")>
    Public Sub MulticlassLdaKeepsNearbyPosteriorsWithDefaultRidge(order As String)
        CheckMulticlassOrder(order, 0.00000001, custom:=False)
    End Sub

    <TestMethod>
    Public Sub MulticlassLdaUsesFittedPriorsAfterSelectingReference()
        CheckMulticlassOrder("ABC", 0.0, custom:=True)
    End Sub

    <DataTestMethod>
    <DataRow("ABC", 0.0)>
    <DataRow("CAB", 0.0)>
    <DataRow("ABC", 1000000000.0)>
    <DataRow("CAB", 1000000000.0)>
    Public Sub MulticlassLdaKeepsTranslatedPosteriorsWithDistantOrthogonalPredictor(order As String, shift As Double)
        Dim data(14, 1) As Double
        Dim groups(14) As Object
        Dim offsets As Double(,) = {{-1.0, -1.0}, {-1.0, 1.0}, {1.0, -1.0}, {1.0, 1.0}, {0.0, 0.0}}
        For row As Integer = 0 To 14
            Dim key As Char = order(row \ 5)
            data(row, 0) = Da4Mean(key) + shift + offsets(row Mod 5, 0)
            data(row, 1) = offsets(row Mod 5, 1)
            groups(row) = key.ToString()
        Next
        Dim model As New DiscriminantAnalysis
        model.dataInputs(data, groups)
        model.settingsInputs(priorMode:=DiscriminantPriorMode.Equal, covarianceRegularization:=0.0)
        model.Fit()
        CollectionAssert.AreEqual(order.Select(Function(key) key.ToString()).ToArray(), model.GroupLabels)
        Assert.AreEqual(0.0, model.PooledRegularizationUsed.Value)
        For Each group In model.GroupStatistics
            AssertMatrixClose(New Double(,) {{1.0, 0.0}, {0.0, 1.0}}, group.CovarianceWorking, HandTolerance)
        Next

        ' The common Y term cancels exactly. At 1e18 even the distant A
        ' distance rounds together with both B/C distances.
        Dim heights As Double() = {1000000000.0, -1000000000.0, 1.0E18, -1.0E18}
        Dim external(12, 1) As Double
        Dim originalX(12) As Long
        Dim identities(12) As String
        originalX(0) = Da4Mean("A"c)
        external(0, 0) = originalX(0) + shift
        identities(0) = "Near A"
        For index As Integer = 0 To heights.Length - 1
            For offset As Integer = 0 To 2
                Dim row As Integer = 1 + index * 3 + offset
                originalX(row) = offset - 1
                external(row, 0) = originalX(row) + shift
                external(row, 1) = heights(index)
                identities(row) = $"External {row}"
            Next
        Next
        Dim predictions = model.PredictDetailed(external, identities)
        Dim maxError = CheckDa4Predictions(predictions, originalX, identities, order, 0.0, custom:=False)
        For row As Integer = 7 To 12
            Assert.AreEqual(predictions.SquaredDistances(row, 0), predictions.SquaredDistances(row, 1))
            Assert.AreEqual(predictions.SquaredDistances(row, 0), predictions.SquaredDistances(row, 2))
        Next
        Dim repeated = model.PredictDetailed(New Double(,) {{1.0 + shift, -1.0E18}}, New String() {"Repeat"})
        maxError = Math.Max(maxError, CheckDa4Predictions(repeated, New Long() {1}, New String() {"Repeat"},
                                                          order, 0.0, custom:=False))
        Console.WriteLine($"Combined order={order}; shift={shift:R}; maximum probability error={maxError:R}")
    End Sub

    Private Shared Sub CheckMulticlassOrder(order As String, ridge As Double, custom As Boolean)
        Dim data(8, 0) As Double
        Dim labels(8) As Object
        Dim identities(8) As String
        For block As Integer = 0 To 2
            Dim key As Char = order(block)
            For offset As Integer = 0 To 2
                Dim row As Integer = block * 3 + offset
                data(row, 0) = Da4Mean(key) + offset - 1
                labels(row) = key.ToString()
                identities(row) = key & (offset + 1).ToString()
            Next
        Next
        Dim model As New DiscriminantAnalysis
        model.dataInputs(data, labels, identities)
        If ridge = 0.0 Then
            model.settingsInputs(priorMode:=DiscriminantPriorMode.Equal, covarianceRegularization:=0.0)
        Else
            model.settingsInputs(priorMode:=DiscriminantPriorMode.Equal)
        End If
        If custom Then model.priorInputs(New Object() {"C", "B", "A"}, New Double() {1.0, 9.0, 1.0})
        model.Fit()
        CollectionAssert.AreEqual(order.Select(Function(key) key.ToString()).ToArray(), model.GroupLabels)
        Assert.AreEqual(ridge, model.PooledRegularizationUsed.Value)
        Dim pooled = model.wrapResults().Single(Function(table) GetTitleText(table) =
            "Pooled Covariance Matrix (Working Scale)").returnSelf()
        AssertClose(1.0 + ridge, CDbl(pooled(2, 1)), HandTolerance)
        For column As Integer = 0 To 2
            AssertClose(CDbl(Da4Mean(order(column))), model.GroupStatistics(column).MeanWorking(0), HandTolerance)
            AssertClose(1.0 + ridge, model.GroupStatistics(column).CovarianceWorking(0, 0), HandTolerance)
        Next

        Dim external(8, 0) As Double
        Dim externalLabels(8) As Object
        Dim externalIdentities(8) As String
        For row As Integer = 0 To 8
            external(row, 0) = data(8 - row, 0)
            externalLabels(row) = labels(8 - row)
            externalIdentities(row) = identities(8 - row)
        Next
        Dim training = model.TrainingClassification
        Dim prediction = model.PredictDetailed(external, externalIdentities, externalLabels)
        Dim observed = Array.IndexOf(identities, "C2")
        Dim observedExternal = Array.IndexOf(externalIdentities, "C2")
        Dim cColumn As Integer = order.IndexOf("C"c)
        Dim counts = training.Confusion.Counts
        Dim fixedConfusion = "ABC".Select(Function(actual)
                                             Return String.Join(",", "ABC".Select(Function(predicted)
                                                                                        Return counts(order.IndexOf(actual), order.IndexOf(predicted))
                                                                                    End Function))
                                         End Function)
        Console.WriteLine($"Order={order}; ridge={ridge:R}; custom={custom}; X=1 training P(C)={training.PosteriorProbabilities(observed, cColumn):R}, " &
                          $"winner={training.PredictedGroupLabels(observed)}; prediction P(C)={prediction.PosteriorProbabilities(observedExternal, cColumn):R}, " &
                          $"winner={prediction.PredictedGroupLabels(observedExternal)}; correct={training.CorrectClassification.Count(Function(value) value)}/9; " &
                          $"confusion A,B,C={String.Join("|", fixedConfusion)}; accuracy={training.Confusion.OverallAccuracy:R}")
        Dim trainingX = Enumerable.Range(0, 9).Select(Function(row) CLng(data(row, 0))).ToArray()
        Dim externalX = Enumerable.Range(0, 9).Select(Function(row) CLng(external(row, 0))).ToArray()
        Dim trainingError As Double = CheckDa4Predictions(training, trainingX, identities, order, ridge, custom)
        Dim externalError As Double = CheckDa4Predictions(prediction, externalX, externalIdentities, order, ridge, custom)
        Console.WriteLine($"Maximum DA4 probability error: {Math.Max(trainingError, externalError):R}")
        CollectionAssert.AreEqual(labels.Cast(Of String)().ToArray(), training.ActualGroupLabels)
        CollectionAssert.AreEqual(externalLabels.Cast(Of String)().ToArray(), prediction.ActualGroupLabels)

        Dim tieWinnerB As Boolean = order.IndexOf("B"c) < order.IndexOf("C"c)
        Dim expectedCounts(,) As Double = If(custom, New Double(,) {{3, 0, 0}, {0, 3, 0}, {0, 2, 1}},
            If(tieWinnerB, New Double(,) {{3, 0, 0}, {0, 3, 0}, {0, 1, 2}},
                           New Double(,) {{3, 0, 0}, {0, 2, 1}, {0, 0, 3}}))
        For Each result In {training, prediction}
            Assert.AreEqual(If(custom, 7, 8), result.CorrectClassification.Count(Function(value) value))
            AssertClose(If(custom, 7.0 / 9.0, 8.0 / 9.0), result.Confusion.OverallAccuracy, HandTolerance)
            For i As Integer = 0 To 2
                For j As Integer = 0 To 2
                    Assert.AreEqual(expectedCounts(i, j), result.Confusion.Counts(order.IndexOf("ABC"(i)), order.IndexOf("ABC"(j))))
                Next
            Next
        Next
    End Sub

    Private Shared Function Da4Mean(key As Char) As Long
        Select Case key
            Case "A"c
                Return 1000000000L
            Case "B"c
                Return -1L
            Case "C"c
                Return 1L
            Case Else
                Throw New ArgumentException("Expected one of the three DA4 fixture classes.")
        End Select
    End Function

    Private Shared Function CheckDa4Predictions(result As DiscriminantPredictionResult, originalX() As Long,
                                                identities() As String, order As String, ridge As Double, custom As Boolean) As Double
        CollectionAssert.AreEqual(identities, result.RowLabels)
        CollectionAssert.AreEqual(Enumerable.Range(1, identities.Length).ToArray(), result.RowIndices)
        Dim maximumError As Double = 0.0
        For row As Integer = 0 To originalX.Length - 1
            Dim x As Long = originalX(row)
            Dim exactDistances = order.Select(Function(key)
                                                  Dim diff As Long = x - Da4Mean(key)
                                                  Return diff * diff
                                              End Function).ToArray()
            ' Subtract the common distance while the difference is still an
            ' exact integer, then convert the small differences to probabilities.
            Dim nearest As Long = exactDistances.Min()
            Dim weights = exactDistances.Select(Function(distance, column)
                                                    Dim priorWeight As Double = If(custom AndAlso order(column) = "B"c, 9.0, 1.0)
                                                    Return priorWeight * Math.Exp(-CDbl(distance - nearest) / (2.0 * (1.0 + ridge)))
                                                End Function).ToArray()
            Dim expectedWinner = Array.IndexOf(weights, weights.Max())
            Dim normalizer As Double = weights.Sum()
            Dim posteriorSum As Double = 0.0
            Assert.AreEqual(order(expectedWinner).ToString(), result.PredictedGroupLabels(row), identities(row))
            For column As Integer = 0 To 2
                Dim expected As Double = weights(column) / normalizer
                Dim actual As Double = result.PosteriorProbabilities(row, column)
                maximumError = Math.Max(maximumError, Math.Abs(expected - actual))
                AssertClose(expected, actual, HandTolerance, msg:=identities(row) & "/" & order(column))
                posteriorSum += actual
            Next
            AssertClose(1.0, posteriorSum, HandTolerance)
            AssertClose(weights(expectedWinner) / normalizer, result.AssignedPosteriorProbability(row), HandTolerance)
        Next
        Return maximumError
    End Function

    <DataTestMethod>
    <DataRow(0.0)>
    <DataRow(100000000.0)>
    <DataRow(200000000.0)>
    <DataRow(1000000000.0)>
    Public Sub LdaExternalPredictionIgnoresIrrelevantDistantPredictor(y As Double)
        Dim data = IdentityLdaTrainingData()
        Dim groups As Object() = {"A", "A", "A", "A", "A", "B", "B", "B", "B", "B"}
        Dim model As New DiscriminantAnalysis
        model.dataInputs(data, groups)
        model.settingsInputs(priorMode:=DiscriminantPriorMode.Equal, covarianceRegularization:=0.0)
        model.Fit()

        CollectionAssert.AreEqual(New String() {"A", "B"}, model.GroupLabels)
        Assert.AreEqual(0.0, model.PooledRegularizationUsed.Value)
        Assert.AreEqual(10, model.TrainingClassification.RowIndices.Length)
        AssertVectorClose(New Double() {-1.0, 0.0}, model.GroupStatistics(0).MeanWorking, HandTolerance)
        AssertVectorClose(New Double() {1.0, 0.0}, model.GroupStatistics(1).MeanWorking, HandTolerance)
        For Each group In model.GroupStatistics
            AssertMatrixClose(New Double(,) {{1.0, 0.0}, {0.0, 1.0}}, group.CovarianceWorking, HandTolerance)
        Next
        Dim result = model.PredictDetailed(New Double(,) {{1.0, y}}, New String() {"External"})
        Dim pB As Double = 1.0 / (1.0 + Math.Exp(-2.0))
        Console.WriteLine($"Point (1,{y:R}); d2A={result.SquaredDistances(0, 0):R}, d2B={result.SquaredDistances(0, 1):R}; " &
                          $"P(A)={result.PosteriorProbabilities(0, 0):R}, P(B)={result.PosteriorProbabilities(0, 1):R}; " &
                          $"assigned={result.AssignedPosteriorProbability(0):R}, winner={result.PredictedGroupLabels(0)}")
        CollectionAssert.AreEqual(New String() {"External"}, result.RowLabels)
        CollectionAssert.AreEqual(New Integer() {1}, result.RowIndices)
        Assert.AreEqual("B", result.PredictedGroupLabels(0))
        AssertClose(1.0 - pB, result.PosteriorProbabilities(0, 0), HandTolerance)
        AssertClose(pB, result.PosteriorProbabilities(0, 1), HandTolerance)
        AssertClose(1.0, result.PosteriorProbabilities(0, 0) + result.PosteriorProbabilities(0, 1), HandTolerance)
        AssertClose(pB, result.AssignedPosteriorProbability(0), HandTolerance)
        AssertClose(y * y + 4.0, result.SquaredDistances(0, 0), HandTolerance)
        AssertClose(y * y, result.SquaredDistances(0, 1), HandTolerance)
        AssertClose(2.0, result.RawScores(0, 1) - result.RawScores(0, 0), HandTolerance)
        If y = 1000000000.0 Then Assert.AreEqual(result.SquaredDistances(0, 0), result.SquaredDistances(0, 1))
    End Sub

    Private Shared Function IdentityLdaTrainingData() As Double(,)
        Return New Double(,) {{-2.0, -1.0}, {-2.0, 1.0}, {0.0, -1.0}, {0.0, 1.0}, {-1.0, 0.0},
                              {0.0, -1.0}, {0.0, 1.0}, {2.0, -1.0}, {2.0, 1.0}, {1.0, 0.0}}
    End Function

    <DataTestMethod>
    <DataRow(False, False, 0.0, False, 0.0)>
    <DataRow(True, False, 0.0, False, 0.0)>
    <DataRow(True, True, 0.0, False, 0.0)>
    <DataRow(False, False, 0.25, False, 0.0)>
    <DataRow(True, False, 0.0, True, 0.0)>
    <DataRow(True, False, 0.0, False, 1000000000.0)>
    Public Sub LdaFarPredictionsPreservePriorsGeometryAndLocalOrder(reverse As Boolean, custom As Boolean,
                                                                   ridge As Double, shear As Boolean, shift As Double)
        Dim original = IdentityLdaTrainingData()
        Dim data(9, 1) As Double
        Dim groups(9) As Object
        For row As Integer = 0 To groups.GetUpperBound(0)
            Dim sourceRow As Integer = If(reverse, (row + 5) Mod 10, row)
            Dim x As Double = original(sourceRow, 0)
            data(row, 0) = x + shift
            data(row, 1) = original(sourceRow, 1) + If(shear, x, 0.0)
            groups(row) = If(sourceRow < 5, "A", "B")
        Next
        Dim model As New DiscriminantAnalysis
        model.dataInputs(data, groups)
        model.settingsInputs(priorMode:=DiscriminantPriorMode.Equal, covarianceRegularization:=ridge)
        If custom Then model.priorInputs(New Object() {"B", "A"}, New Double() {1.0, 3.0})
        model.Fit()
        Assert.AreEqual(ridge, model.PooledRegularizationUsed.Value)
        CollectionAssert.AreEqual(If(reverse, New String() {"B", "A"}, New String() {"A", "B"}), model.GroupLabels)
        Dim aColumn As Integer = Array.IndexOf(model.GroupLabels, "A")
        Dim bColumn As Integer = Array.IndexOf(model.GroupLabels, "B")
        AssertClose(If(custom, 0.75, 0.5), model.GroupStatistics(aColumn).PriorProbability, HandTolerance)
        AssertClose(If(custom, 0.25, 0.5), model.GroupStatistics(bColumn).PriorProbability, HandTolerance)
        Dim pooled = model.wrapResults().Single(Function(table) GetTitleText(table) =
            "Pooled Covariance Matrix (Working Scale)").returnSelf()
        AssertClose(1.0 + ridge, CDbl(pooled(2, 1)), HandTolerance)
        AssertClose(If(shear, 1.0, 0.0), CDbl(pooled(2, 2)), HandTolerance)
        AssertClose(If(shear, 1.0, 0.0), CDbl(pooled(3, 1)), HandTolerance)
        AssertClose(If(shear, 2.0, 1.0) + ridge, CDbl(pooled(3, 2)), HandTolerance)

        Dim originalX As Double() = {1.0, -1.0, 0.0}
        Dim external(2, 1) As Double
        For row As Integer = 0 To originalX.GetUpperBound(0)
            Dim x = originalX(row)
            external(row, 0) = x + shift
            external(row, 1) = If(row = 1, -1000000000.0, 1000000000.0) + If(shear, x, 0.0)
        Next
        Dim result = model.PredictDetailed(external)
        Dim maxError As Double = 0.0
        For row As Integer = 0 To originalX.GetUpperBound(0)
            ' Identity plus ridge yields 2x/(1+r). The Y+X shear at zero ridge
            ' leaves the discriminating direction (2,0) in the new coordinates.
            Dim logitB As Double = 2.0 * originalX(row) / (1.0 + ridge) - If(custom, Math.Log(3.0), 0.0)
            Dim probabilityB As Double = 1.0 / (1.0 + Math.Exp(-logitB))
            Dim winner = If(logitB = 0.0, model.GroupLabels(0), If(logitB > 0.0, "B", "A"))
            Dim assigned As Double = If(winner = "B", probabilityB, 1.0 - probabilityB)
            maxError = Math.Max(maxError, Math.Abs(probabilityB - result.PosteriorProbabilities(row, bColumn)))
            maxError = Math.Max(maxError, Math.Abs(1.0 - probabilityB - result.PosteriorProbabilities(row, aColumn)))
            maxError = Math.Max(maxError, Math.Abs(assigned - result.AssignedPosteriorProbability(row)))
            Assert.AreEqual(winner, result.PredictedGroupLabels(row))
            AssertClose(probabilityB, result.PosteriorProbabilities(row, bColumn), HandTolerance)
            AssertClose(1.0 - probabilityB, result.PosteriorProbabilities(row, aColumn), HandTolerance)
            AssertClose(1.0, result.PosteriorProbabilities(row, aColumn) + result.PosteriorProbabilities(row, bColumn), HandTolerance)
            AssertClose(assigned, result.AssignedPosteriorProbability(row), HandTolerance)
        Next
        Console.WriteLine($"Maximum DA3 geometry probability error: {maxError:R}")
    End Sub

    <TestMethod>
    Public Sub LdaRefitRebuildsCenteredDecisionState()
        Dim data = IdentityLdaTrainingData()
        Dim groups As Object() = {"A", "A", "A", "A", "A", "B", "B", "B", "B", "B"}
        Dim model As New DiscriminantAnalysis
        model.dataInputs(data, groups)
        model.settingsInputs(priorMode:=DiscriminantPriorMode.Equal, covarianceRegularization:=0.0)
        model.Fit()
        Assert.AreEqual("B", model.PredictDetailed(New Double(,) {{1.0, 1000000000.0}}).PredictedGroupLabels(0))

        For row As Integer = 0 To data.GetUpperBound(0)
            Dim reflectedX As Double = -data(row, 0)
            data(row, 0) = 1000000000.0 + reflectedX
            data(row, 1) += reflectedX
        Next
        model.dataInputs(data, groups)
        model.Fit()
        Dim result = model.PredictDetailed(New Double(,) {{1000000001.0, 1000000001.0}})
        Dim expected As Double = 1.0 / (1.0 + Math.Exp(-2.0))
        CollectionAssert.AreEqual(New String() {"A", "B"}, model.GroupLabels)
        Assert.AreEqual("A", result.PredictedGroupLabels(0))
        AssertClose(expected, result.PosteriorProbabilities(0, 0), HandTolerance)
        AssertClose(1.0 - expected, result.PosteriorProbabilities(0, 1), HandTolerance)
        AssertClose(expected, result.AssignedPosteriorProbability(0), HandTolerance)
    End Sub

    <DataTestMethod>
    <DataRow(0.0, False, 0.0)>
    <DataRow(100000000.0, False, 0.0)>
    <DataRow(1000000000.0, False, 0.0)>
    <DataRow(-1000000000.0, False, 0.0)>
    <DataRow(0.0, True, 0.0)>
    <DataRow(100000000.0, True, 0.0)>
    <DataRow(1000000000.0, True, 0.0)>
    <DataRow(-1000000000.0, True, 0.0)>
    <DataRow(0.0, False, 0.00000001)>
    <DataRow(1000000000.0, False, 0.00000001)>
    Public Sub LdaDecisionsAndNewPredictionPreserveTranslations(shift As Double, custom As Boolean, ridge As Double)
        Const tolerance As Double = 1.0E-10
        Dim original As Double() = {-2.0, 0.0, -1.0, 1.0, 0.0, 2.0}
        Dim groups As Object() = {"A", "B", "A", "B", "A", "B"}
        Dim data(5, 0), newData(5, 0) As Double
        Dim rowLabels = Enumerable.Range(1, 6).Select(Function(i) $"Synthetic prediction {i}").ToArray()
        For i As Integer = 0 To original.Length - 1
            data(i, 0) = original(i) + shift
            newData(i, 0) = original(i) + shift
        Next
        Dim model As New DiscriminantAnalysis
        model.dataInputs(data, groups)
        model.settingsInputs(priorMode:=DiscriminantPriorMode.Equal, covarianceRegularization:=ridge)
        If custom Then model.priorInputs(New Object() {"B", "A"}, New Double() {3.0, 1.0})
        model.Fit()
        Dim training = model.TrainingClassification
        Dim external = model.PredictDetailed(newData, rowLabels, groups)
        Console.WriteLine($"Shift {shift:R}, ridge {ridge:R}, custom {custom}, correct {training.Confusion.OverallAccuracy * 6:R}/6; " &
                          $"training {String.Join(",", training.PredictedGroupLabels)}, prediction {String.Join(",", external.PredictedGroupLabels)}, " &
                          $"P(A) at x=0: {training.PosteriorProbabilities(1, 0):R}, at x=1: {training.PosteriorProbabilities(3, 0):R}")

        Assert.AreEqual(ridge, model.PooledRegularizationUsed.Value)
        Dim variance As Double = 1.0 + ridge
        Dim priorA As Double = If(custom, 0.25, 0.5)
        Dim priorB As Double = 1.0 - priorA
        Dim labels = If(custom, New String() {"A", "B", "A", "B", "B", "B"},
                                New String() {"A", "A", "A", "B", "A", "B"})
        Dim expectedCounts(,) As Double = If(custom, New Double(,) {{2.0, 1.0}, {0.0, 3.0}},
                                                     New Double(,) {{3.0, 0.0}, {1.0, 2.0}})
        CollectionAssert.AreEqual(modelClasses, model.GroupLabels)
        CollectionAssert.AreEqual(rowLabels, external.RowLabels)
        Dim functions = model.wrapResults().Single(Function(table) GetTitleText(table) =
            "Linear Classification Functions (Original Input Scale)").returnSelf()
        For classIndex = 0 To 1
            Dim mean As Double = shift + If(classIndex = 0, -1.0, 1.0)
            Dim coefficient As Double = mean / variance
            AssertClose(coefficient, CDbl(functions(3, classIndex + 1)), tolerance, 1.0E-15)
            Dim intercept As Double = -0.5 * mean * coefficient + Math.Log(If(classIndex = 0, priorA, priorB))
            AssertClose(intercept, CDbl(functions(2, classIndex + 1)), tolerance, 1.0E-15)
        Next
        Dim maximumProbabilityError As Double = 0.0
        Dim maximumDistanceError As Double = 0.0
        For Each result In {training, external}
            CollectionAssert.AreEqual(labels, result.PredictedGroupLabels)
            AssertMatrixClose(expectedCounts, result.Confusion.Counts, tolerance)
            AssertClose(5.0 / 6.0, result.Confusion.OverallAccuracy, tolerance)
            For i As Integer = 0 To original.Length - 1
                Dim x = original(i)
                Dim posteriorA As Double = 1.0 / (1.0 + (priorB / priorA) * Math.Exp(2.0 * x / variance))
                Dim distanceA As Double = (x + 1.0) ^ 2 / variance
                Dim distanceB As Double = (x - 1.0) ^ 2 / variance
                Dim assigned As Double = If(labels(i) = "A", posteriorA, 1.0 - posteriorA)
                maximumDistanceError = Math.Max(maximumDistanceError, Math.Abs(distanceA - result.SquaredDistances(i, 0)))
                maximumDistanceError = Math.Max(maximumDistanceError, Math.Abs(distanceB - result.SquaredDistances(i, 1)))
                maximumProbabilityError = Math.Max(maximumProbabilityError, Math.Abs(posteriorA - result.PosteriorProbabilities(i, 0)))
                maximumProbabilityError = Math.Max(maximumProbabilityError, Math.Abs(1.0 - posteriorA - result.PosteriorProbabilities(i, 1)))
                maximumProbabilityError = Math.Max(maximumProbabilityError, Math.Abs(assigned - result.AssignedPosteriorProbability(i)))
                AssertClose(distanceA, result.SquaredDistances(i, 0), tolerance)
                AssertClose(distanceB, result.SquaredDistances(i, 1), tolerance)
                AssertClose(posteriorA, result.PosteriorProbabilities(i, 0), tolerance)
                AssertClose(1.0 - posteriorA, result.PosteriorProbabilities(i, 1), tolerance)
                AssertClose(assigned, result.AssignedPosteriorProbability(i), tolerance)
                If shift = 0.0 Then
                    AssertClose((-x - 0.5) / variance + Math.Log(priorA), result.RawScores(i, 0), tolerance)
                    AssertClose((x - 0.5) / variance + Math.Log(priorB), result.RawScores(i, 1), tolerance)
                End If
            Next
        Next
        Console.WriteLine($"Maximum errors: distances {maximumDistanceError:R}, probabilities {maximumProbabilityError:R}")
    End Sub

    <DataTestMethod>
    <DataRow(0.0)>
    <DataRow(0.25)>
    Public Sub CanonicalRootsUseMatchingWithinAndBetweenScatter(ridge As Double)
        Const tolerance As Double = 1.0E-8
        Dim data = ThreeClassControl()
        Dim groups As Object() = {"A", "A", "A", "B", "B", "B", "B", "C", "C", "C", "C", "C"}
        Dim model As New DiscriminantAnalysis
        model.dataInputs(data, groups)
        model.settingsInputs(covarianceRegularization:=ridge)
        model.Fit()
        Assert.AreEqual(ridge, model.PooledRegularizationUsed.Value)
        Dim withinX As Double = 20.0 + 9.0 * ridge
        Dim withinY As Double = 18.0 + 9.0 * ridge
        Dim roots As Double() = {180.0 / withinY, 36.0 / withinX}
        Console.WriteLine($"Effective ridge {ridge:R}; observed roots {String.Join(", ", model.CanonicalEigenvalues.Select(Function(value) value.ToString("R")))}; " &
                          $"expected {String.Join(", ", roots.Select(Function(value) value.ToString("R")))}")
        AssertVectorClose(roots, model.CanonicalEigenvalues, tolerance)
        CollectionAssert.AreEqual(groups.Cast(Of String)().ToArray(), model.TrainingClassification.PredictedGroupLabels)
        AssertClose(1.0, model.TrainingClassification.Confusion.OverallAccuracy, tolerance)
        Dim tables = model.wrapResults()
        Dim summary = tables.Single(Function(table) GetTitleText(table) = "Canonical Discriminant Functions Summary").returnSelf()
        Dim coefficients = tables.Single(Function(table) GetTitleText(table) = "Canonical Coefficients (Working Scale)").returnSelf()
        Dim centroids = tables.Single(Function(table) GetTitleText(table) = "Group Centroids in Canonical Space").returnSelf()
        ' det(E*) / det(E* + H), calculated without reference to the roots.
        AssertClose(withinX * withinY / ((withinX + 36.0) * (withinY + 180.0)), CDbl(summary(2, 4)), tolerance)
        AssertClose(withinX / (withinX + 36.0), CDbl(summary(3, 4)), tolerance)
        Dim means(,) As Double = {{-4.0, 0.0}, {0.0, 5.0}, {0.0, -4.0}}
        For axis = 0 To 1
            AssertClose(roots(axis), CDbl(summary(axis + 2, 1)), tolerance)
            AssertClose(Math.Sqrt(roots(axis) / (1.0 + roots(axis))), CDbl(summary(axis + 2, 2)), tolerance)
            AssertClose(roots(axis) / roots.Sum(), CDbl(summary(axis + 2, 3)), tolerance)
            Dim predictor = 1 - axis
            Dim coefficient = CDbl(coefficients(predictor + 2, axis + 1))
            Dim expectedCoefficient = Math.Sign(coefficient) * Math.Sqrt(9.0 / If(predictor = 0, withinX, withinY))
            Assert.AreNotEqual(0, Math.Sign(coefficient))
            AssertClose(expectedCoefficient, coefficient, tolerance)
            AssertClose(0.0, CDbl(coefficients(1 - predictor + 2, axis + 1)), tolerance)
            For row = 0 To data.GetUpperBound(0)
                AssertClose(data(row, predictor) * expectedCoefficient, model.CanonicalScores(row, axis), tolerance)
            Next
            For group = 0 To means.GetUpperBound(0)
                AssertClose(means(group, predictor) * expectedCoefficient, CDbl(centroids(group + 2, axis + 1)), tolerance)
            Next
        Next
    End Sub

    Private Shared Function ThreeClassControl() As Double(,)
        Return New Double(,) {{-5.0, -1.0}, {-4.0, 2.0}, {-3.0, -1.0}, {-2.0, 4.0}, {-2.0, 6.0}, {2.0, 4.0}, {2.0, 6.0},
                              {-1.0, -4.0}, {1.0, -4.0}, {0.0, -6.0}, {0.0, -2.0}, {0.0, -4.0}}
    End Function

    <DataTestMethod>
    <DataRow(False, 0.0)>
    <DataRow(True, 0.0)>
    <DataRow(False, 1000000000.0)>
    <DataRow(True, 1000000000.0)>
    Public Sub LeaveOneOutReportsAllScoreColumnsInParentClassOrder(proportional As Boolean, shift As Double)
        Dim model As New DiscriminantAnalysis
        Dim data(,) As Double = {{-2.0}, {0.0}, {-1.0}, {1.0}, {0.0}, {2.0}}
        For row As Integer = 0 To data.GetUpperBound(0)
            data(row, 0) += shift
        Next
        model.dataInputs(data, New Object() {"A", "B", "A", "B", "A", "B"})
        model.settingsInputs(priorMode:=If(proportional, DiscriminantPriorMode.ProportionalToGroupSizes,
                                                 DiscriminantPriorMode.Equal), covarianceRegularization:=0.0)
        model.validationInputs(DiscriminantValidationMode.LeaveOneOut)
        model.Fit()

        CollectionAssert.AreEqual(New String() {"A", "B"}, model.GroupLabels)
        Dim result = model.ValidationClassification
        CollectionAssert.AreEqual(New Integer() {1, 2, 3, 4, 5, 6}, result.RowIndices)
        CollectionAssert.AreEqual(New Integer() {1, 2, 3, 4, 5, 6}, result.FoldAssignments)
        Assert.AreEqual("A", result.PredictedGroupLabels(0))

        ' Omit row 1. Training order is B then A. The within-group variance is 5/6.
        Dim priorA As Double = If(proportional, 2.0 / 5.0, 0.5)
        Dim priorB As Double = 1.0 - priorA
        Dim scoreA As Double = 1.05 + Math.Log(priorA)
        Dim scoreB As Double = -3.0 + Math.Log(priorB)
        Dim posteriorA As Double = 1.0 / (1.0 + Math.Exp(scoreB - scoreA))
        AssertClose(2.7, result.SquaredDistances(0, 0), HandTolerance)
        AssertClose(10.8, result.SquaredDistances(0, 1), HandTolerance)
        If shift = 0.0 Then
            AssertClose(scoreA, result.RawScores(0, 0), HandTolerance)
            AssertClose(scoreB, result.RawScores(0, 1), HandTolerance)
        End If
        AssertClose(posteriorA, result.PosteriorProbabilities(0, 0), HandTolerance)
        AssertClose(1.0 - posteriorA, result.PosteriorProbabilities(0, 1), HandTolerance)
        AssertClose(posteriorA, result.AssignedPosteriorProbability(0), HandTolerance)
        CheckConfusionAgainstCases(result, model.GroupLabels)
    End Sub

    <TestMethod>
    Public Sub LeaveOneOutPreservesSubmodelFirstClassAtAnExactTie()
        Dim model As New DiscriminantAnalysis
        Dim data(,) As Double = {{0.0}, {0.0}, {-2.0}, {1.0}, {0.0}, {2.0}}
        model.dataInputs(data, New Object() {"A", "B", "A", "B", "A", "B"})
        model.settingsInputs(priorMode:=DiscriminantPriorMode.Equal, covarianceRegularization:=0.0)
        model.validationInputs(DiscriminantValidationMode.LeaveOneOut, randomSeed:=0)
        model.Fit()

        Dim result = model.ValidationClassification
        CollectionAssert.AreEqual(modelClasses, model.GroupLabels)
        Assert.IsFalse(model.EffectiveValidationSeed.HasValue)
        AssertClose(0.5, result.PosteriorProbabilities(0, 0), HandTolerance)
        AssertClose(0.5, result.PosteriorProbabilities(0, 1), HandTolerance)
        Assert.AreEqual("B", result.PredictedGroupLabels(0))
        AssertClose(result.PosteriorProbabilities(0, 1), result.AssignedPosteriorProbability(0), HandTolerance)
    End Sub

    <DataTestMethod>
    <DataRow(False, False)>
    <DataRow(False, True)>
    <DataRow(True, False)>
    Public Sub HandCalculatedTrainingScoresPriorsAndConfusion(quadratic As Boolean, custom As Boolean)
        Dim data(,) As Double = {{-2.0}, {0.0}, {-1.0}, {If(quadratic, 2.0, 1.0)}, {0.0}, {If(quadratic, 4.0, 2.0)}}
        Dim model As New DiscriminantAnalysis
        model.dataInputs(data, New Object() {"A", "B", "A", "B", "A", "B"})
        model.settingsInputs(method:=If(quadratic, DiscriminantAnalysisMethod.Quadratic, DiscriminantAnalysisMethod.Linear),
                             priorMode:=DiscriminantPriorMode.Equal, covarianceRegularization:=0.0)
        If custom Then model.priorInputs(New Object() {"B", "A"}, New Double() {3.0, 1.0})
        model.Fit()

        Dim priorA As Double = If(custom, 0.25, 0.5)
        Dim priorB As Double = 1.0 - priorA
        AssertClose(priorA, model.GroupStatistics(0).PriorProbability, HandTolerance)
        AssertClose(priorB, model.GroupStatistics(1).PriorProbability, HandTolerance)
        Assert.AreEqual(0.0, model.GroupStatistics(0).RegularizationUsed)
        Assert.AreEqual(0.0, model.GroupStatistics(1).RegularizationUsed)
        AssertClose(-1.0, model.GroupStatistics(0).MeanWorking(0), HandTolerance)
        AssertClose(If(quadratic, 2.0, 1.0), model.GroupStatistics(1).MeanWorking(0), HandTolerance)
        If quadratic Then
            Assert.IsFalse(model.PooledRegularizationUsed.HasValue)
            AssertClose(1.0, model.GroupStatistics(0).CovarianceWorking(0, 0), HandTolerance)
            AssertClose(4.0, model.GroupStatistics(1).CovarianceWorking(0, 0), HandTolerance)
            AssertClose(Math.Log(4.0), model.GroupStatistics(1).LogDeterminantWorking, HandTolerance)
        Else
            Assert.AreEqual(0.0, model.PooledRegularizationUsed.Value)
            Dim pooled = model.wrapResults().Single(Function(table) GetTitleText(table) = "Pooled Covariance Matrix (Working Scale)").returnSelf()
            AssertClose(1.0, CDbl(pooled(2, 1)), HandTolerance)
        End If

        Dim result = model.TrainingClassification
        Dim atZeroA As Double = If(quadratic, 2.0 / 3.0, priorA)
        For Each row As Integer In New Integer() {1, 4}
            AssertClose(1.0, result.SquaredDistances(row, 0), HandTolerance)
            AssertClose(1.0, result.SquaredDistances(row, 1), HandTolerance)
            AssertClose(-0.5 + Math.Log(priorA), result.RawScores(row, 0), HandTolerance)
            AssertClose(-0.5 + Math.Log(priorB) - If(quadratic, Math.Log(2.0), 0.0), result.RawScores(row, 1), HandTolerance)
            AssertClose(atZeroA, result.PosteriorProbabilities(row, 0), HandTolerance)
            AssertClose(1.0 - atZeroA, result.PosteriorProbabilities(row, 1), HandTolerance)
            Assert.AreEqual(If(custom, "B", "A"), result.PredictedGroupLabels(row))
            AssertClose(Math.Max(atZeroA, 1.0 - atZeroA), result.AssignedPosteriorProbability(row), HandTolerance)
        Next

        Dim expected(,) As Double = If(custom, New Double(,) {{2.0, 1.0}, {0.0, 3.0}}, New Double(,) {{3.0, 0.0}, {1.0, 2.0}})
        AssertMatrixClose(expected, result.Confusion.Counts, HandTolerance)
        AssertClose(5.0 / 6.0, result.Confusion.OverallAccuracy, HandTolerance)
        AssertClose(1.0 / 6.0, 1.0 - result.Confusion.OverallAccuracy, HandTolerance)
        CheckConfusionAgainstCases(result, model.GroupLabels)
    End Sub

    <TestMethod>
    Public Sub RepresentableTinyPriorUsesItsActualLogWeight()
        Dim model As New DiscriminantAnalysis
        Dim data(,) As Double = {{-2.0}, {0.0}, {-1.0}, {1.0}, {0.0}, {2.0}}
        model.dataInputs(data, New Object() {"A", "B", "A", "B", "A", "B"})
        model.settingsInputs(covarianceRegularization:=0.0)
        model.priorInputs(New Object() {"B", "A"}, New Double() {1.0, 1.0E-310})
        model.Fit()
        Assert.AreEqual(1.0E-310, model.GroupStatistics(0).PriorProbability)
        AssertClose(-0.5 + Math.Log(1.0E-310), model.TrainingClassification.RawScores(1, 0), HandTolerance)
        AssertClose(1.0, model.TrainingClassification.PosteriorProbabilities(1, 0) / 1.0E-310, HandTolerance)
    End Sub

    <DataTestMethod>
    <DataRow(False, 0.0)>
    <DataRow(True, 0.0)>
    <DataRow(False, 1000000000.0)>
    <DataRow(True, 1000000000.0)>
    Public Sub RandomizedSplitsPreserveClassColumnsMembershipAndReplay(holdout As Boolean, shift As Double)
        Dim x As Double() = {-20.0, 0.0, -3.0, 2.0, -2.0, 3.0, -1.0, 4.0}
        For row As Integer = 0 To x.Length - 1
            x(row) += shift
        Next
        Dim classes As String() = {"A", "B", "A", "B", "A", "B", "A", "B"}
        Dim fixedModel = BuildSplitModel(x, classes, holdout, 7, customPriors:=holdout)
        Dim result = fixedModel.ValidationClassification
        Assert.AreEqual(7, fixedModel.EffectiveValidationSeed.Value)
        AssertClose(0.125, fixedModel.ValidationMaximumRegularizationUsed.Value, HandTolerance)
        Dim folds As Integer() = {1, 2, 2, 1, 1, 2, 2, 1}
        Dim expectedRows = If(holdout, New Integer() {1, 8}, Enumerable.Range(1, x.Length).ToArray())
        CollectionAssert.AreEqual(expectedRows, result.RowIndices)
        CollectionAssert.AreEqual(If(holdout, New Integer() {1, 1}, folds), result.FoldAssignments)

        ' Fixed seed 7 shuffles A rows (1,7,5,3) and B rows (8,6,4,2).
        ' The first training row is B in both the holdout and fold 1. The reference
        ' uses the corresponding complement's min/range and pooled sample variance.
        ' Holdout carries reversed custom entries; K-fold derives priors from training counts.
        For i As Integer = 0 To expectedRows.Length - 1
            Dim row = expectedRows(i) - 1
            Dim train = If(holdout, New Integer() {1, 2, 3, 4, 5, 6},
                           Enumerable.Range(0, x.Length).Where(Function(j) folds(j) <> folds(row)).ToArray())
            Assert.IsFalse(train.Contains(row))
            Dim low As Double = train.Min(Function(j) x(j))
            Dim width As Double = train.Max(Function(j) x(j)) - low
            Dim means(1), priors(1), raw(1), distances(1) As Double
            Dim within As Double = 0.0
            For j As Integer = 0 To 1
                Dim expectedClass = If(j = 0, "A", "B")
                Dim members = train.Where(Function(t) classes(t) = expectedClass).Select(Function(t) (x(t) - low) / width).ToArray()
                Assert.IsTrue(members.Length >= 2)
                means(j) = members.Average()
                priors(j) = If(holdout, If(j = 0, 0.25, 0.75), members.Length / CDbl(train.Length))
                Dim mean = means(j)
                within += members.Sum(Function(v) (v - mean) ^ 2)
            Next
            Dim effectiveVariance = within / (train.Length - 2) + 0.125
            Dim held = (x(row) - low) / width
            For j As Integer = 0 To 1
                distances(j) = (held - means(j)) ^ 2 / effectiveVariance
                raw(j) = (held * means(j) - 0.5 * means(j) ^ 2) / effectiveVariance + Math.Log(priors(j))
                AssertClose(raw(j), result.RawScores(i, j), HandTolerance)
                AssertClose(distances(j), result.SquaredDistances(i, j), HandTolerance)
            Next
            Dim probA = 1.0 / (1.0 + Math.Exp(raw(1) - raw(0)))
            AssertClose(probA, result.PosteriorProbabilities(i, 0), HandTolerance)
            AssertClose(1.0 - probA, result.PosteriorProbabilities(i, 1), HandTolerance)
            Assert.AreEqual(classes(row), result.ActualGroupLabels(i))
            Assert.AreEqual("source " & (row + 1), result.RowLabels(i))
            Dim predictedColumn = Array.IndexOf(modelClasses, result.PredictedGroupLabels(i))
            AssertClose(result.PosteriorProbabilities(i, predictedColumn), result.AssignedPosteriorProbability(i), HandTolerance)
        Next
        CheckConfusionAgainstCases(result, modelClasses)

        Dim generated = BuildSplitModel(x, classes, holdout, Integer.MinValue)
        Assert.IsTrue(generated.EffectiveValidationSeed.HasValue)
        Assert.AreNotEqual(Integer.MinValue, generated.EffectiveValidationSeed.Value)
        Dim replay = BuildSplitModel(x, classes, holdout, generated.EffectiveValidationSeed.Value)
        CollectionAssert.AreEqual(generated.ValidationClassification.RowIndices, replay.ValidationClassification.RowIndices)
        CollectionAssert.AreEqual(generated.ValidationClassification.FoldAssignments, replay.ValidationClassification.FoldAssignments)
        AssertMatrixClose(generated.ValidationClassification.RawScores, replay.ValidationClassification.RawScores, 0.0)
    End Sub

    Private Shared ReadOnly modelClasses As String() = {"A", "B"}

    Private Shared Function BuildSplitModel(x As Double(), classes As String(), holdout As Boolean, seed As Integer,
                                           Optional stratified As Boolean = True, Optional fraction As Double = 0.25,
                                           Optional fit As Boolean = True, Optional customPriors As Boolean = False) As DiscriminantAnalysis
        Dim data(x.Length - 1, 0) As Double
        For row As Integer = 0 To x.Length - 1
            data(row, 0) = x(row)
        Next
        Dim model As New DiscriminantAnalysis With {.UseClassOrdinalsInDiagnostics = True}
        model.dataInputs(data, ToObjectArray(classes), Enumerable.Range(1, x.Length).Select(Function(n) "source " & n).ToArray())
        model.settingsInputs(standardization:=ClusterStandardizationMode.RangeZeroToOne, covarianceRegularization:=0.125)
        If customPriors Then model.priorInputs(New Object() {"B", "A"}, New Double() {3.0, 1.0})
        model.validationInputs(If(holdout, DiscriminantValidationMode.Holdout, DiscriminantValidationMode.KFold),
                               numberOfFolds:=2, holdoutFraction:=fraction, randomSeed:=seed, stratified:=stratified)
        If fit Then model.Fit()
        Return model
    End Function

    <TestMethod>
    Public Sub ExplicitZeroDrawReportsFailedFoldAndAbsentHoldoutClass()
        Dim x As Double() = {-20.0, 0.0, -3.0, 2.0, -2.0, 3.0, -1.0, 4.0}
        Dim classes As String() = {"A", "B", "A", "B", "A", "B", "A", "B"}
        Dim failed = BuildSplitModel(x, classes, False, 0, stratified:=False, fit:=False)
        Dim refusal = Assert.ThrowsException(Of DiscriminantTrainingSplitException)(Sub() failed.FitPortable(CancellationToken.None))
        Assert.AreEqual(DiscriminantValidationMode.KFold, refusal.ValidationMode)
        Assert.AreEqual(1, refusal.SplitOrdinal)
        Assert.AreEqual(2, refusal.ClassOrdinal)
        Assert.AreEqual(0, refusal.EffectiveSeed.Value)
        Assert.IsNull(failed.TrainingClassification)
        Assert.IsNull(failed.ValidationClassification)

        ' The same shuffle holds out just B's row 4 at 1/8; A's recall is undefined.
        Dim holdout = BuildSplitModel(x, classes, True, 0, stratified:=False, fraction:=0.125)
        Assert.AreEqual(0, holdout.EffectiveValidationSeed.Value)
        CollectionAssert.AreEqual(New Integer() {4}, holdout.ValidationClassification.RowIndices)
        Assert.IsTrue(Double.IsNaN(holdout.ValidationClassification.Confusion.RecallPct(0)))
        Assert.AreEqual(1.0, holdout.ValidationClassification.Confusion.RowTotals.Sum())
        Assert.AreEqual(8.0, holdout.TrainingClassification.Confusion.RowTotals.Sum())
        CheckConfusionAgainstCases(holdout.ValidationClassification, modelClasses)
        Dim settings = holdout.wrapResults()(0).returnSelf()
        Assert.AreEqual(0, CInt(settings(2, 12)))
    End Sub

    <DataTestMethod>
    <DataRow(False, 0, False)>
    <DataRow(False, 1, True)>
    <DataRow(False, 2, False)>
    <DataRow(True, 0, True)>
    <DataRow(True, 1, False)>
    <DataRow(True, 2, True)>
    Public Sub ThreeClassScaledModelsMatchIndependentScoresAndCanonicalAxes(quadratic As Boolean, scaling As Integer, permuted As Boolean)
        Const tolerance As Double = 1.0E-10
        Dim original = ThreeClassControl()
        Dim order = Enumerable.Range(0, original.GetLength(0))
        If permuted Then order = order.Skip(7).Concat(order.Take(7))
        Dim data(original.GetLength(0) - 1, 1) As Double
        Dim actual(data.GetLength(0) - 1) As Object
        Dim row As Integer = 0
        For Each fromRow As Integer In order
            data(row, 0) = original(fromRow, 0)
            data(row, 1) = original(fromRow, 1)
            actual(row) = If(fromRow < 3, "A", If(fromRow < 7, "B", "C"))
            row += 1
        Next
        Dim model As New DiscriminantAnalysis
        model.dataInputs(data, actual)
        model.settingsInputs(method:=If(quadratic, DiscriminantAnalysisMethod.Quadratic, DiscriminantAnalysisMethod.Linear),
                             standardization:=CType(scaling, ClusterStandardizationMode), covarianceRegularization:=0.0)
        model.Fit()
        CollectionAssert.AreEqual(If(permuted, New String() {"C", "A", "B"}, New String() {"A", "B", "C"}), model.GroupLabels)
        CollectionAssert.AreEqual(actual.Cast(Of String)().ToArray(), model.TrainingClassification.PredictedGroupLabels)
        AssertClose(1.0, model.TrainingClassification.Confusion.OverallAccuracy, tolerance)

        Dim locations As Double() = {0.0, 0.0}, scales As Double() = {1.0, 1.0}
        Select Case scaling
            Case 1
                locations = New Double() {-1.0, 0.0}
                scales = New Double() {Math.Sqrt(56.0 / 11.0), Math.Sqrt(18.0)}
            Case 2
                locations = New Double() {-5.0, -6.0}
                scales = New Double() {7.0, 12.0}
        End Select
        AssertVectorClose(locations, model.PreparedData.ColumnLocations, tolerance)
        AssertVectorClose(scales, model.PreparedData.ColumnScales, tolerance)
        Dim means(,) As Double = {{-4.0, 0.0}, {0.0, 5.0}, {0.0, -4.0}}
        Dim referenceClasses As String() = {"A", "B", "C"}
        Dim covariances(,) As Double = {{1.0, 3.0}, {16.0 / 3.0, 4.0 / 3.0}, {0.5, 2.0}}
        Dim priors As Double() = {0.25, 1.0 / 3.0, 5.0 / 12.0}
        Dim pooled As Double() = {20.0 / 9.0, 2.0}
        Dim newData(,) As Double = {{-1.0, 0.0}}
        Dim prediction = model.PredictDetailed(newData)
        Dim distances = If(quadratic, New Double() {9.0, 303.0 / 16.0, 10.0}, New Double() {81.0 / 20.0, 259.0 / 20.0, 169.0 / 20.0})
        Dim raw(2) As Double
        For i As Integer = 0 To model.GroupLabels.Length - 1
            Dim keyIndex = Array.IndexOf(referenceClasses, model.GroupLabels(i))
            Dim statistics = model.GroupStatistics(i)
            Assert.AreEqual(keyIndex + 3, statistics.Count)
            AssertClose(priors(keyIndex), statistics.PriorProbability, tolerance)
            Assert.AreEqual(0.0, statistics.RegularizationUsed)
            AssertClose(distances(keyIndex), prediction.SquaredDistances(0, i), tolerance)
            If quadratic Then
                Dim determinant As Double = covariances(keyIndex, 0) * covariances(keyIndex, 1) / (scales(0) * scales(1)) ^ 2
                raw(i) = -0.5 * (Math.Log(determinant) + distances(keyIndex)) + Math.Log(priors(keyIndex))
                AssertClose(Math.Log(determinant), statistics.LogDeterminantWorking, tolerance)
            Else
                raw(i) = Math.Log(priors(keyIndex))
                For j As Integer = 0 To 1
                    Dim a = means(keyIndex, j) - locations(j)
                    Dim x = newData(0, j) - locations(j)
                    raw(i) += (x * a - 0.5 * a * a) / pooled(j)
                Next
            End If
            For j As Integer = 0 To 1
                AssertClose(means(keyIndex, j), statistics.MeanOriginal(j), tolerance)
                AssertClose(covariances(keyIndex, j) / scales(j) ^ 2, statistics.CovarianceWorking(j, j), tolerance)
                AssertClose(0.0, statistics.CovarianceWorking(j, 1 - j), tolerance)
            Next
            AssertClose(raw(i), prediction.RawScores(0, i), tolerance)
        Next
        Dim total = raw.Sum(Function(value) Math.Exp(value - raw.Max()))
        For i As Integer = 0 To raw.Length - 1
            AssertClose(Math.Exp(raw(i) - raw.Max()) / total, prediction.PosteriorProbabilities(0, i), tolerance)
        Next
        Assert.AreEqual(If(quadratic, "C", "A"), prediction.PredictedGroupLabels(0))
        Dim assigned = Array.IndexOf(model.GroupLabels, prediction.PredictedGroupLabels(0))
        AssertClose(prediction.PosteriorProbabilities(0, assigned), prediction.AssignedPosteriorProbability(0), tolerance)
        Dim tables = model.wrapResults()
        If quadratic Then
            Assert.IsNull(model.CanonicalEigenvalues)
            Assert.IsNull(model.CanonicalScores)
            Assert.IsFalse(tables.Any(Function(table) GetTitleText(table).Contains("Canonical") OrElse GetTitleText(table).Contains("Linear Classification")))
            Return
        End If

        Dim functions = tables.Single(Function(table) GetTitleText(table) = "Linear Classification Functions (Original Input Scale)").returnSelf()
        For i As Integer = 0 To model.GroupLabels.Length - 1
            AssertClose(raw(i), CDbl(functions(2, i + 1)) + newData(0, 0) * CDbl(functions(3, i + 1)) + newData(0, 1) * CDbl(functions(4, i + 1)), tolerance)
        Next
        Dim roots As Double() = {10.0, 9.0 / 5.0}
        AssertVectorClose(roots, model.CanonicalEigenvalues, tolerance)
        Dim summary = tables.Single(Function(table) GetTitleText(table) = "Canonical Discriminant Functions Summary").returnSelf()
        Dim coefficients = tables.Single(Function(table) GetTitleText(table) = "Canonical Coefficients (Working Scale)").returnSelf()
        Dim centroids = tables.Single(Function(table) GetTitleText(table) = "Group Centroids in Canonical Space").returnSelf()
        For root As Integer = 0 To 1
            AssertClose(Math.Sqrt(roots(root) / (1.0 + roots(root))), CDbl(summary(root + 2, 2)), tolerance)
            AssertClose(roots(root) / roots.Sum(), CDbl(summary(root + 2, 3)), tolerance)
            Dim wilks = 1.0 / (1.0 + roots(root))
            If root = 0 Then wilks /= 1.0 + roots(1)
            AssertClose(wilks, CDbl(summary(root + 2, 4)), tolerance)
            Dim axis = 1 - root
            Dim sign = Math.Sign(CDbl(coefficients(axis + 2, root + 1)))
            Dim weight = sign / Math.Sqrt(pooled(axis))
            AssertClose(weight * scales(axis), CDbl(coefficients(axis + 2, root + 1)), tolerance)
            AssertClose(0.0, CDbl(coefficients(1 - axis + 2, root + 1)), tolerance)
            For i As Integer = 0 To data.GetLength(0) - 1
                AssertClose(weight * (data(i, axis) - locations(axis)), model.CanonicalScores(i, root), tolerance)
            Next
            For i As Integer = 0 To model.GroupLabels.Length - 1
                Dim keyIndex = Array.IndexOf(referenceClasses, model.GroupLabels(i))
                AssertClose(weight * (means(keyIndex, axis) - locations(axis)), CDbl(centroids(i + 2, root + 1)), tolerance)
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub TiedCanonicalRootsRepresentTheSameNormalizedSubspace()
        Dim data(15, 1) As Double, labels(15) As Object
        Dim centers(,) As Double = {{4.0, 0.0}, {0.0, 4.0}, {-4.0, 0.0}, {0.0, -4.0}}
        Dim offsets(,) As Double = {{-1.0, -1.0}, {-1.0, 1.0}, {1.0, -1.0}, {1.0, 1.0}}
        For Each permutation In New Integer()() {New Integer() {0, 1, 2, 3}, New Integer() {2, 1, 3, 0}}
            For i As Integer = 0 To labels.Length - 1
                Dim group = permutation(i \ 4)
                labels(i) = (group + 1).ToString()
                For column As Integer = 0 To 1
                    data(i, column) = centers(group, column) + offsets(i Mod 4, column)
                Next
            Next
            Dim model As New DiscriminantAnalysis
            model.dataInputs(data, labels)
            model.settingsInputs(priorMode:=DiscriminantPriorMode.Equal, covarianceRegularization:=0.0)
            model.Fit()
            ' Both H diagonals are 128 and both E diagonals are 16.
            AssertVectorClose(New Double() {8.0, 8.0}, model.CanonicalEigenvalues, HandTolerance)
            Dim coefficients = model.wrapResults().Single(Function(table) GetTitleText(table) = "Canonical Coefficients (Working Scale)").returnSelf()
            For i As Integer = 0 To 1
                For j As Integer = 0 To 1
                    Dim gram = CDbl(coefficients(i + 2, 1)) * CDbl(coefficients(j + 2, 1)) +
                               CDbl(coefficients(i + 2, 2)) * CDbl(coefficients(j + 2, 2))
                    AssertClose(If(i = j, 0.75, 0.0), gram, HandTolerance)
                Next
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub SingularWorkingCovarianceDisclosesRidgeAndNonfiniteFitClearsResults()
        Dim data(,) As Double = {{-2.0, -2.0}, {0.0, 0.0}, {-1.0, -1.0}, {1.0, 1.0}, {0.0, 0.0}, {2.0, 2.0}}
        Dim groups As Object() = {"A", "B", "A", "B", "A", "B"}
        Dim model As New DiscriminantAnalysis
        model.dataInputs(data, groups)
        model.settingsInputs(priorMode:=DiscriminantPriorMode.Equal, covarianceRegularization:=0.0)
        model.Fit()
        Dim applied = model.PooledRegularizationUsed.Value
        AssertClose(1.0E-11, applied, 1.0E-22)
        AssertClose(2.0 / (2.0 + applied), model.TrainingClassification.SquaredDistances(1, 0), HandTolerance)
        AssertClose(2.0 / (2.0 + applied), model.TrainingClassification.SquaredDistances(1, 1), HandTolerance)
        Assert.AreEqual(1, model.CanonicalEigenvalues.Length)

        Dim overflow(,) As Double = {{-1.0E200}, {1.0}, {0.0}, {2.0}, {1.0E200}, {3.0}}
        model.dataInputs(overflow, groups)
        Assert.ThrowsException(Of DiscriminantNumericalException)(Sub() model.Fit())
        Assert.IsNull(model.TrainingClassification)
        Assert.IsNull(model.CanonicalScores)
        Assert.ThrowsException(Of InvalidOperationException)(Sub() model.PredictDetailed(data))
        model.dataInputs(data, groups)
        model.Fit()
        Using canceled As New CancellationTokenSource
            canceled.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(Sub() model.WrapResultsPortable(canceled.Token))
            Assert.ThrowsException(Of OperationCanceledException)(Sub() model.FitPortable(canceled.Token))
        End Using
        Assert.IsNull(model.TrainingClassification)
        Assert.IsNull(model.ValidationClassification)
    End Sub

    Private Shared Sub CheckConfusionAgainstCases(result As DiscriminantPredictionResult, classes As String())
        Dim counts(classes.Length - 1, classes.Length - 1) As Double
        Dim correct As Integer = 0
        For row As Integer = 0 To result.ActualGroupLabels.Length - 1
            Dim actual = Array.IndexOf(classes, result.ActualGroupLabels(row))
            Dim predicted = Array.IndexOf(classes, result.PredictedGroupLabels(row))
            counts(actual, predicted) += 1
            Assert.AreEqual(actual = predicted, result.CorrectClassification(row))
            If actual = predicted Then correct += 1
        Next
        AssertMatrixClose(counts, result.Confusion.Counts, 0.0)
        AssertClose(correct / CDbl(result.ActualGroupLabels.Length), result.Confusion.OverallAccuracy, HandTolerance)
        For i As Integer = 0 To classes.Length - 1
            Dim marginalRow As Double = 0.0, marginalColumn As Double = 0.0
            For j As Integer = 0 To classes.Length - 1
                marginalRow += counts(i, j)
                marginalColumn += counts(j, i)
            Next
            Assert.AreEqual(marginalRow, result.Confusion.RowTotals(i))
            Assert.AreEqual(marginalColumn, result.Confusion.ColumnTotals(i))
            If marginalRow > 0.0 Then
                AssertClose(100.0 * counts(i, i) / marginalRow, result.Confusion.RecallPct(i), HandTolerance)
            Else
                Assert.IsTrue(Double.IsNaN(result.Confusion.RecallPct(i)))
            End If
            If marginalColumn > 0.0 Then
                AssertClose(100.0 * counts(i, i) / marginalColumn, result.Confusion.PrecisionPct(i), HandTolerance)
            Else
                Assert.IsTrue(Double.IsNaN(result.Confusion.PrecisionPct(i)))
            End If
        Next
    End Sub

    <DataTestMethod>
    <DataRow(False, "'Example text'")>
    <DataRow(True, "2")>
    Public Sub SingletonClassDiagnosticUsesOrdinalOnlyForOptedInGui(useOrdinal As Boolean, label As String)
        Dim predictorData(,) As Double = {{1.0}, {2.0}, {3.0}}
        Dim model As New DiscriminantAnalysis With {.UseClassOrdinalsInDiagnostics = useOrdinal}
        model.dataInputs(predictorData, New Object() {"First", "First", "Example text"})

        Dim errorMessage = Assert.ThrowsException(Of ArgumentException)(Sub() model.Fit()).Message
        Assert.AreEqual($"Group {label} must contain at least two complete observations.", errorMessage)
    End Sub


    Private Shared Function BuildEuropeanDietReferenceDataset() As (data As Double(,), rowLabels As String(), groupLabels As Object(), varNames As String())
        Dim data(,) As Double = New Double(,) {
            {10.1, 1.4, 0.5, 8.9, 0.2, 42.3, 0.6, 5.5, 1.7},
            {8.9, 14.0, 4.3, 19.9, 2.1, 28.0, 3.6, 1.3, 4.3},
            {13.5, 9.3, 4.1, 17.5, 4.5, 26.6, 5.7, 2.1, 4.0},
            {7.8, 6.0, 1.6, 8.3, 1.2, 56.7, 1.1, 3.7, 4.2},
            {9.7, 11.4, 2.8, 12.5, 2.0, 34.3, 5.0, 1.1, 4.0},
            {10.6, 10.8, 3.7, 25.0, 9.9, 21.9, 4.8, 0.7, 2.4},
            {8.4, 11.6, 3.7, 11.1, 5.4, 24.6, 6.5, 0.8, 3.6},
            {9.5, 4.9, 2.7, 33.7, 5.8, 26.3, 5.1, 1.0, 1.4},
            {18.0, 9.9, 3.3, 19.5, 5.7, 28.1, 4.8, 2.4, 6.5},
            {10.2, 3.0, 2.8, 17.6, 5.9, 41.7, 2.2, 7.8, 6.5},
            {5.3, 12.4, 2.9, 9.7, 0.3, 40.1, 4.0, 5.4, 4.2},
            {13.9, 10.0, 4.7, 25.8, 2.2, 24.0, 6.2, 1.6, 2.9},
            {9.0, 5.1, 2.9, 13.7, 3.4, 36.8, 2.1, 4.3, 6.7},
            {9.5, 13.6, 3.6, 23.4, 2.5, 22.4, 4.2, 1.8, 3.7},
            {9.4, 4.7, 2.7, 23.3, 9.7, 23.0, 4.6, 1.6, 2.7},
            {6.9, 10.2, 2.7, 19.3, 3.0, 36.1, 5.9, 2.0, 6.6},
            {6.2, 3.7, 1.1, 4.9, 14.2, 27.0, 5.9, 4.7, 7.9},
            {6.2, 6.3, 1.5, 11.1, 1.0, 49.6, 3.1, 5.3, 2.8},
            {7.1, 3.4, 3.1, 8.6, 7.0, 29.2, 5.7, 5.9, 7.2},
            {9.9, 7.8, 3.5, 24.7, 7.5, 19.5, 3.7, 1.4, 2.0},
            {13.1, 10.1, 3.1, 23.8, 2.3, 25.6, 2.8, 2.4, 4.9},
            {17.4, 5.7, 4.7, 20.6, 4.3, 24.3, 4.7, 3.4, 3.3},
            {9.3, 4.6, 2.1, 16.6, 3.0, 43.6, 6.4, 3.4, 2.9},
            {11.4, 12.5, 4.1, 18.8, 3.4, 18.6, 5.2, 1.5, 3.8},
            {4.4, 5.0, 1.2, 9.5, 0.6, 55.9, 3.0, 5.7, 3.2}
        }
        Dim rowLabels() As String = New String() {"A", "A", "A", "A", "A", "A", "A", "A", "A", "A", "B", "B", "B", "B", "B", "B", "B", "B", "B", "B", "C", "C", "C", "D", "D"}
        Dim groups() As String = New String() {"A", "A", "A", "A", "A", "A", "A", "A", "A", "A", "B", "B", "B", "B", "B", "B", "B", "B", "B", "B", "C", "C", "C", "D", "D"}
        Dim varNames() As String = New String() {"RedMeat", "WhiteMeat", "Eggs", "Milk", "Fish", "Cereals", "Starch", "Nuts", "Fr&Veg"}
        Return (data, rowLabels, ToObjectArray(groups), varNames)
    End Function

    Private Shared Function BuildValidationDataset() As (data As Double(,), rowLabels As String(), groupLabels As Object(), varNames As String())
        Dim data(,) As Double = New Double(,) {
            {-3.0, 0.0},
            {-2.5, 0.8},
            {-1.8, -0.5},
            {-0.7, 0.4},
            {-2.2, 1.1},
            {-1.1, -0.9},
            {3.0, 5.0},
            {3.4, 6.2},
            {4.1, 4.6},
            {5.0, 5.8},
            {4.5, 7.0},
            {2.8, 6.5},
            {-5.5, 6.2},
            {-4.8, 7.8},
            {-6.1, 8.5},
            {-5.2, 9.1},
            {-6.4, 7.1},
            {-4.6, 8.7}
        }
        Dim rowLabels() As String = New String() {
            "A1", "A2", "A3", "A4", "A5", "A6",
            "B1", "B2", "B3", "B4", "B5", "B6",
            "C1", "C2", "C3", "C4", "C5", "C6"
        }
        Dim groups() As String = New String() {
            "A", "A", "A", "A", "A", "A",
            "B", "B", "B", "B", "B", "B",
            "C", "C", "C", "C", "C", "C"
        }
        Dim varNames() As String = New String() {"X1", "X2"}
        Return (data, rowLabels, ToObjectArray(groups), varNames)
    End Function

    Private Shared Function BuildMissingDataset() As (data As Double(,), rowLabels As String(), groupLabels As Object(), varNames As String())
        Dim data(,) As Double = New Double(,) {
            {0.0, 0.1},
            {Double.NaN, 0.4},
            {0.3, -0.2},
            {4.8, 5.1},
            {5.2, 4.9},
            {5.4, 5.3}
        }
        Dim rowLabels() As String = New String() {"A1", "A2", "A3", "B1", "B2", "B3"}
        Dim groups() As String = New String() {"A", "A", "A", "B", "B", "B"}
        Dim varNames() As String = New String() {"X1", "X2"}
        Return (data, rowLabels, ToObjectArray(groups), varNames)
    End Function

    Private Shared Function ToObjectArray(values() As String) As Object()
        Dim out(values.Length - 1) As Object
        For i As Integer = 0 To values.Length - 1
            out(i) = values(i)
        Next
        Return out
    End Function

    Private Shared Function BuildAnalysis(loaded As (data As Double(,), rowLabels As String(), groupLabels As Object(), varNames As String()),
                                          Optional method As DiscriminantAnalysisMethod = DiscriminantAnalysisMethod.Linear,
                                          Optional standardization As ClusterStandardizationMode = ClusterStandardizationMode.None,
                                          Optional missingPolicy As ClusterMissingValuePolicy = ClusterMissingValuePolicy.ErrorOnMissing,
                                          Optional priorMode As DiscriminantPriorMode = DiscriminantPriorMode.ProportionalToGroupSizes,
                                          Optional covarianceRegularization As Double = 0.00000001) As DiscriminantAnalysis
        Dim da As New DiscriminantAnalysis()
        da.dataInputs(loaded.data, loaded.groupLabels, loaded.rowLabels, loaded.varNames)
        da.settingsInputs(method:=method,
                          standardization:=standardization,
                          missingPolicy:=missingPolicy,
                          priorMode:=priorMode,
                          covarianceRegularization:=covarianceRegularization)
        Return da
    End Function

    Private Shared Sub AssertClose(expected As Double, actual As Double, absTol As Double, Optional relTol As Double = 0.0, Optional msg As String = "")
        Dim diff As Double = Math.Abs(expected - actual)
        Dim ok As Boolean = diff <= absTol
        If Not ok AndAlso relTol > 0 Then
            Dim denom As Double = Math.Max(Math.Abs(expected), Math.Abs(actual))
            If denom > 0 Then ok = (diff / denom) <= relTol
        End If
        If Not ok Then
            Assert.Fail(String.Format("{0} Expected {1:R}, got {2:R}, diff={3:R}", msg, expected, actual, diff))
        End If
    End Sub

    Private Shared Sub AssertVectorClose(expected() As Double, actual() As Double, absTol As Double, Optional relTol As Double = 0.0, Optional msg As String = "")
        Assert.AreEqual(expected.Length, actual.Length, msg & " Length mismatch")
        For i As Integer = 0 To expected.Length - 1
            AssertClose(expected(i), actual(i), absTol, relTol, msg & " [i=" & i & "]")
        Next
    End Sub

    Private Shared Sub AssertMatrixClose(expected(,) As Double, actual(,) As Double, absTol As Double, Optional relTol As Double = 0.0, Optional msg As String = "")
        Assert.AreEqual(expected.GetLength(0), actual.GetLength(0), msg & " Row count mismatch")
        Assert.AreEqual(expected.GetLength(1), actual.GetLength(1), msg & " Column count mismatch")
        For i As Integer = 0 To expected.GetLength(0) - 1
            For j As Integer = 0 To expected.GetLength(1) - 1
                AssertClose(expected(i, j), actual(i, j), absTol, relTol, msg & " [i=" & i & ",j=" & j & "]")
            Next
        Next
    End Sub

    Private Shared Sub AssertFiniteMatrix(values(,) As Double, Optional msg As String = "")
        Assert.IsNotNull(values, msg & " Matrix should not be null.")
        For i As Integer = 0 To values.GetLength(0) - 1
            For j As Integer = 0 To values.GetLength(1) - 1
                If Double.IsNaN(values(i, j)) OrElse Double.IsInfinity(values(i, j)) Then
                    Assert.Fail(msg & " Non-finite value at [" & i & "," & j & "]: " & values(i, j).ToString())
                End If
            Next
        Next
    End Sub

    Private Shared Function GetTitleText(tbl As ResultTable) As String
        Dim m(,) As Object = tbl.returnSelf()
        If m Is Nothing Then Return String.Empty
        If m.GetLength(0) = 0 OrElse m.GetLength(1) = 0 Then Return String.Empty
        Return If(m(0, 0), String.Empty).ToString()
    End Function

    Private Shared Function CountLabels(labels() As String) As Dictionary(Of String, Integer)
        Dim out As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
        For Each lbl As String In labels
            If Not out.ContainsKey(lbl) Then out(lbl) = 0
            out(lbl) += 1
        Next
        Return out
    End Function

    <TestMethod>
    Public Sub LinearDiscriminant_EuropeanDiet_ReplicatesReferenceConfusionAndCanonicalRoots()
        Dim loaded = BuildEuropeanDietReferenceDataset()
        Dim da = BuildAnalysis(loaded,
                               method:=DiscriminantAnalysisMethod.Linear,
                               standardization:=ClusterStandardizationMode.None,
                               missingPolicy:=ClusterMissingValuePolicy.ErrorOnMissing,
                               priorMode:=DiscriminantPriorMode.ProportionalToGroupSizes,
                               covarianceRegularization:=0.00000001)

        da.Fit()

        CollectionAssert.AreEqual(New String() {"A", "B", "C", "D"}, da.GroupLabels)

        Assert.AreEqual(4, da.GroupStatistics.Count)
        Assert.AreEqual(10, da.GroupStatistics(0).Count)
        Assert.AreEqual(10, da.GroupStatistics(1).Count)
        Assert.AreEqual(3, da.GroupStatistics(2).Count)
        Assert.AreEqual(2, da.GroupStatistics(3).Count)
        AssertClose(0.4, da.GroupStatistics(0).PriorProbability, 0.000000000001)
        AssertClose(0.4, da.GroupStatistics(1).PriorProbability, 0.000000000001)
        AssertClose(0.12, da.GroupStatistics(2).PriorProbability, 0.000000000001)
        AssertClose(0.08, da.GroupStatistics(3).PriorProbability, 0.000000000001)

        Dim expectedConfusion(,) As Double = New Double(,) {
            {7.0, 3.0, 0.0, 0.0},
            {1.0, 8.0, 1.0, 0.0},
            {1.0, 0.0, 2.0, 0.0},
            {0.0, 2.0, 0.0, 0.0}
        }
        AssertMatrixClose(expectedConfusion, da.TrainingClassification.Confusion.Counts, 0.000000000001, 0.0, "Training confusion")
        AssertClose(0.68, da.TrainingClassification.Confusion.OverallAccuracy, 0.000000000001)
        AssertClose(68.0, da.TrainingClassification.Confusion.OverallAccuracyPct, 0.0000000001)

        Assert.AreEqual(0.00000001, da.PooledRegularizationUsed.Value)
        ' Independently solved H v = lambda * (E + (25 - 4) * 1E-8 * I) v.
        ' The previous n-1 between divisor yielded 0.660129298, 0.237576878, 0.086472121.
        Dim expectedEig() As Double = New Double() {0.754433483209, 0.271516431553, 0.098825281457}
        AssertVectorClose(expectedEig, da.CanonicalEigenvalues, 0.000001, 0.0, "Canonical eigenvalues")

        Dim expectedRecall() As Double = New Double() {70.0, 80.0, 66.666666667, 0.0}
        AssertVectorClose(expectedRecall, da.TrainingClassification.Confusion.RecallPct, 0.000001, 0.0, "Recall %")

        AssertFiniteMatrix(da.TrainingClassification.PosteriorProbabilities, "Posterior probabilities")
        AssertFiniteMatrix(da.TrainingClassification.SquaredDistances, "Squared distances")
        For i As Integer = 0 To da.TrainingClassification.PosteriorProbabilities.GetLength(0) - 1
            Dim s As Double = 0.0
            For j As Integer = 0 To da.TrainingClassification.PosteriorProbabilities.GetLength(1) - 1
                s += da.TrainingClassification.PosteriorProbabilities(i, j)
            Next
            AssertClose(1.0, s, 0.000000001, 0.0, "Posterior probabilities should sum to 1 for row " & (i + 1).ToString())
        Next
    End Sub

    <TestMethod>
    Public Sub LinearDiscriminant_WrapResults_ReturnsProjectStyleTables()
        Dim loaded = BuildEuropeanDietReferenceDataset()
        Dim da = BuildAnalysis(loaded,
                               method:=DiscriminantAnalysisMethod.Linear,
                               standardization:=ClusterStandardizationMode.None,
                               missingPolicy:=ClusterMissingValuePolicy.ErrorOnMissing,
                               priorMode:=DiscriminantPriorMode.ProportionalToGroupSizes,
                               covarianceRegularization:=0.00000001)

        da.Fit()

        Dim tables = da.wrapResults()
        Assert.AreEqual(10, tables.Count, "Expected settings, summaries, canonical tables, and training classification tables.")
        Assert.AreEqual("Discriminant Analysis Settings", GetTitleText(tables(0)))
        Assert.AreEqual("Group Summary", GetTitleText(tables(1)))
        Assert.AreEqual("Group Means (Original Scale)", GetTitleText(tables(2)))
        Assert.AreEqual("Pooled Covariance Matrix (Working Scale)", GetTitleText(tables(3)))
        Assert.AreEqual("Linear Classification Functions (Original Input Scale)", GetTitleText(tables(4)))
        Assert.AreEqual("Canonical Discriminant Functions Summary", GetTitleText(tables(5)))
        Assert.AreEqual("Canonical Coefficients (Working Scale)", GetTitleText(tables(6)))
        Assert.AreEqual("Group Centroids in Canonical Space", GetTitleText(tables(7)))
        Assert.AreEqual("Training Classification Matrix (Resubstitution)", GetTitleText(tables(8)))
        Assert.AreEqual("Training Casewise Classification", GetTitleText(tables(9)))
    End Sub

    <TestMethod>
    Public Sub DiscriminantAnalysis_ErrorOnMissing_ThrowsOnIncompleteRow()
        Dim loaded = BuildMissingDataset()
        Dim da = BuildAnalysis(loaded,
                               method:=DiscriminantAnalysisMethod.Linear,
                               missingPolicy:=ClusterMissingValuePolicy.ErrorOnMissing)

        Dim ex = Assert.ThrowsException(Of ArgumentException)(Sub() da.Fit())
        StringAssert.Contains(ex.Message, "row 2")
    End Sub

    <TestMethod>
    Public Sub DiscriminantAnalysis_ListwiseDeletion_RemovesIncompleteRowsAndTracksLabels()
        Dim loaded = BuildMissingDataset()
        Dim da = BuildAnalysis(loaded,
                               method:=DiscriminantAnalysisMethod.Linear,
                               missingPolicy:=ClusterMissingValuePolicy.ListwiseDeletion)

        da.Fit()

        CollectionAssert.AreEqual(New Integer() {2}, da.PreparedData.RemovedOriginalIndices)
        CollectionAssert.AreEqual(New String() {"A2"}, da.PreparedData.RemovedRowLabels)
        Assert.AreEqual(5, da.PreparedData.ActiveOriginalData.GetLength(0))
        CollectionAssert.AreEqual(New String() {"A1", "A3", "B1", "B2", "B3"}, da.PreparedData.ActiveRowLabels)
        AssertClose(1.0, da.TrainingClassification.Confusion.OverallAccuracy, 0.000000000001)
    End Sub

    <TestMethod>
    Public Sub DiscriminantAnalysis_UserSpecifiedPriors_AreNormalizedAndApplied()
        Dim loaded = BuildValidationDataset()
        Dim da = BuildAnalysis(loaded,
                               method:=DiscriminantAnalysisMethod.Linear,
                               priorMode:=DiscriminantPriorMode.UserSpecified)

        da.priorInputs(New Object() {"A", "B", "C"}, New Double() {2.0, 1.0, 1.0})
        da.Fit()

        Assert.AreEqual(3, da.GroupStatistics.Count)
        AssertClose(0.5, da.GroupStatistics(0).PriorProbability, 0.000000000001)
        AssertClose(0.25, da.GroupStatistics(1).PriorProbability, 0.000000000001)
        AssertClose(0.25, da.GroupStatistics(2).PriorProbability, 0.000000000001)
    End Sub

    <TestMethod>
    Public Sub QuadraticDiscriminant_PredictsGroupMeans_AndProducesQuadraticTables()
        Dim loaded = BuildValidationDataset()
        Dim da = BuildAnalysis(loaded,
                               method:=DiscriminantAnalysisMethod.Quadratic,
                               covarianceRegularization:=0.00000001)

        da.Fit()

        Assert.IsTrue(da.CanonicalEigenvalues Is Nothing, "QDA should not produce linear canonical roots in the current implementation.")
        Assert.AreEqual(3, da.GroupStatistics.Count)

        For Each gs As DiscriminantGroupStatistics In da.GroupStatistics
            Dim oneRow(0, gs.MeanOriginal.Length - 1) As Double
            For j As Integer = 0 To gs.MeanOriginal.Length - 1
                oneRow(0, j) = gs.MeanOriginal(j)
            Next
            Dim pred() As String = da.Predict(oneRow, New String() {"centroid"})
            Assert.AreEqual(gs.GroupLabel, pred(0), "Group mean should classify back to its own group.")
        Next

        Dim tables = da.wrapResults()
        Assert.AreEqual(8, tables.Count, "Expected settings, summaries, one covariance table per group, and training classification tables.")
        Assert.AreEqual("Discriminant Analysis Settings", GetTitleText(tables(0)))
        Assert.AreEqual("Group Summary", GetTitleText(tables(1)))
        Assert.AreEqual("Group Means (Original Scale)", GetTitleText(tables(2)))
        Assert.AreEqual("Within-Group Covariance Matrix [A] (Working Scale)", GetTitleText(tables(3)))
        Assert.AreEqual("Within-Group Covariance Matrix [B] (Working Scale)", GetTitleText(tables(4)))
        Assert.AreEqual("Within-Group Covariance Matrix [C] (Working Scale)", GetTitleText(tables(5)))
        Assert.AreEqual("Training Classification Matrix (Resubstitution)", GetTitleText(tables(6)))
        Assert.AreEqual("Training Casewise Classification", GetTitleText(tables(7)))
    End Sub

    <TestMethod>
    Public Sub Validation_KFold_WithFixedSeed_IsReproducible()
        Dim loaded = BuildValidationDataset()

        Dim da1 = BuildAnalysis(loaded, method:=DiscriminantAnalysisMethod.Linear)
        da1.validationInputs(mode:=DiscriminantValidationMode.KFold,
                             numberOfFolds:=3,
                             holdoutFraction:=0.3,
                             randomSeed:=12345,
                             stratified:=True)
        da1.Fit()

        Dim da2 = BuildAnalysis(loaded, method:=DiscriminantAnalysisMethod.Linear)
        da2.validationInputs(mode:=DiscriminantValidationMode.KFold,
                             numberOfFolds:=3,
                             holdoutFraction:=0.3,
                             randomSeed:=12345,
                             stratified:=True)
        da2.Fit()

        Assert.IsNotNull(da1.ValidationClassification)
        Assert.AreEqual(DiscriminantValidationMode.KFold, da1.ValidationClassification.ValidationMode)
        Assert.AreEqual(loaded.rowLabels.Length, da1.ValidationClassification.PredictedGroupLabels.Length)
        CollectionAssert.AreEqual(da1.ValidationClassification.FoldAssignments, da2.ValidationClassification.FoldAssignments)
        CollectionAssert.AreEqual(da1.ValidationClassification.PredictedGroupLabels, da2.ValidationClassification.PredictedGroupLabels)
        AssertClose(1.0, da1.ValidationClassification.Confusion.OverallAccuracy, 0.000000000001)
    End Sub

    <TestMethod>
    Public Sub Validation_LeaveOneOut_ProducesFullLengthCasewiseResults()
        Dim loaded = BuildValidationDataset()
        Dim da = BuildAnalysis(loaded, method:=DiscriminantAnalysisMethod.Linear)
        da.validationInputs(mode:=DiscriminantValidationMode.LeaveOneOut,
                            numberOfFolds:=5,
                            holdoutFraction:=0.3,
                            randomSeed:=2468,
                            stratified:=True)

        da.Fit()

        Assert.IsNotNull(da.ValidationClassification)
        Assert.AreEqual(DiscriminantValidationMode.LeaveOneOut, da.ValidationClassification.ValidationMode)
        Assert.AreEqual(loaded.rowLabels.Length, da.ValidationClassification.RowIndices.Length)
        Assert.AreEqual(loaded.rowLabels.Length, da.ValidationClassification.PredictedGroupLabels.Length)
        CollectionAssert.AreEqual(Enumerable.Range(1, loaded.rowLabels.Length).ToArray(), da.ValidationClassification.FoldAssignments)
        AssertClose(1.0, da.ValidationClassification.Confusion.OverallAccuracy, 0.000000000001)
    End Sub

    <TestMethod>
    Public Sub Validation_Holdout_WithFixedSeed_IsReproducible_AndStratified()
        Dim loaded = BuildValidationDataset()

        Dim da1 = BuildAnalysis(loaded, method:=DiscriminantAnalysisMethod.Linear)
        da1.validationInputs(mode:=DiscriminantValidationMode.Holdout,
                             numberOfFolds:=5,
                             holdoutFraction:=0.33,
                             randomSeed:=54321,
                             stratified:=True)
        da1.Fit()

        Dim da2 = BuildAnalysis(loaded, method:=DiscriminantAnalysisMethod.Linear)
        da2.validationInputs(mode:=DiscriminantValidationMode.Holdout,
                             numberOfFolds:=5,
                             holdoutFraction:=0.33,
                             randomSeed:=54321,
                             stratified:=True)
        da2.Fit()

        Assert.IsNotNull(da1.ValidationClassification)
        Assert.AreEqual(DiscriminantValidationMode.Holdout, da1.ValidationClassification.ValidationMode)
        Assert.AreEqual(6, da1.ValidationClassification.PredictedGroupLabels.Length, "Stratified holdout with 6 rows per group and fraction 0.33 should allocate 2 test rows per group.")
        CollectionAssert.AreEqual(da1.ValidationClassification.RowIndices, da2.ValidationClassification.RowIndices)
        CollectionAssert.AreEqual(da1.ValidationClassification.PredictedGroupLabels, da2.ValidationClassification.PredictedGroupLabels)
        CollectionAssert.AreEqual(Enumerable.Repeat(1, 6).ToArray(), da1.ValidationClassification.FoldAssignments)

        Dim counts = CountLabels(da1.ValidationClassification.ActualGroupLabels)
        Assert.AreEqual(2, counts("A"))
        Assert.AreEqual(2, counts("B"))
        Assert.AreEqual(2, counts("C"))
        AssertClose(1.0, da1.ValidationClassification.Confusion.OverallAccuracy, 0.000000000001)
    End Sub


    <TestMethod>
    <TestCategory("Multivariate-Core-Discriminant")>
    Public Sub PredictDetailed_BeforeFit_RejectsUnfittedModel()
        Dim da As New DiscriminantAnalysis()
        Dim newData(,) As Double = {{0.0, 1.0}}
        Assert.ThrowsException(Of InvalidOperationException)(Sub() da.PredictDetailed(newData))
    End Sub

    <TestMethod>
    <TestCategory("Multivariate-Core-Discriminant")>
    Public Sub QuadraticDiscriminant_PosteriorProbabilitiesAreNormalized()
        Dim da = BuildAnalysis(BuildValidationDataset(), method:=DiscriminantAnalysisMethod.Quadratic)
        da.Fit()
        Dim predictions As DiscriminantPredictionResult = da.TrainingClassification
        Assert.AreEqual(18, predictions.PosteriorProbabilities.GetLength(0))
        Assert.AreEqual(3, predictions.PosteriorProbabilities.GetLength(1))
        For i As Integer = 0 To predictions.PosteriorProbabilities.GetLength(0) - 1
            Dim total As Double = 0.0
            For j As Integer = 0 To predictions.PosteriorProbabilities.GetLength(1) - 1
                Dim value As Double = predictions.PosteriorProbabilities(i, j)
                Assert.IsFalse(Double.IsNaN(value) OrElse Double.IsInfinity(value))
                Assert.IsTrue(value >= 0.0 AndAlso value <= 1.0)
                total += value
            Next
            AssertClose(1.0, total, 0.0000000001, msg:="Quadratic posterior row " & i.ToString())
        Next
    End Sub

    <TestMethod>
    <TestCategory("Multivariate-Core-Discriminant")>
    Public Sub PredictDetailed_PreservesExternalRowLabelsAndAssignedProbabilities()
        Dim da = BuildAnalysis(BuildValidationDataset(), method:=DiscriminantAnalysisMethod.Linear)
        da.Fit()
        Dim newData(,) As Double = {{-3.0, 0.0}, {3.0, 5.0}, {-5.5, 6.2}}
        Dim rowLabels() As String = {"new-A", "new-B", "new-C"}
        Dim predictions = da.PredictDetailed(newData, rowLabels)
        CollectionAssert.AreEqual(rowLabels, predictions.RowLabels)
        CollectionAssert.AreEqual(New String() {"A", "B", "C"}, predictions.PredictedGroupLabels)
        For i As Integer = 0 To rowLabels.Length - 1
            Assert.IsTrue(predictions.AssignedPosteriorProbability(i) > 0.0)
            Assert.IsTrue(predictions.AssignedPosteriorProbability(i) <= 1.0)
        Next
    End Sub

End Class
