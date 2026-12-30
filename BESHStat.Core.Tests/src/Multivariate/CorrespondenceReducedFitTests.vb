Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Multivariate
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class CorrespondenceReducedFitTests
    Private Const NumericalTolerance As Double = 3.0E-12

    <DataTestMethod, DataRow(2499), DataRow(2500)>
    Public Sub SingleVariableIndicatorMatchesItsRepeatRootProjector(observations As Integer)
        Const categories As Integer = 200
        Dim input = IndicatorCategories(observations, categories)
        Dim progress As New List(Of Integer)
        Dim model As New CA
        model.DataMultiple(input, {"Variable"}, CancellationToken.None, 500000, 65536)
        Dim clock = Stopwatch.StartNew()
        model.CalculatePortable(CancellationToken.None, AddressOf progress.Add)
        Console.WriteLine($"Single-variable fit {observations}x{categories}: {clock.Elapsed.TotalMilliseconds:F3} ms; {progress.Count} progress checkpoints.")

        Assert.AreEqual(categories, model.FactorCount)
        Assert.AreEqual(categories - 1, model.ResolvedFactorCount)
        Assert.AreEqual(CDbl(categories - 1), model.Eigenvalues.Sum())
        Assert.IsTrue(model.Eigenvalues.Take(categories - 1).All(Function(x) x = 1.0R))
        Assert.AreEqual(0.0R, model.Eigenvalues(categories - 1))
        Assert.AreEqual(observations, model.DesignMatrix.GetLength(0))
        Assert.AreEqual(categories, model.DesignMatrix.GetLength(1))
        Assert.AreEqual(categories, model.BurtTable.GetLength(0))
        Assert.AreEqual(categories, model.BurtTable.GetLength(1))
        Assert.IsTrue(model.RowMass.All(Function(value) value = 1.0R / observations))
        CollectionAssert.AreEqual(Enumerable.Range(0, categories).Select(AddressOf CategoryName).ToArray(), model.ColumNames)
        CollectionAssert.AreEqual(Enumerable.Repeat("Variable", categories).ToArray(), model.BurtVarNames)

        For level = 0 To categories - 1
            Dim count = (observations + categories - 1 - level) \ categories
            Assert.AreEqual(count, model.BurtTable(level, level))
            Assert.AreEqual(count / CDbl(observations), model.ColMass(level))
            Assert.AreEqual((observations - count) / CDbl(count), model.ColDistance(level))
            Assert.AreEqual((1.0R - model.ColMass(level)) / (categories - 1), model.ColInertia(level), NumericalTolerance)
            For other = 0 To categories - 1
                If other <> level Then Assert.AreEqual(0, model.BurtTable(level, other))
            Next
        Next

        Dim weightedGram(categories - 1, categories - 1) As Double
        For axis = 0 To categories - 1
            Dim cols = model.ColFactors(axis), rows = model.RowFactors(axis)
            Dim colContribution = model.ColContribution(axis)
            Dim rowContribution = model.RowContribution(axis)
            Dim weightedMean As Double = 0.0R
            For level = 0 To categories - 1
                Dim mass = model.ColMass(level)
                weightedMean += mass * cols(level)
                Assert.AreEqual(mass * cols(level) ^ 2, colContribution(level), NumericalTolerance)
                For other = 0 To level
                    weightedGram(level, other) += Math.Sqrt(mass * model.ColMass(other)) * cols(level) * cols(other)
                Next
            Next
            Assert.AreEqual(0.0R, weightedMean, NumericalTolerance)
            Assert.AreEqual(If(axis < categories - 1, 1.0R, 0.0R), colContribution.Sum(), NumericalTolerance)
            Assert.AreEqual(If(axis < categories - 1, 1.0R, 0.0R), rowContribution.Sum(), NumericalTolerance)
            For row = 0 To observations - 1
                Dim level = row Mod categories
                Assert.AreEqual(cols(level), rows(row))
                Assert.AreEqual(model.ColDistance(level), model.RowDistance(row))
                Assert.AreEqual(1, model.DesignMatrix(row, level))
            Next
        Next

        ' In a repeated-root solution, the full weighted projector is identifiable.
        ' Individual principal axes can rotate within it without changing the model.
        For level = 0 To categories - 1
            For other = 0 To level
                Dim expected = If(level = other, 1.0R, 0.0R) - Math.Sqrt(model.ColMass(level) * model.ColMass(other))
                Assert.AreEqual(expected, weightedGram(level, other), NumericalTolerance)
            Next
        Next
        VerifyCompletedProgress(progress)
    End Sub

    <DataTestMethod, DataRow(1999), DataRow(2000)>
    Public Sub RepeatedCountProfilesPreserveWeightedResidualsAndAxisContributions(observations As Integer)
        Const columns As Integer = 250
        Const profiles As Integer = 6
        Dim expanded(observations - 1, columns - 1) As Integer
        Dim aggregated(profiles - 1, columns - 1) As Integer
        For row = 0 To observations - 1
            Dim profile = row Mod profiles
            For col = 0 To columns - 1
                Dim count = If((profile + col) Mod 13 = 0, 0, (profile + 1) * (col + 3) Mod 11 + 1)
                expanded(row, col) = count
                aggregated(profile, col) += count
            Next
        Next

        Dim reference As New CA
        reference.data(aggregated)
        reference.CalculatePortable(CancellationToken.None)
        Dim candidate As New CA
        candidate.data(expanded)
        Dim progress As New List(Of Integer)
        Dim clock = Stopwatch.StartNew()
        candidate.CalculatePortable(CancellationToken.None, AddressOf progress.Add)
        Console.WriteLine($"Repeated-profile fit {observations}x{columns}: {clock.Elapsed.TotalMilliseconds:F3} ms; {progress.Count} progress checkpoints.")

        Assert.AreEqual(columns - 1, candidate.FactorCount)
        Assert.AreEqual(profiles - 1, candidate.ResolvedFactorCount)
        Assert.AreEqual(reference.ResolvedFactorCount, candidate.ResolvedFactorCount)
        For axis = 0 To profiles - 2
            Assert.AreEqual(reference.Eigenvalues(axis), candidate.Eigenvalues(axis), NumericalTolerance)
            Assert.AreEqual(1.0R, candidate.RowContribution(axis).Sum(), NumericalTolerance)
            Assert.AreEqual(1.0R, candidate.ColContribution(axis).Sum(), NumericalTolerance)
        Next
        Assert.IsTrue(candidate.Eigenvalues.Skip(profiles - 1).All(Function(value) value = 0.0R))
        Assert.AreEqual(1.0R, candidate.RowMass.Sum(), NumericalTolerance)

        Dim rowMargins(profiles - 1) As Long, colMargins(columns - 1) As Long
        Dim grand As Long
        For row = 0 To profiles - 1
            For col = 0 To columns - 1
                rowMargins(row) += aggregated(row, col)
                colMargins(col) += aggregated(row, col)
                grand += aggregated(row, col)
            Next
        Next
        Dim rowCoordinates = Enumerable.Range(0, profiles - 1).Select(Function(axis) candidate.RowFactors(axis)).ToArray()
        Dim colCoordinates = Enumerable.Range(0, profiles - 1).Select(Function(axis) candidate.ColFactors(axis)).ToArray()
        For row = 0 To observations - 1
            Dim profile = row Mod profiles
            Dim multiplicity = (observations + profiles - 1 - profile) \ profiles
            Assert.AreEqual(rowMargins(profile) / CDbl(grand) / multiplicity, candidate.RowMass(row), NumericalTolerance)
            Assert.AreEqual(reference.RowDistance(profile), candidate.RowDistance(row), NumericalTolerance)
            For axis = 0 To profiles - 2
                Assert.AreEqual(rowCoordinates(axis)(profile), rowCoordinates(axis)(row))
            Next
        Next
        For row = 0 To profiles - 1
            For col = 0 To columns - 1
                Dim expected = (CDbl(aggregated(row, col)) * grand - CDbl(rowMargins(row)) * colMargins(col)) /
                    (CDbl(rowMargins(row)) * colMargins(col))
                Dim reconstructed As Double = 0.0R
                For axis = 0 To profiles - 2
                    reconstructed += rowCoordinates(axis)(row) * colCoordinates(axis)(col) / Math.Sqrt(candidate.Eigenvalues(axis))
                Next
                Assert.AreEqual(expected, reconstructed, NumericalTolerance)
            Next
        Next
        VerifyCompletedProgress(progress)
    End Sub

    <TestMethod>
    Public Sub SingleVariableFitCancelsOnActualProgressAndReusesTheInput()
        Dim input = IndicatorCategories(2499, 200)
        Dim fit As New CA
        fit.DataMultiple(input, {"Variable"})
        Using cancellation As New CancellationTokenSource
            Dim progress As New List(Of Integer)
            Assert.ThrowsException(Of OperationCanceledException)(
                Sub() fit.CalculatePortable(cancellation.Token,
                    Sub(value)
                        progress.Add(value)
                        If value >= 35 Then cancellation.Cancel()
                    End Sub))
            Assert.IsTrue(progress.Last() >= 35 AndAlso progress.Last() < 100)
            Assert.AreEqual(0, fit.FactorCount)
            Assert.IsNull(fit.Eigenvalues)
        End Using
        fit.CalculatePortable(CancellationToken.None)
        Assert.AreEqual(199, fit.ResolvedFactorCount)
        Assert.AreEqual(199.0R, fit.Eigenvalues.Sum())
    End Sub

    Private Shared Sub VerifyCompletedProgress(progress As List(Of Integer))
        Assert.IsTrue(progress.Count > 10)
        Assert.IsTrue(progress.First() > 0)
        Assert.AreEqual(100, progress.Last())
        For i = 1 To progress.Count - 1
            Assert.IsTrue(progress(i) > progress(i - 1), $"Progress stopped increasing at checkpoint {i}.")
        Next
    End Sub

    Private Shared Function IndicatorCategories(observations As Integer, categories As Integer) As String(,)
        Dim input(observations - 1, 0) As String
        For row = 0 To observations - 1
            input(row, 0) = CategoryName(row Mod categories)
        Next
        Return input
    End Function

    Private Shared Function CategoryName(index As Integer) As String
        Return "L" & index.ToString("000", CultureInfo.InvariantCulture)
    End Function
End Class
