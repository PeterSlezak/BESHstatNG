Option Strict On
Imports BESHStatNG.Excel.Common.Chart34.CdfSeries
Imports System
Imports System.Linq
Imports System.Xml.Linq
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class KsPlot64Tests
    Private Shared Function Uniform(values As Double()) As KsResult62
        Return KolmogorovSmirnov62.Compute(values, New FixedUniformCdf62(0, 1))
    End Function
    Private Shared Sub VerifyGeometry(spec As KsPlotSpec64)
        Assert.IsTrue(spec.Available, spec.Diagnostic)
        Assert.AreEqual(4, spec.Series.Count)
        CollectionAssert.AreEqual(New KsPlotSeriesKind64() {KsPlotSeriesKind64.Empirical, KsPlotSeriesKind64.Reference, KsPlotSeriesKind64.DPlus, KsPlotSeriesKind64.DMinus}, spec.Series.Select(Function(item) item.Kind).ToArray())
        Dim ecdf = spec.Series(0).Payload, curve = spec.Series(1).Payload
        Assert.AreEqual(spec.XMinimum, ecdf.XValues.First())
        Assert.AreEqual(spec.XMaximum, ecdf.XValues.Last())
        Assert.AreEqual(0.0, ecdf.YValues.First())
        Assert.AreEqual(1.0, ecdf.YValues.Last())
        Assert.IsTrue(spec.XMinimum < spec.Statistic.SortedValues.First())
        Assert.IsTrue(spec.XMaximum > spec.Statistic.SortedValues.Last())
        Dim values = spec.Statistic.SortedValues, cdf = spec.Statistic.CdfValues
        For i = 0 To values.Length - 1
            Dim index = Array.IndexOf(curve.XValues, values(i))
            Assert.IsTrue(index >= 0, "All observations and therefore witnesses must be in the reference curve.")
            Assert.AreEqual(cdf(i), curve.YValues(index))
        Next
        Dim plus = spec.Series(2).Payload, minus = spec.Series(3).Payload
        CollectionAssert.AreEqual(New Double() {spec.Statistic.PositiveWitness.X, spec.Statistic.PositiveWitness.X}, plus.XValues)
        CollectionAssert.AreEqual(New Double() {spec.Statistic.NegativeWitness.X, spec.Statistic.NegativeWitness.X}, minus.XValues)
        Assert.AreEqual(spec.Statistic.DPlus, Math.Abs(plus.YValues(1) - plus.YValues(0)), 2E-13)
        Assert.AreEqual(spec.Statistic.DMinus, Math.Abs(minus.YValues(1) - minus.YValues(0)), 2E-13)
        Assert.AreEqual(spec.Statistic.D, Math.Max(Math.Abs(plus.YValues(1) - plus.YValues(0)), Math.Abs(minus.YValues(1) - minus.YValues(0))), 2E-13)
        Assert.IsTrue(spec.Series.All(Function(item) item.Payload.SourceOrdinals.Length = 0), "No worksheet/source-row IDs are invented for aggregated steps.")
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)>
    Public Sub StoredUniformWitnessesAndGenuineEcdfStepsMatchIndependentRankOracle(example As Integer)
        Dim values As Double() = If(example = 0, New Double() {0.1, 0.3, 0.8}, If(example = 1, New Double() {0.2, 0.6}, If(example = 2, New Double() {0.25, 0.75}, New Double() {0.1, 0.1, 0.8})))
        Dim result = Uniform(values), spec = KsPlotSpec64.Build(result, "group-1", "sample", "Fixed uniform(0,1)", result.CalibrationMethod, result.PValue)
        VerifyGeometry(spec)
        Assert.AreSame(result, spec.Statistic)
        Dim stepX = spec.Series(0).Payload.XValues, stepY = spec.Series(0).Payload.YValues
        For Each x In values.Distinct()
            Dim indices = Enumerable.Range(0, stepX.Length).Where(Function(i) stepX(i) = x).ToArray()
            Assert.AreEqual(2, indices.Length)
            Assert.AreEqual(values.Count(Function(v) v < x) / CDbl(values.Length), stepY(indices(0)))
            Assert.AreEqual(values.Count(Function(v) v <= x) / CDbl(values.Length), stepY(indices(1)))
        Next
        If example = 0 Then
            Assert.AreEqual(0.3, result.PositiveWitness.X)
            Assert.AreEqual(0.8, result.NegativeWitness.X)
            Assert.AreEqual(11.0 / 30, result.D, 2E-13)
        ElseIf example = 2 Then
            Assert.IsTrue(result.PositiveWitness.IsGlobalMaximum AndAlso result.NegativeWitness.IsGlobalMaximum)
            Assert.AreEqual(3.0F, spec.Series(2).Weight) : Assert.AreEqual(3.0F, spec.Series(3).Weight)
            StringAssert.Contains(spec.Series(2).Name, "global D") : StringAssert.Contains(spec.Series(3).Name, "global D")
        ElseIf example = 3 Then
            Assert.IsTrue(spec.PValue.HasValue)
            StringAssert.Contains(spec.Title, "p (approx.; ties)=")
        End If
    End Sub
    <TestMethod>
    Public Sub TwoPointReferenceHasExplicitRoleAndOldSeriesConstructorKeepsDefault()
        Dim payload As New Global.BESHStatNG.Excel.Common.Chart34.CdfSeries.SeriesPayload34({1.0, 2.0}, {0.0, 1.0})
        Dim reference As New KsPlotSeries64("Reference", payload, 0, True, 1.0F, KsPlotSeriesKind64.Reference)
        Assert.AreEqual(2, reference.Payload.XValues.Length)
        Assert.AreEqual(KsPlotSeriesKind64.Reference, reference.Kind)
        Dim oldSignature As New KsPlotSeries64("Empirical", payload, 0, False, 1.0F)
        Assert.AreEqual(KsPlotSeriesKind64.Empirical, oldSignature.Kind)
    End Sub
    <TestMethod>
    Public Sub ConstantFixedNullAndSinglePointKeepBothBoundaryEndpoints()
        For Each values In {New Double() {0}, New Double() {0, 0, 0, 0, 0}}
            Dim result = KolmogorovSmirnov62.Compute(values, New FixedNormalCdf62(0, 1))
            Dim spec = KsPlotSpec64.Build(result, "id", "same", "Fixed normal", result.CalibrationMethod, result.PValue)
            VerifyGeometry(spec)
            CollectionAssert.AreEqual(New Double() {0, 0, 1, 1}, spec.Series(0).Payload.YValues)
            Assert.AreEqual(0.5, spec.Statistic.D)
            Assert.IsTrue(result.CalibrationAvailable)
        Next
    End Sub
    <TestMethod>
    Public Sub NearEqualDirectionsDoNotGainAnEpsilonTieOrJitter()
        Dim almost = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(0.75) + 1)
        Dim result = Uniform({0.25, almost})
        Assert.IsFalse(result.PositiveWitness.IsGlobalMaximum)
        Assert.IsTrue(result.NegativeWitness.IsGlobalMaximum)
        Dim spec = KsPlotSpec64.Build(result, "id", "sample", "Fixed uniform", result.CalibrationMethod, result.PValue)
        VerifyGeometry(spec)
        Assert.AreEqual(1.25F, spec.Series(2).Weight)
        Assert.AreEqual(3.0F, spec.Series(3).Weight)
        CollectionAssert.AreEqual(New Double() {0.25, 0.25}, spec.Series(2).Payload.XValues)
        CollectionAssert.AreEqual(New Double() {almost, almost}, spec.Series(3).Payload.XValues)
    End Sub
    <TestMethod>
    Public Sub NarrowWideAndUnrepresentableAxesNeverDropObservations()
        Dim low = 1.0E300, middle = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(low) + 1), high = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(low) + 2)
        Dim narrow = KolmogorovSmirnov62.ComputeStatistic({low, middle, high}, New FixedUniformCdf62(low, high))
        Dim narrowSpec = KsPlotSpec64.Build(narrow, "narrow", "same label", "Fixed uniform", "Statistic only", Nothing)
        VerifyGeometry(narrowSpec)
        Assert.AreEqual(KsPlotSeriesKind64.Reference, narrowSpec.Series(1).Kind, "The reference role never depends on its point count.")
        StringAssert.Contains(narrowSpec.Title, "same label [narrow]")
        Dim wide = KolmogorovSmirnov62.ComputeStatistic({-1E150, 0, 1E150}, New FixedNormalCdf62(0, 1E150))
        VerifyGeometry(KsPlotSpec64.Build(wide, "wide", "wide", "Fixed normal", "Statistic only", Nothing))
        Dim impossible = KolmogorovSmirnov62.ComputeStatistic({-Double.MaxValue, Double.MaxValue}, New FixedNormalCdf62(0, Double.MaxValue))
        Assert.IsTrue(impossible.StatisticAvailable)
        Dim unavailable = KsPlotSpec64.Build(impossible, "impossible", "sample", "Fixed normal", "Statistic only", Nothing)
        Assert.IsFalse(unavailable.Available)
        Assert.AreSame(impossible, unavailable.Statistic)
        StringAssert.Contains(unavailable.Diagnostic, "finite representable axis")
    End Sub
    <TestMethod>
    Public Sub KnownStoredNullControlsCurveAndWideAxesRetainNormalScaleKnots()
        Dim result = KolmogorovSmirnov62.ComputeStatistic({-1E150, 0, 1E150}, New FixedNormalCdf62(0, 1))
        Dim calls = 0
        Dim spec = KsPlotSpec64.Build(result, "wide", "sample", "Fixed normal", result.CalibrationMethod, result.PValue, Function(v)
            calls += 1 : Return Double.NaN
        End Function)
        VerifyGeometry(spec)
        Assert.AreEqual(0, calls, "A contradictory optional delegate cannot replace the stored known null.")
        Dim curve = spec.Series(1).Payload, index = Array.IndexOf(curve.XValues, 1.0)
        Assert.IsTrue(index >= 0, "The normal-scale x=1 knot must survive an extremely wide measurement axis.")
        Assert.AreEqual(0.8413447460685429, curve.YValues(index), 2E-13)
        Dim uniformResult = Uniform({0.1, 0.3, 0.8})
        Dim expected = KsPlotSpec64.Build(uniformResult, "id", "sample", "Fixed uniform", uniformResult.CalibrationMethod, uniformResult.PValue)
        Dim conflicting = KsPlotSpec64.Build(uniformResult, "id", "sample", "Fixed uniform", uniformResult.CalibrationMethod, uniformResult.PValue, Function(v) 0.75)
        Assert.IsTrue(conflicting.Available, conflicting.Diagnostic)
        CollectionAssert.AreEqual(expected.Series(1).Payload.XValues, conflicting.Series(1).Payload.XValues)
        CollectionAssert.AreEqual(expected.Series(1).Payload.YValues, conflicting.Series(1).Payload.YValues)
    End Sub
    <TestMethod>
    Public Sub ReferenceSnapshotAndPayloadsAreImmutableWithoutHiddenRefit()
        Dim values As Double() = {-2, -1, 0, 1, 2}
        Dim fitted = FittedNormalKs63.Compute(values, New FittedNormalKs63Options(1999))
        Dim fixed = KolmogorovSmirnov62.Compute(values, New FixedNormalCdf62(fitted.Mean.Value, fitted.StandardDeviation.Value))
        Dim fitSpec = KsPlotSpec64.Build(fitted.Statistic, "id", "fit", fitted.NullMode, fitted.CalibrationMethod, fitted.PValue, AddressOf fitted.Fit.Evaluate, fitted)
        Dim fixedSpec = KsPlotSpec64.Build(fixed, "id", "fixed", "Fixed normal", fixed.CalibrationMethod, fixed.PValue)
        VerifyGeometry(fitSpec) : VerifyGeometry(fixedSpec)
        Assert.AreEqual(fitted.Statistic.D, fixed.D, 2E-13)
        Assert.AreNotEqual(fitted.PValue, fixed.PValue)
        Assert.AreSame(fitted, fitSpec.FittedResult)
        Assert.AreSame(fitted.Fit, fitSpec.Fit)
        Dim storedFitOnly = KsPlotSpec64.Build(fitted.Statistic, "id", "fit", fitted.NullMode, fitted.CalibrationMethod, fitted.PValue, fitted:=fitted)
        Assert.IsTrue(storedFitOnly.Available, storedFitOnly.Diagnostic)
        CollectionAssert.AreEqual(fitSpec.Series(1).Payload.XValues, storedFitOnly.Series(1).Payload.XValues)
        CollectionAssert.AreEqual(fitSpec.Series(1).Payload.YValues, storedFitOnly.Series(1).Payload.YValues)
        Assert.AreEqual(fitted.CalibrationAvailable, fitSpec.CalibrationAvailable)
        Assert.AreEqual(fitted.DecisionAvailable, fitSpec.DecisionAvailable)
        Assert.AreEqual(fitted.Reject, fitSpec.Reject)
        Assert.IsFalse(KsPlotSpec64.Build(fixed, "id", "mismatch", fitted.NullMode, fitted.CalibrationMethod, fitted.PValue, AddressOf fitted.Fit.Evaluate, fitted).Available)
        Assert.IsFalse(KsPlotSpec64.Build(fitted.Statistic, "id", "mismatch", fitted.NullMode, fitted.CalibrationMethod, 0.123, AddressOf fitted.Fit.Evaluate, fitted).Available)
        Dim x = fitSpec.Series(0).Payload.XValues, y = fitSpec.Series(0).Payload.YValues
        x(0) = 999999 : y(0) = 999999 : values(0) = 999999
        Assert.AreNotEqual(999999.0, fitSpec.Series(0).Payload.XValues(0))
        Assert.AreEqual(0.0, fitSpec.Series(0).Payload.YValues(0))
        Dim failLater = False, calls = 0
        Dim spec = KsPlotSpec64.Build(fitted.Statistic, "id", "fit", fitted.NullMode, fitted.CalibrationMethod, fitted.PValue, Function(v)
            If failLater Then Throw New InvalidOperationException("Evaluator must not be retained")
            calls += 1 : Return fitted.Fit.Evaluate(v)
        End Function, fitted)
        Assert.AreEqual(0, calls, "The exact stored fitted null takes precedence over an optional delegate.")
        failLater = True
        Dim capturedCalls = calls
        Dim svg = XDocument.Parse(spec.ToSvg())
        Assert.AreEqual(capturedCalls, calls)
        Assert.AreEqual("NOT_RUN", svg.Root.Attribute("data-native").Value)
        Assert.IsTrue(svg.Descendants().Any(Function(node) node.Name.LocalName = "path"))
    End Sub
    Private NotInheritable Class UniformContract
        Implements IFixedContinuousCdf62
        Public ReadOnly Property Identity As String Implements IFixedContinuousCdf62.Identity
            Get
                Return "Caller-specified continuous uniform"
            End Get
        End Property
        Public ReadOnly Property ParameterDescription As String Implements IFixedContinuousCdf62.ParameterDescription
            Get
                Return "lower=0; upper=1"
            End Get
        End Property
        Public ReadOnly Property Provenance As String Implements IFixedContinuousCdf62.Provenance
            Get
                Return "Independent fixed parameters; caller-attested CDF contract"
            End Get
        End Property
        Public ReadOnly Property IsContinuous As Boolean Implements IFixedContinuousCdf62.IsContinuous
            Get
                Return True
            End Get
        End Property
        Public Function Evaluate(x As Double) As Double Implements IFixedContinuousCdf62.Evaluate
            Return Math.Max(0, Math.Min(1, x))
        End Function
    End Class
    <TestMethod>
    Public Sub UnsupportedReferenceFailedCurveAndCancellationAreExplicit()
        Dim evaluator As New UniformContract, result = KolmogorovSmirnov62.Compute({0.1, 0.3, 0.8}, evaluator)
        Dim missing = KsPlotSpec64.Build(result, "id", "sample", "General fixed CDF", result.CalibrationMethod, result.PValue)
        Assert.IsFalse(missing.Available)
        VerifyGeometry(KsPlotSpec64.Build(result, "id", "sample", "General fixed CDF", result.CalibrationMethod, result.PValue, AddressOf evaluator.Evaluate))
        Dim invalid = KsPlotSpec64.Build(result, "id", "sample", "General fixed CDF", result.CalibrationMethod, result.PValue, Function(v) Double.NaN)
        Assert.IsFalse(invalid.Available)
        Dim failLater = False, calls = 0
        Dim snapshot = KsPlotSpec64.Build(result, "id", "sample", "General fixed CDF", result.CalibrationMethod, result.PValue, Function(v)
            If failLater Then Throw New InvalidOperationException("Delegate must not be retained")
            calls += 1 : Return evaluator.Evaluate(v)
        End Function)
        Assert.IsTrue(snapshot.Available, snapshot.Diagnostic)
        Assert.IsTrue(calls > 0)
        failLater = True
        Dim capturedCalls = calls
        Assert.IsFalse(String.IsNullOrEmpty(snapshot.ToSvg()))
        Assert.AreEqual(capturedCalls, calls)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() KsPlotSpec64.Build(result, "id", "sample", "General fixed CDF", result.CalibrationMethod, result.PValue, Function(v)
            Throw New OperationCanceledException()
        End Function))
    End Sub
    <TestMethod>
    Public Sub FullTransportPayloadPreservesAllDistinctValuesWithinPointBudget()
        Dim values = Enumerable.Range(1, 10000).Select(Function(i) i / 10001.0).ToArray()
        Dim result = KolmogorovSmirnov62.ComputeStatistic(values, New FixedUniformCdf62(0, 1))
        Dim spec = KsPlotSpec64.Build(result, "full", "sample", "Fixed uniform", "Statistic only", Nothing)
        Assert.IsTrue(spec.Available, spec.Diagnostic)
        Assert.AreEqual(20002, spec.Series(0).Payload.XValues.Length)
        Assert.AreEqual(10000, spec.Series(0).Payload.XValues.Distinct().Count() - 2)
        Assert.IsTrue(spec.Series.Sum(Function(item) item.Payload.XValues.Length) <= KsPlotSpec64.MaximumPoints)
    End Sub
End Class
