Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Security.Cryptography
Imports BESHStatNG.Core.assumptions
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class AndersonDarlingCalibrationTests
    Public Property TestContext As TestContext
    Private Shared ReadOnly Invariant As CultureInfo = CultureInfo.InvariantCulture
    Private Shared Function Fixture(name As String) As String()
        Return File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "TestData", "AndersonDarling", "references.tsv")).Skip(1).
            Select(Function(line) line.Split(Convert.ToChar(9))).Single(Function(row) row(0) = name)
    End Function
    Private Shared Function Data(row As String()) As Double()
        Dim input = File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "TestData", "AndersonDarling", row(1))).Skip(1).Where(Function(line) line.Length > 0).ToArray()
        Dim values(input.Length - 1) As Double, raw As New List(Of Byte)
        For index = 0 To input.Length - 1
            Dim fields = input(index).Split(","c), bytes(7) As Byte
            For j = 0 To 7
                bytes(j) = Byte.Parse(fields(3).Substring(2 * j, 2), NumberStyles.HexNumber, Invariant)
            Next
            raw.AddRange(bytes)
            If Not BitConverter.IsLittleEndian Then Array.Reverse(bytes)
            values(index) = BitConverter.ToDouble(bytes, 0)
        Next
        Using hash = SHA256.Create()
            Assert.AreEqual(row(7), BitConverter.ToString(hash.ComputeHash(raw.ToArray())).Replace("-", "").ToLowerInvariant(), "Frozen independent input bytes")
        End Using
        Return values
    End Function
    <DataTestMethod>
    <DataRow("ordinary_sorted20")>
    <DataRow("ordinary_unsorted20")>
    <DataRow("normal_quantiles7")>
    <DataRow("normal_quantiles8")>
    <DataRow("normal_quantiles9")>
    <DataRow("normal_quantiles20")>
    <DataRow("normal_unique8192")>
    <DataRow("normal_quantiles8193")>
    <DataRow("uniform20")>
    <DataRow("skew_exponential20")>
    <DataRow("heavy_cauchy20")>
    <DataRow("mixture20")>
    <DataRow("ties_two_values20")>
    <DataRow("sparse_outlier8")>
    <DataRow("sparse_outlier256")>
    <DataRow("sparse_outlier8192")>
    <DataRow("signed_zero9")>
    <DataRow("constant8")>
    <DataRow("subnormal9")>
    <DataRow("huge_scale20")>
    <DataRow("tiny_scale20")>
    <DataRow("large_offset20")>
    <DataRow("mixed_exponents8")>
    <DataRow("severe_finite_outlier8")>
    <DataRow("nan8")>
    <DataRow("positive_infinity8")>
    <DataRow("negative_infinity8")>
    <DataRow("empty")>
    <DataRow("ordinary_reflected20")>
    <DataRow("ordinary_scale2_power20")>
    <DataRow("integer_translation20")>
    <DataRow("asymmetric_mixed8")>
    <DataRow("many_exponents16")>
    <DataRow("barely_beyond_fixed8")>
    <DataRow("decision_0_01_below_z20")>
    <DataRow("decision_0_01_above_z20")>
    <DataRow("decision_0_05_below_z20")>
    <DataRow("decision_0_05_above_z20")>
    <DataRow("decision_0_10_below_z20")>
    <DataRow("decision_0_10_above_z20")>
    <DataRow("seeded_normal20")>
    <DataRow("seeded_normal100")>
    <DataRow("balanced_maximum8")>
    Public Sub ActualStatisticAndCalibrationMatchFrozenIndependentReferences(name As String)
        Dim row = Fixture(name), values = Data(row), before = values.Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray()
        Dim result = Assumptions.AndersonDarlingTEST(values)
        CollectionAssert.AreEqual(before, values.Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray(), "No mutation, including signed zero and invalid inputs")
        Dim reference = Double.Parse(row(4), Invariant)
        If values.Length < 8 OrElse values.Length > 8192 OrElse Double.IsNaN(reference) Then
            Assert.IsTrue(Double.IsNaN(result.TestStatistics1))
            Assert.IsTrue(Double.IsNaN(result.Pvalue))
            Assert.IsFalse(String.IsNullOrEmpty(result.strSpecialInformation))
            Return
        End If
        Assert.IsFalse(Double.IsNaN(result.TestStatistics1), result.strSpecialInformation)
        Dim budget = (1.0R + reference) / 10000000000.0R
        Assert.AreEqual(reference, result.TestStatistics1, budget, "Original certified statistic requirement")
        If row(6).Length > 0 Then Assert.AreEqual(Long.Parse(row(6), Invariant), BitConverter.DoubleToInt64Bits(result.TestStatistics1), "Previously finite statistic bits must remain exact")
        Dim adjustment = 1.0R + 0.75R / values.Length + 2.25R / (CDbl(values.Length) * values.Length)
        Assert.AreEqual(Double.Parse(row(3), Invariant), result.TestStatistics1 / adjustment, budget / adjustment + 1.0E-12R, "Raw A2 is independently referenced, not squared a second time")
        If result.TestStatistics1 > 1.159R Then
            Assert.IsTrue(Double.IsNaN(result.Pvalue))
            StringAssert.Contains(result.strSpecialInformation, "calibration unavailable")
        Else
            Dim p = Double.Parse(row(5), Invariant)
            'Analytic maximum |dp/dz| is below4 on every retained branch.
            'Fixtures are away from joins; adjacency is tested at identical z separately.
            Assert.AreEqual(p, result.Pvalue, 4.0R * budget + 5.0E-15R, "Propagated certified statistic uncertainty plus evaluation error")
            Assert.IsTrue(result.Pvalue > 0.0R AndAlso result.Pvalue <= 1.0R)
            Assert.IsFalse(result.bExactAvailable)
        End If
        TestContext.WriteLine(name & " z=" & result.TestStatistics1.ToString("R", Invariant) & " p=" & result.Pvalue.ToString("R", Invariant))
    End Sub

    <TestMethod>
    Public Sub PublishedJoinsUseHistoricalBinary64EndpointsWithoutSmoothing()
        Dim lines = File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "TestData", "AndersonDarling", "joins.tsv")).Skip(1)
        For Each line In lines
            Dim row = line.Split(Convert.ToChar(9)), z = Double.Parse(row(1), Invariant), expected = Double.Parse(row(2), Invariant)
            Dim actual = AndersonDarlingNormalCalibration.Probability(z)
            Assert.AreEqual(expected, actual, 5.0E-15R, row(0))
            Assert.IsTrue(Math.Abs(actual - expected) <= 2.0E-12R * Math.Abs(expected), row(0))
            Assert.AreEqual(Double.Parse(row(3), Invariant), Math.Log(actual), 2.0E-12R, row(0))
        Next
        Dim left = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(0.6R) - 1)
        Assert.IsTrue(AndersonDarlingNormalCalibration.Probability(0.6R) > AndersonDarlingNormalCalibration.Probability(left), "Published upward join is intentional")
    End Sub

    <DataTestMethod>
    <DataRow(-1.0R)><DataRow(1.159000000000001R)><DataRow(2.0R)><DataRow(13.0R)><DataRow(153.46774193548387R)><DataRow(400.0R)><DataRow(Double.MaxValue)>
    Public Sub UnsupportedCalibrationNeverExtrapolatesFloorsClampsOrReturnsZero(z As Double)
        Assert.IsTrue(Double.IsNaN(AndersonDarlingNormalCalibration.Probability(z)))
    End Sub

    <TestMethod>
    Public Sub ExactDomainEndpointsAndNonfiniteCalibrationAreExplicit()
        Assert.AreEqual(0.999998538430939R, AndersonDarlingNormalCalibration.Probability(0.0R), 5.0E-15R)
        Assert.AreEqual(0.005001357149892444R, AndersonDarlingNormalCalibration.Probability(1.159R), 5.0E-15R)
        Dim outside = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(1.159R) + 1)
        Assert.IsTrue(Double.IsNaN(AndersonDarlingNormalCalibration.Probability(outside)))
        For Each z In {Double.NaN, Double.PositiveInfinity, Double.NegativeInfinity, -Double.Epsilon}
            Assert.IsTrue(Double.IsNaN(AndersonDarlingNormalCalibration.Probability(z)))
        Next
    End Sub

    <TestMethod>
    Public Sub NullAndConstantInputsHaveNoFittedNormalInference()
        For Each values In {DirectCast(Nothing, Double()), New Double(7) {}, Enumerable.Repeat(2.0R, 8).ToArray()}
            Dim result = Assumptions.AndersonDarlingTEST(values)
            Assert.IsTrue(Double.IsNaN(result.TestStatistics1))
            Assert.IsTrue(Double.IsNaN(result.Pvalue))
            Assert.IsFalse(String.IsNullOrEmpty(result.strSpecialInformation))
        Next
    End Sub

    <TestMethod>
    Public Sub TiesRetainObservationsAndQualifyContinuousReference()
        Dim values As Double() = {1, 1, 2, 2, 3, 3, 4, 4}, before = DirectCast(values.Clone(), Double())
        Dim result = Assumptions.AndersonDarlingTEST(values)
        Assert.AreEqual(0.39233056461129606R, result.TestStatistics1, 1.0E-12R)
        Assert.AreEqual(0.3777598505628037R, result.Pvalue, 5.0E-15R)
        StringAssert.Contains(result.strSpecialInformation, "Ties retained")
        StringAssert.Contains(result.strSpecialInformation, "continuous fitted-normal reference")
        CollectionAssert.AreEqual(before, values)
    End Sub

    <TestMethod>
    Public Sub CriticalValueInformationUsesExactBinary64PolicyBoundary()
        Const phrase As String = "Beyond the approximate 0.005 critical value"
        Dim edge = 1.159R, edgeBits = BitConverter.DoubleToInt64Bits(edge)
        For Each z In {BitConverter.Int64BitsToDouble(edgeBits - 1), edge}
            Assert.IsFalse(Double.IsNaN(AndersonDarlingNormalCalibration.Probability(z)), "The exact boundary and its predecessor remain numeric.")
            Dim fault = AndersonDarlingNormalCalibration.UnavailableInformation(z)
            Assert.IsFalse(fault.Contains(phrase), "An in-domain probability-arithmetic failure is not beyond critical.")
            StringAssert.Contains(fault, "probability arithmetic")
        Next
        For Each z In {BitConverter.Int64BitsToDouble(edgeBits + 1), 2.0R, Double.MaxValue}
            Assert.IsTrue(Double.IsNaN(AndersonDarlingNormalCalibration.Probability(z)))
            Dim information = AndersonDarlingNormalCalibration.UnavailableInformation(z)
            StringAssert.StartsWith(information, phrase)
            StringAssert.Contains(information, "Approximate fitted-normal AD calibration unavailable")
            StringAssert.Contains(information, "no p-value or decision is inferred")
        Next
        For Each invalid In {Double.NaN, Double.PositiveInfinity, Double.NegativeInfinity, -Double.Epsilon, -1.0R}
            Assert.IsFalse(AndersonDarlingNormalCalibration.UnavailableInformation(invalid).Contains(phrase))
        Next
    End Sub

    <DataTestMethod>
    <DataRow("sparse_outlier8", 4613289745008356959L, True)>
    <DataRow("heavy_cauchy20", 4610595180572905008L, False)>
    Public Sub BeyondCriticalValueRetainsCertifiedStatisticWithoutProbability(name As String, expectedBits As Long, expectTies As Boolean)
        Dim sample = Data(Fixture(name)), before = sample.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray()
        Dim result = Assumptions.AndersonDarlingTEST(sample)
        Assert.AreEqual(expectedBits, BitConverter.DoubleToInt64Bits(result.TestStatistics1), "Previously certified statistic remains bit-exact.")
        Assert.IsTrue(Double.IsNaN(result.Pvalue), "The tabulated critical comparison is not a numeric p-value.")
        StringAssert.StartsWith(result.strSpecialInformation, "Beyond the approximate 0.005 critical value")
        StringAssert.Contains(result.strSpecialInformation, "adjusted AD statistic exceeds 1.159")
        StringAssert.Contains(result.strSpecialInformation, "Approximate fitted-normal AD calibration unavailable")
        StringAssert.Contains(result.strSpecialInformation, "no p-value or decision is inferred")
        Assert.AreEqual(expectTies, result.strSpecialInformation.Contains("Ties retained"))
        If expectTies Then
            StringAssert.Contains(result.strSpecialInformation, "continuous fitted-normal reference")
            StringAssert.Contains(result.strSpecialInformation, "rounding or discreteness")
        Else
            Assert.AreEqual(sample.Length, sample.Distinct().Count())
        End If
        CollectionAssert.AreEqual(before, sample.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray())
    End Sub

    <TestMethod>
    Public Sub CriticalValueInformationNeverQualifiesInvalidOrNumericInDomainInputs()
        Const phrase As String = "Beyond the approximate 0.005 critical value"
        For Each sample In {Data(Fixture("ordinary_unsorted20")), New Double() {1, 1, 2, 2, 3, 3, 4, 4}}
            Dim before = sample.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray()
            Dim result = Assumptions.AndersonDarlingTEST(sample)
            Assert.IsFalse(Double.IsNaN(result.Pvalue))
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(AndersonDarlingNormalCalibration.Probability(result.TestStatistics1)), BitConverter.DoubleToInt64Bits(result.Pvalue))
            Assert.IsFalse(If(result.strSpecialInformation, String.Empty).Contains(phrase))
            CollectionAssert.AreEqual(before, sample.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray())
        Next
        For Each sample In {DirectCast(Nothing, Double()), Array.Empty(Of Double)(), New Double() {1, 2, 3, 4, 5, 6, 7},
            Enumerable.Repeat(4.0R, 8).ToArray(), New Double(8192) {}, New Double() {1, 2, 3, 4, 5, 6, 7, Double.NaN},
            New Double() {1, 2, 3, 4, 5, 6, 7, Double.PositiveInfinity}, New Double() {1, 2, 3, 4, 5, 6, 7, Double.NegativeInfinity}}
            Dim before = If(sample Is Nothing, Nothing, sample.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray())
            Dim result = Assumptions.AndersonDarlingTEST(sample)
            Assert.IsTrue(Double.IsNaN(result.TestStatistics1)) : Assert.IsTrue(Double.IsNaN(result.Pvalue))
            Assert.IsFalse(result.strSpecialInformation.Contains(phrase))
            If sample IsNot Nothing Then CollectionAssert.AreEqual(before, sample.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray())
        Next
    End Sub
End Class
