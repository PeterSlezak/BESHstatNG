Option Strict On
Imports System
Imports System.Linq
Imports System.Threading
Imports BESHStatNG
Imports BESHStatNG.parametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class Dunnett53Tests
    Public Shared Function WorkedGroups() As DunnettGroup53()
        Return {
            Dunnett53.Summarize("a", "A", {11.0, 12, 13, 14}),
            Dunnett53.Summarize("c", "C", {8.0, 9, 10, 11, 12}),
            Dunnett53.Summarize("b", "B", {7.0, 8, 9, 10, 11, 12}),
            Dunnett53.Summarize("d", "D", {13.0, 14, 15, 16, 17, 18, 19})}
    End Function
    <TestMethod>
    Public Sub WorkedUnequalFamilyHasSignedContrastsAndPooledError()
        Dim result = Dunnett53.Analyze(WorkedGroups(), "c")
        Assert.IsTrue(result.Available, result.Diagnostic)
        Assert.AreEqual(18.0, result.DegreesOfFreedom)
        Assert.AreEqual(60.5 / 18, result.MeanSquareError, 1.0E-12)
        CollectionAssert.AreEqual(New Double() {2.5, -0.5, 6}, result.Comparisons.Select(Function(r) r.Difference).ToArray())
        For Each row In result.Comparisons
            Assert.AreEqual(row.Difference - result.Critical * row.StandardError, row.Lower)
            Assert.AreEqual(Math.Abs(row.Statistic) > result.Critical, row.Reject)
            Assert.IsTrue(row.AdjustedProbability.Value >= distributions.T_2T(Math.Abs(row.Statistic), 18) - row.AdjustedProbability.ErrorBound)
        Next
        Dim output = Environment.GetEnvironmentVariable("BESH_DUNNETT_CAPTURE")
        If Not String.IsNullOrEmpty(output) Then
            Dim inv = Global.System.Globalization.CultureInfo.InvariantCulture
            Global.System.IO.File.WriteAllLines(output, result.Comparisons.Select(Function(r) String.Join(vbTab, {r.Group.Id, result.Critical.ToString("R", inv), r.Difference.ToString("R", inv), r.StandardError.ToString("R", inv), r.AdjustedProbability.Value.ToString("R", inv), r.Lower.ToString("R", inv), r.Upper.ToString("R", inv)})))
        End If
    End Sub
    <DataTestMethod> <DataRow(1.0)> <DataRow(2.0)> <DataRow(30.0)> <DataRow(100000.0)>
    Public Sub SingleContrastIsFiniteDfPooledStudent(df As Double)
        For Each q In {0.0, 1.0, 5.0, 1000.0}
            Dim p = Dunnett53.Tail(q, {5}, 3, df)
            Assert.IsTrue(p.Available, p.Diagnostic)
            Assert.AreEqual(distributions.T_2T(q, df), p.Value)
        Next
    End Sub
    <TestMethod>
    Public Sub InvalidWholeFamiliesCancellationAndDefensiveCopies()
        Assert.IsFalse(Dunnett53.Analyze(WorkedGroups(), "absent").Available)
        Dim groups = WorkedGroups()
        groups(0) = New DunnettGroup53("c", "duplicate", 4, 12.5, 5)
        Assert.IsFalse(Dunnett53.Analyze(groups, "c").Available)
        Assert.IsFalse(Dunnett53.Analyze(WorkedGroups(), "c", maximumEvaluations:=1).Available)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() Dunnett53.Analyze(WorkedGroups(), "c", cancellation:=New CancellationToken(True)))
        Dim result = Dunnett53.Analyze({New DunnettGroup53("c", "same", 2, 0, 1), New DunnettGroup53("a", "same", 2, 0, 1)}, "c")
        Assert.IsTrue(result.Available, result.Diagnostic)
        Assert.AreEqual(1.0, result.Comparisons(0).AdjustedProbability.Value)
        Assert.IsFalse(result.Comparisons(0).Reject)
        Dim copy = result.Comparisons : copy(0) = Nothing
        Assert.IsNotNull(result.Comparisons(0))
    End Sub
    <DataTestMethod> <DataRow(1.0, 5.0)> <DataRow(2.0, 10.0)> <DataRow(30.0, 14.0)> <DataRow(1000.0, 8.0)>
    Public Sub JointTailBoundsAndMonotonicity(df As Double, q As Double)
        Dim p = Dunnett53.Tail(q, {5, 5, 5}, 5, df)
        Dim before = Dunnett53.Tail(q / 2, {5, 5, 5}, 5, df)
        Assert.IsTrue(p.Available, p.Diagnostic)
        Assert.IsTrue(before.Available, before.Diagnostic)
        Assert.IsTrue(p.Value > 0 AndAlso p.Value < before.Value)
        Dim marginal = distributions.T_2T(q, df)
        Assert.IsTrue(p.Value + p.ErrorBound >= marginal)
        Assert.IsTrue(p.Value - p.ErrorBound <= Math.Min(1, 3 * marginal))
    End Sub
    Public Shared Function ProbabilityCases() As Global.System.Collections.Generic.IEnumerable(Of Object())
        Return {
            New Object() {0, New Integer() {5}, 4, 7.0, 2.0},
            New Object() {1, New Integer() {2, 2}, 2, 1.0, 5.0},
            New Object() {2, New Integer() {5, 5, 5}, 5, 2.0, 10.0},
            New Object() {3, New Integer() {5, 6, 7}, 4, 18.0, 3.0},
            New Object() {4, New Integer() {1000, 3, 100}, 2, 5.0, 4.0},
            New Object() {5, New Integer() {2, 3, 100}, 1000, 10.0, 4.0},
            New Object() {6, Enumerable.Repeat(10, 5).ToArray(), 10, 30.0, 4.0},
            New Object() {7, Enumerable.Repeat(10, 10).ToArray(), 10, 100.0, 5.0},
            New Object() {8, Enumerable.Repeat(10, 20).ToArray(), 10, 1000.0, 8.0},
            New Object() {9, New Integer() {10, 10, 10}, 10, 100000.0, 8.0},
            New Object() {10, New Integer() {2, 2}, 2, 1.0, 1000000000000.0},
            New Object() {11, New Integer() {5, 5, 5}, 5, 30.0, 14.0}}
    End Function
    <DataTestMethod> <DynamicData(NameOf(ProbabilityCases), DynamicDataSourceType.Method)>
    Public Sub PrespecifiedProbabilityMatrix(index As Integer, counts As Integer(), nc As Integer, df As Double, q As Double)
        Dim p = Dunnett53.Tail(q, counts, nc, df)
        Assert.IsTrue(p.Available, p.Diagnostic)
        Dim referencePath = Global.System.IO.Path.Combine(AppContext.BaseDirectory, "TestData", "Dunnett53", "probabilities.tsv")
        Dim reference = Global.System.IO.File.ReadAllLines(referencePath)(index + 1).Split(ChrW(9))
        Dim expected = Double.Parse(reference(1), Global.System.Globalization.CultureInfo.InvariantCulture)
        Dim budget = If(expected <= 0.000001, 0.01 * expected, 0.0000001 + 0.000001 * expected)
        Assert.AreEqual(expected, p.Value, budget, "Prespecified independently executed Python reference " & index.ToString())
        Dim directory = Environment.GetEnvironmentVariable("BESH_DUNNETT_PROBABILITIES")
        If Not String.IsNullOrEmpty(directory) Then
            Dim inv = Global.System.Globalization.CultureInfo.InvariantCulture
            Global.System.IO.Directory.CreateDirectory(directory)
            Global.System.IO.File.WriteAllText(Global.System.IO.Path.Combine(directory, index.ToString(inv) & ".tsv"), String.Join(vbTab, {index.ToString(inv), p.Value.ToString("R", inv), p.ErrorBound.ToString("R", inv), p.Evaluations.ToString(inv)}))
        End If
    End Sub
    <TestMethod>
    Public Sub StrictEqualityAdjacentValuesAndSummaryValidation()
        Dim c As New DunnettGroup53("c", "same", 2, 0, 1)
        Dim preliminary = Dunnett53.Analyze({c, New DunnettGroup53("t", "same", 2, 1, 1)}, "c")
        Dim critical = preliminary.Critical
        For Each offset In {-1L, 0L, 1L}
            Dim difference = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(critical) + offset)
            Dim result = Dunnett53.Analyze({c, New DunnettGroup53("t", "same", 2, difference, 1)}, "c")
            Assert.IsTrue(result.Available, result.Diagnostic)
            Assert.AreEqual(offset > 0, result.Comparisons(0).Reject)
            If offset = 0 Then Assert.IsTrue(result.Comparisons(0).BoundaryUnresolved)
        Next
        Assert.IsFalse(Dunnett53.Analyze({c, New DunnettGroup53("t", "t", 1, 1, 1)}, "c").Available)
        Assert.IsTrue(Dunnett53.Analyze({c, New DunnettGroup53("t", "t", 1, 1, 0)}, "c").Available)
        Assert.IsFalse(Dunnett53.Analyze({c, New DunnettGroup53("t", "t", 2, Double.NaN, 1)}, "c").Available)
        Assert.IsFalse(Dunnett53.Analyze({New DunnettGroup53("c", "c", 2, 0, 0), New DunnettGroup53("t", "t", 2, 0, 0)}, "c").Available)
        Assert.IsFalse(Dunnett53.Analyze({c, New DunnettGroup53("t", "t", 2, 1, 1)}, "c", admittedAnovaMse:=2).Available)
    End Sub
End Class
