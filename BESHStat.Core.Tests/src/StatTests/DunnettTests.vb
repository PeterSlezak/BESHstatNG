Option Strict On
Imports BESHStatNG.Core.distributions
Imports System
Imports System.Linq
Imports System.Threading
Imports BESHStatNG, BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class DunnettTests
    Public Shared Function WorkedGroups() As DunnettGroup()
        Return {
            Dunnett.Summarize("a", "A", {11.0, 12, 13, 14}),
            Dunnett.Summarize("c", "C", {8.0, 9, 10, 11, 12}),
            Dunnett.Summarize("b", "B", {7.0, 8, 9, 10, 11, 12}),
            Dunnett.Summarize("d", "D", {13.0, 14, 15, 16, 17, 18, 19})}
    End Function
    <TestMethod>
    Public Sub BalancedFamilyRetainsAllContrastsWhenOneAdjustedProbabilityIsTiny()
        ' Summary-level family with unit contrast SE and 216 pooled residual df.
        Dim statistics = {-1.3863789193517557, -4.945612583940112, 5.226906857431773, -3.978304725096341,
                          16.088310233885277, -3.9840454245553536, -4.848020693136883, -4.084507665088091}
        Dim counts = Enumerable.Repeat(25, statistics.Length).ToArray()
        Dim groups = {New DunnettGroup("control", "Control", 25, 0, 300)}.Concat(
            statistics.Select(Function(t, i) New DunnettGroup("t" & i, "Treatment " & i, 25, t, 300))).ToArray()
        Dim result = Dunnett.Analyze(groups, "control")
        Assert.IsTrue(result.Available, result.Diagnostic)
        Assert.AreEqual(2.67412812381462, result.Critical, 0.00000006)
        Assert.AreEqual(8, result.Comparisons.Length)
        Assert.AreEqual(7, result.Comparisons.Count(Function(row) row.Reject))
        Dim tiny = result.Comparisons(4)
        Const expected As Double = 6.63637108588E-38
        Assert.IsTrue(Dunnett.Finite(tiny.AdjustedProbability.Value) AndAlso tiny.AdjustedProbability.Value > 0)
        Assert.AreEqual(expected, tiny.AdjustedProbability.Value, 0.000001 * expected)
        Assert.IsTrue(Math.Abs(tiny.AdjustedProbability.Value - expected) <= tiny.AdjustedProbability.ErrorBound)
        Assert.AreEqual(statistics(4) - result.Critical, tiny.Lower, 0.000000000001)
        Assert.AreEqual(statistics(4) + result.Critical, tiny.Upper, 0.000000000001)
        Assert.IsFalse(Dunnett.Tail(statistics(4), counts, 25, 216, maximumEvaluations:=1).Available)
        Dim acrossOldFloor = {14.4, 14.8, 15.2, 15.6, statistics(4)}.
            Select(Function(q) Dunnett.Tail(q, counts, 25, 216)).ToArray()
        For index = 0 To acrossOldFloor.Length - 1
            Dim p = acrossOldFloor(index)
            Assert.IsTrue(p.Available, p.Diagnostic)
            If index > 0 Then Assert.IsTrue(p.Value + p.ErrorBound < acrossOldFloor(index - 1).Value - acrossOldFloor(index - 1).ErrorBound)
        Next
    End Sub

    <DataTestMethod>
    <DataRow(14.8, 2.1980123374002574E-34)>
    <DataRow(16.088310233885277, 1.6588087860560557E-38)>
    <DataRow(22.0, 9.223291173279673E-57)>
    Public Sub ExtremeCorrelatedPairMatchesIndependentRadialIntegration(q As Double, expected As Double)
        ' Two contrasts have scale correlation 0.8. The direct bivariate
        ' reference integrates the analytic radial survival in both sign sectors.
        Dim p = Dunnett.Tail(q, {100, 100}, 25, 216)
        Assert.IsTrue(p.Available, p.Diagnostic)
        Assert.IsTrue(p.Value > 0 AndAlso Dunnett.Finite(p.Value))
        Assert.AreEqual(expected, p.Value, 0.000001 * expected)
        Assert.IsTrue(Math.Abs(expected - p.Value) <= p.ErrorBound)
    End Sub

    <TestMethod>
    Public Sub WorkedUnequalFamilyHasSignedContrastsAndPooledError()
        Dim result = Dunnett.Analyze(WorkedGroups(), "c")
        Assert.IsTrue(result.Available, result.Diagnostic)
        Assert.AreEqual(18.0, result.DegreesOfFreedom)
        Assert.AreEqual(60.5 / 18, result.MeanSquareError, 1.0E-12)
        CollectionAssert.AreEqual(New Double() {2.5, -0.5, 6}, result.Comparisons.Select(Function(r) r.Difference).ToArray())
        Dim correlationLines=Global.System.IO.File.ReadAllLines(Global.System.IO.Path.Combine(AppContext.BaseDirectory,"TestData","Dunnett53","correlations.tsv"))
        For i=0 To 2
            Dim entries=correlationLines(i).Split(ChrW(9))
            For j=0 To 2
                Assert.AreEqual(Double.Parse(entries(j),Global.System.Globalization.CultureInfo.InvariantCulture),result.Correlation(i,j),1.0E-10)
            Next
        Next
        For Each row In result.Comparisons
            Assert.AreEqual(row.Difference - result.Critical * row.StandardError, row.Lower)
            Assert.AreEqual(Math.Abs(row.Statistic) > result.Critical, row.Reject)
            Assert.IsTrue(row.AdjustedProbability.Value >= Global.BESHStatNG.Core.distributions.T_2T(Math.Abs(row.Statistic), 18) - row.AdjustedProbability.ErrorBound)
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
            Dim p = Dunnett.Tail(q, {5}, 3, df)
            If Global.BESHStatNG.Core.distributions.T_2T(q, df) = 0 Then
                Assert.IsFalse(p.Available)
                Assert.IsTrue(p.Diagnostic.Contains("UNDERFLOW"))
                Continue For
            End If
            Assert.IsTrue(p.Available, p.Diagnostic)
            Assert.AreEqual(Global.BESHStatNG.Core.distributions.T_2T(q, df), p.Value)
        Next
    End Sub
    <TestMethod>
    Public Sub InvalidWholeFamiliesCancellationAndDefensiveCopies()
        Assert.IsFalse(Dunnett.Analyze(WorkedGroups(), "absent").Available)
        Dim groups = WorkedGroups()
        groups(0) = New DunnettGroup("c", "duplicate", 4, 12.5, 5)
        Assert.IsFalse(Dunnett.Analyze(groups, "c").Available)
        Assert.IsFalse(Dunnett.Analyze(WorkedGroups(), "c", maximumEvaluations:=1).Available)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() Dunnett.Analyze(WorkedGroups(), "c", cancellation:=New CancellationToken(True)))
        Dim result = Dunnett.Analyze({New DunnettGroup("c", "same", 2, 0, 1), New DunnettGroup("a", "same", 2, 0, 1)}, "c")
        Assert.IsTrue(result.Available, result.Diagnostic)
        Assert.AreEqual(1.0, result.Comparisons(0).AdjustedProbability.Value)
        Assert.IsFalse(result.Comparisons(0).Reject)
        Dim copy = result.Comparisons : copy(0) = Nothing
        Assert.IsNotNull(result.Comparisons(0))
    End Sub
    <DataTestMethod> <DataRow(1.0, 5.0)> <DataRow(2.0, 10.0)> <DataRow(30.0, 14.0)> <DataRow(1000.0, 8.0)>
    Public Sub JointTailBoundsAndMonotonicity(df As Double, q As Double)
        Dim p = Dunnett.Tail(q, {5, 5, 5}, 5, df)
        Dim before = Dunnett.Tail(q / 2, {5, 5, 5}, 5, df)
        Assert.IsTrue(p.Available, p.Diagnostic)
        Assert.IsTrue(before.Available, before.Diagnostic)
        Assert.IsTrue(p.Value > 0 AndAlso p.Value < before.Value)
        Dim marginal = Global.BESHStatNG.Core.distributions.T_2T(q, df)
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
        Dim p = Dunnett.Tail(q, counts, nc, df)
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
        Dim c As New DunnettGroup("c", "same", 2, 0, 1)
        Dim preliminary = Dunnett.Analyze({c, New DunnettGroup("t", "same", 2, 1, 1)}, "c")
        Dim critical = preliminary.Critical
        For Each offset In {-1L, 0L, 1L}
            Dim difference = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(critical) + offset)
            Dim result = Dunnett.Analyze({c, New DunnettGroup("t", "same", 2, difference, 1)}, "c")
            Assert.IsTrue(result.Available, result.Diagnostic)
            Assert.AreEqual(offset > 0, result.Comparisons(0).Reject)
            If offset = 0 Then Assert.IsTrue(result.Comparisons(0).BoundaryUnresolved)
        Next
        Assert.IsFalse(Dunnett.Analyze({c, New DunnettGroup("t", "t", 1, 1, 1)}, "c").Available)
        Assert.IsTrue(Dunnett.Analyze({c, New DunnettGroup("t", "t", 1, 1, 0)}, "c").Available)
        Assert.IsFalse(Dunnett.Analyze({c, New DunnettGroup("t", "t", 2, Double.NaN, 1)}, "c").Available)
        Assert.IsFalse(Dunnett.Analyze({New DunnettGroup("c", "c", 2, 0, 0), New DunnettGroup("t", "t", 2, 0, 0)}, "c").Available)
        Assert.IsFalse(Dunnett.Analyze({c, New DunnettGroup("t", "t", 2, 1, 1)}, "c", admittedAnovaMse:=2).Available)
    End Sub
    <TestMethod>
    Public Sub IndependentRAnalyticCriticalsTranslationScaleSignAndControlChange()
        Dim values={New Double(){1,2,3},New Double(){3,4,5,6}}
        Dim groups={Dunnett.Summarize("c","C",values(0)),Dunnett.Summarize("t","T",values(1))}
        Dim inv=Global.System.Globalization.CultureInfo.InvariantCulture
        Dim referencePath=Global.System.IO.Path.Combine(AppContext.BaseDirectory,"TestData","Dunnett53","single-critical.tsv")
        For Each line In Global.System.IO.File.ReadAllLines(referencePath).Skip(1)
            Dim fields=line.Split(ChrW(9)), alpha=Double.Parse(fields(0),inv), expected=Double.Parse(fields(1),inv)
            Dim result=Dunnett.Analyze(groups,"c",alpha)
            Assert.IsTrue(result.Available,result.Diagnostic)
            Assert.AreEqual(expected,result.Critical,1.0E-10+1.0E-10*Math.Abs(expected))
        Next
        Dim original=Dunnett.Analyze(groups,"c")
        For Each scale In {0.125,-2.0,8.0}
            Dim transformed=values.Select(Function(g,i) Dunnett.Summarize(If(i=0,"c","t"),"duplicate",g.Select(Function(x) 10000000000.0+scale*x).ToArray())).ToArray()
            Dim result=Dunnett.Analyze(transformed,"c"), a=original.Comparisons(0), b=result.Comparisons(0)
            Assert.IsTrue(result.Available,result.Diagnostic)
            Assert.AreEqual(scale*a.Difference,b.Difference,1.0E-10)
            Assert.AreEqual(Math.Abs(scale)*a.StandardError,b.StandardError,1.0E-10)
            Assert.AreEqual(a.AdjustedProbability.Value,b.AdjustedProbability.Value,1.0E-10)
            Assert.AreEqual(If(scale>0,scale*a.Lower,scale*a.Upper),b.Lower,1.0E-10)
        Next
        Dim reversed=Dunnett.Analyze(groups,"t")
        Assert.IsTrue(reversed.Available,reversed.Diagnostic)
        Assert.AreEqual(-original.Comparisons(0).Difference,reversed.Comparisons(0).Difference)
        Assert.AreEqual(original.Comparisons(0).AdjustedProbability.Value,reversed.Comparisons(0).AdjustedProbability.Value,1.0E-14)
    End Sub
    <TestMethod>
    Public Sub ProbabilityPermutationScaleMatrixAndInvalidDomains()
        Dim p=Dunnett.Tail(3,{5,6,7},4,18), permuted=Dunnett.Tail(3,{7,5,6},4,18)
        Assert.IsTrue(p.Available,p.Diagnostic) : Assert.IsTrue(permuted.Available,permuted.Diagnostic)
        Assert.AreEqual(p.Value,permuted.Value,1.0E-12)
        For Each alpha In {0.0,1.0,Double.NaN,Double.PositiveInfinity,0.0000001}
            Assert.IsFalse(Dunnett.Analyze(WorkedGroups(),"c",alpha).Available)
        Next
        Assert.IsFalse(Dunnett.Tail(Double.NaN,{2,2},2,5).Available)
        Assert.IsFalse(Dunnett.Tail(2,{0,2},2,5).Available)
        Assert.IsFalse(Dunnett.Tail(2,{2,2},2,0).Available)
        Assert.IsFalse(Dunnett.Tail(2,{2,2},2,Double.PositiveInfinity).Available)
        Dim balanced=Dunnett.Analyze({New DunnettGroup("c","C",2,0,1),New DunnettGroup("t","T",2,1,1)},"c")
        Dim matrix=balanced.Correlation : matrix(0,0)=99
        Assert.AreEqual(1.0,balanced.Correlation(0,0))
    End Sub
End Class
