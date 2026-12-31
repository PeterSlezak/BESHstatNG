Option Explicit On
Option Strict On

Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.nonparametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class KruskalWallisPostHocTests
    Private Const StatisticTolerance As Double = 1.0E-11
    Private Const PooledProbabilityTolerance As Double = 1.0E-10
    Private Const DscfProbabilityTolerance As Double = 1.0E-8
    Private Const SmallTailRelativeTolerance As Double = 1.0E-8

    Public Property TestContext As TestContext
    Private _statError, _pooledError, _dscfError, _relativeError As Double

    <TestCleanup>
    Public Sub WriteErrors()
        TestContext.WriteLine(FormattableString.Invariant(
            $"Maximum errors: statistic {_statError:R}, pooled probability {_pooledError:R}, DSCF {_dscfError:R}, small-tail relative {_relativeError:R}"))
    End Sub

    <TestMethod>
    Public Sub TiedControlKeepsSeparateOmnibusProbabilitiesAndCorrectedGate()
        Dim test = Model({New Double() {1, 2, 2}, New Double() {2, 3, 4}, New Double() {4, 4, 5}})
        Dim omnibus = test.compute()
        CheckOmnibus(omnibus, 5.688888888888889, 6.095238095238096, 0.05816657252767598, 0.047471818078844374)
        Dim dunn = test.Compare(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dunn, KruskalWallisAdjustment.Holm), 0.05)
        Dim conover = test.Compare(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.ConoverIman), 0.05)
        Dim dscf = test.Compare(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dscf), 0.05)
        CheckOrder(dunn, 3)
        CheckOrder(conover, 3)
        CheckOrder(dscf, 3)
        Assert.AreEqual(6, conover.ResidualDegreesOfFreedom.Value)

        Dim dunnZ = {-1.2344267996967353, -2.468853599393471, -1.2344267996967355}
        Dim dunnRaw = {0.21704390775694227, 0.013554666064815512, 0.21704390775694193}
        Dim dunnHolm = {0.43408781551388387, 0.040663998194446535, 0.43408781551388387}
        Dim conoverT = {-2.1908902300206647, -4.38178046004133, -2.190890230020665}
        Dim conoverRaw = {0.07098765432098758, 0.004659214943993925, 0.07098765432098755}
        Dim conoverHolm = {0.1419753086419751, 0.013977644831981774, 0.1419753086419751}
        Dim q = {2.295390425243835, 2.860387767736777, 2.295390425243835}
        Dim simultaneous = {0.23583840232460085, 0.1067833473597867, 0.23583840232460085}
        For i As Integer = 0 To 2
            CheckPooled(dunn.Pairs(i), dunnZ(i), dunnRaw(i), dunnHolm(i), i = 1)
            CheckPooled(conover.Pairs(i), conoverT(i), conoverRaw(i), conoverHolm(i), i = 1)
            CheckDscf(dscf.Pairs(i), q(i), simultaneous(i), False)
        Next
        Assert.AreEqual(dunn.Pairs(0).RawProbability, dunn.Pairs(2).RawProbability)
        Assert.AreEqual(dunn.Pairs(0).FamilyProbability, dunn.Pairs(2).FamilyProbability)
        Dim protectedMethod As New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.ConoverIman)
        Assert.IsNull(test.Compare(protectedMethod, omnibus.Pvalue2).FamilyReason)
        Dim closed = test.Compare(protectedMethod, 0.01)
        Assert.AreEqual(0, closed.Pairs.Count)
        StringAssert.Contains(closed.FamilyReason, "greater than alpha")
        Assert.AreEqual(3, test.Compare(dscf.Options, 0.01).Pairs.Count)

        ' From the independent pooled residual sum of squares 40/3 with six residual df.
        CheckStatistic(1.217161238900369, conover.Pairs(1).StandardError.Value)
        CheckStatistic(-16.0 / 3.0, dunn.Pairs(1).RankDifference)
        CheckStatistic(-3.0, dscf.Pairs(1).RankDifference)
        CheckStatistic(-2.0225995873897262, dscf.Pairs(1).Statistic.Value)
        Dim legacy = test.MCP()
        Assert.AreEqual(4, legacy.GetLength(1))
        Assert.AreEqual("A vs C", legacy(1, 0))
        CheckStatistic(-dunnZ(1), CDbl(legacy(1, 2)))
        CheckPooledProbability(dunnHolm(1), CDbl(legacy(1, 3)))
    End Sub

    <TestMethod>
    Public Sub UnequalTiedControlMatchesAllPairsAndHolmChangesDecision()
        Dim test = Model({New Double() {1, 1, 2, 2, 3}, New Double() {2, 3, 3, 4},
                          New Double() {4, 5, 6, 6, 7, 9}, New Double() {7, 8, 8, 9, 10}})
        CheckOmnibus(test.compute(), 15.86011904761905, 16.0288437183384, 0.0012113744818626657, 0.001118647562292249)
        Dim dunn = test.Compare(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dunn, KruskalWallisAdjustment.Holm), 0.05)
        Dim conover = test.Compare(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.ConoverIman), 0.05)
        Dim dscf = test.Compare(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dscf), 0.05)
        Dim dunnBonf = test.Compare(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dunn), 0.05)
        Dim conoverBonf = test.Compare(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.ConoverIman, KruskalWallisAdjustment.Bonferroni), 0.05)
        CheckOrder(dunn, 4)
        CheckOrder(conover, 4)
        CheckOrder(dscf, 4)
        Assert.AreEqual(16, conover.ResidualDegreesOfFreedom.Value)

        Dim reference As Double(,) = {
            {-0.8296003012970715, 0.40676480637516055, 0.4959807814223609, -1.9251569627367144, 0.0721752535748995, 0.0721752535748995, 2.52126094578819, 0.28157990043375913},
            {-2.6612713247645385, 0.0077846198954811124, 0.03892309947740556, -6.175702941032788, 0.000013316235288228033, 0.00006658117644114016, 3.899663225445167, 0.029719138712272948},
            {-3.654035534021334, 0.00025815051708684205, 0.0015489031025210523, -8.479495414128984, 0.0000002585079976424154, 0.0000015510479858544923, 3.72677996249965, 0.041838273140683085},
            {-1.6343478694757676, 0.10218582764672621, 0.3065574829401786, -3.7926410773186348, 0.0015973422283432263, 0.004792026685029679, 3.4993385618385613, 0.06395248254157228},
            {-2.6154574384403855, 0.00891080260760169, 0.03892309947740556, -6.069387981757733, 0.00001625092647587975, 0.00006658117644114016, 3.493335058437492, 0.06464706741163553},
            {-1.1552443184830241, 0.24799039071118045, 0.4959807814223609, -2.680841171239188, 0.016402706109187908, 0.032805412218375817, 2.866365186558763, 0.17805448232708862}
        }
        For i As Integer = 0 To 5
            CheckPooled(dunn.Pairs(i), reference(i, 0), reference(i, 1), reference(i, 2), reference(i, 2) <= 0.05)
            CheckPooled(conover.Pairs(i), reference(i, 3), reference(i, 4), reference(i, 5), reference(i, 5) <= 0.05)
            CheckDscf(dscf.Pairs(i), reference(i, 6), reference(i, 7), reference(i, 7) <= 0.05)
            CheckPooledProbability(Math.Min(1.0, reference(i, 1) * 6), dunnBonf.Pairs(i).FamilyProbability.Value)
            CheckPooledProbability(Math.Min(1.0, reference(i, 4) * 6), conoverBonf.Pairs(i).FamilyProbability.Value)
        Next
        Assert.AreEqual(dunn.Pairs(1).FamilyProbability, dunn.Pairs(4).FamilyProbability)
        Assert.AreEqual(dunn.Pairs(0).FamilyProbability, dunn.Pairs(5).FamilyProbability)
        Assert.IsFalse(dunnBonf.Pairs(4).Reject.Value)
        Assert.IsTrue(dunn.Pairs(4).Reject.Value)
        Dim boundary = dunn.Pairs(4).FamilyProbability.Value
        Assert.IsTrue(test.Compare(dunn.Options, boundary).Pairs(4).Reject.Value)
        Assert.IsFalse(test.Compare(dunn.Options, Math.BitDecrement(boundary)).Pairs(4).Reject.Value)
    End Sub

    <DataTestMethod>
    <DataRow(True, 7.2, 0.02732372244729252)>
    <DataRow(False, 7.0, 0.0301973834223185)>
    Public Sub UntiedRankInvarianceAndGroupOrder(balanced As Boolean, h As Double, p As Double)
        Dim groups As Double()() = If(balanced, {New Double() {1, 2, 3}, New Double() {4, 5, 6}, New Double() {7, 8, 9}},
                                      {New Double() {1, 2}, New Double() {3, 4, 5}, New Double() {6, 7, 8, 9}})
        Dim original = groups.Select(Function(values) values.ToArray()).ToArray()
        Dim test = Model(groups)
        CheckOmnibus(test.compute(), h, h, p, p)

        For Each method In {KruskalWallisPostHocMethod.Dunn, KruskalWallisPostHocMethod.ConoverIman, KruskalWallisPostHocMethod.Dscf}
            Dim options As New KruskalWallisPostHocOptions(method)
            Dim baseline = test.Compare(options, 0.05)
            Dim increasing = Model(groups.Select(Function(values) values.Select(Function(v) v * v + 1).Reverse().ToArray()).ToArray()).Compare(options, 0.05)
            Dim reflected = Model(groups.Select(Function(values) values.Select(Function(v) -v).ToArray()).ToArray()).Compare(options, 0.05)
            Dim reordered = Model({groups(2), groups(1), groups(0)}).Compare(options, 0.05)
            For i As Integer = 0 To 2
                Dim pair = baseline.Pairs(i)
                CheckStatistic(pair.Statistic.Value, increasing.Pairs(i).Statistic.Value)
                CheckStatistic(-pair.Statistic.Value, reflected.Pairs(i).Statistic.Value)
                CheckStatistic(-pair.Statistic.Value, reordered.Pairs(2 - i).Statistic.Value)
                CheckPooledProbability(pair.FamilyProbability.Value, increasing.Pairs(i).FamilyProbability.Value)
                CheckPooledProbability(pair.FamilyProbability.Value, reflected.Pairs(i).FamilyProbability.Value)
                CheckPooledProbability(pair.FamilyProbability.Value, reordered.Pairs(2 - i).FamilyProbability.Value)
            Next
        Next
        For i As Integer = 0 To groups.Length - 1
            CollectionAssert.AreEqual(original(i), groups(i))
        Next
    End Sub

    <TestMethod>
    Public Sub EqualMeanRanksAndDegenerateGroupsKeepHonestAvailability()
        Dim zero = Model({New Double() {1, 5}, New Double() {2, 4}, New Double() {3}})
        Dim omnibus = zero.compute()
        CheckOmnibus(omnibus, 0, 0, 1, 1)
        For Each method In {KruskalWallisPostHocMethod.Dunn, KruskalWallisPostHocMethod.Dscf}
            Dim comparisons = zero.Compare(New KruskalWallisPostHocOptions(method), 0.05)
            Assert.AreEqual(3, comparisons.Pairs.Count)
            For Each pair In comparisons.Pairs
                Assert.AreEqual(0.0, pair.Statistic.Value)
                Assert.AreEqual(1.0, pair.FamilyProbability.Value)
                Assert.IsFalse(pair.Reject.Value)
            Next
        Next
        StringAssert.Contains(zero.Compare(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.ConoverIman), 0.05).FamilyReason, "greater than alpha")

        Dim constant = Model({New Double() {7}, New Double() {7, 7}, New Double() {7, 7, 7}})
        omnibus = constant.compute()
        Assert.AreEqual(0.0, omnibus.TestStatistics1)
        Assert.AreEqual(1.0, omnibus.Pvalue)
        Assert.IsTrue(Double.IsNaN(omnibus.TestStatistics2))
        Assert.IsTrue(Double.IsNaN(omnibus.Pvalue2))
        StringAssert.Contains(constant.Compare(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.ConoverIman), 0.05).FamilyReason, "undefined")
        For Each method In {KruskalWallisPostHocMethod.Dunn, KruskalWallisPostHocMethod.Dscf}
            Dim missing = constant.Compare(New KruskalWallisPostHocOptions(method), 0.05)
            Assert.AreEqual(3, missing.Pairs.Count)
            For Each pair In missing.Pairs
                Assert.IsFalse(pair.FamilyProbability.HasValue)
                Assert.IsFalse(pair.Reject.HasValue)
                Assert.IsNotNull(pair.UnavailableReason)
            Next
        Next
        Dim distinct = Model({New Double() {1, 1, 1, 1}, New Double() {2, 2, 2, 2}, New Double() {3, 3, 3, 3}})
        StringAssert.Contains(distinct.Compare(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.ConoverIman), 0.05).FamilyReason, "zero residual variance")

        Dim singleton = Model({New Double() {1}, New Double() {2}, New Double() {3}})
        StringAssert.Contains(singleton.Compare(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.ConoverIman), 0.9).FamilyReason, "degrees of freedom")
        Dim partialFamily = Model({New Double() {0, 0}, New Double() {0, 0}, New Double() {1, 2}})
        Dim dscf = partialFamily.Compare(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dscf), 0.05)
        CheckOrder(dscf, 3)
        StringAssert.Contains(dscf.Pairs(0).UnavailableReason, "zero rank variance")
        Assert.IsFalse(dscf.Pairs(0).FamilyProbability.HasValue)
        CheckDscf(dscf.Pairs(1), 2.3094010767585034, 0.23172497322995, False)
        Assert.AreEqual(dscf.Pairs(1).FamilyProbability, dscf.Pairs(2).FamilyProbability)
    End Sub

    <TestMethod>
    Public Sub TwoGroupLegacyAndEnhancedDunnRetainRepresentableExtremeTails()
        Dim test = Model({Enumerable.Range(0, 100).Select(Function(i) CDbl(i)).ToArray(),
                          Enumerable.Range(100, 100).Select(Function(i) CDbl(i)).ToArray()})
        Dim omnibus = test.compute()
        CheckStatistic(149.25373134328356, omnibus.TestStatistics1)
        CheckStatistic(149.25373134328356, omnibus.TestStatistics2)
        CheckSmallTail(2.523939423990366E-34, omnibus.Pvalue)
        CheckSmallTail(2.523939423990366E-34, omnibus.Pvalue2)
        For Each adjustment In {KruskalWallisAdjustment.Holm, KruskalWallisAdjustment.Bonferroni}
            Dim family = test.Compare(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dunn, adjustment), 0.05)
            CheckOrder(family, 2)
            CheckSmallTail(2.5239394239903128E-34, family.Pairs(0).RawProbability.Value)
            Assert.AreEqual(family.Pairs(0).RawProbability, family.Pairs(0).FamilyProbability)
            Assert.IsTrue(family.Pairs(0).Reject.Value)
        Next
        CheckSmallTail(2.5239394239903128E-34, CDbl(test.MCP()(0, 3)))
        For Each method In {KruskalWallisPostHocMethod.ConoverIman, KruskalWallisPostHocMethod.Dscf}
            StringAssert.Contains(test.Compare(New KruskalWallisPostHocOptions(method), 0.05).FamilyReason, "three admitted groups")
        Next
        Assert.AreEqual(0, test.Compare(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.None), 0.05).Pairs.Count)
    End Sub

    <TestMethod>
    Public Sub StudentAndStudentizedRangeRetainSmallNonzeroTails()
        Dim conover = Model(ThreeSeparatedGroups(30)).Compare(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.ConoverIman), 0.05)
        CheckStatistic(-26.396480703843594, conover.Pairs(1).Statistic.Value)
        CheckSmallTail(2.6770436789492665E-43, conover.Pairs(1).RawProbability.Value)
        Dim dscf = Model(ThreeSeparatedGroups(40)).Compare(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dscf), 0.05)
        CheckStatistic(10.886621079036347, dscf.Pairs(1).RangeStatistic.Value)
        ' Direct defining survival integral; the SciPy subtraction route differs here.
        CheckSmallTail(4.1462275091900385E-14, dscf.Pairs(1).FamilyProbability.Value)
    End Sub

    <DataTestMethod>
    <DataRow(46340, 0.00006473748948015796, 1.0, 0.9935803211541144, 0.31731050786291115)>
    <DataRow(46341, 0.0000647332986883376, 0.9999568426049804, 0.9935805289424662, 0.31732095091439994)>
    Public Sub LargePooledTiesDoNotOverflowOrLoseVariance(n As Integer, h As Double, hc As Double, p As Double, pc As Double)
        Dim first(n \ 2 - 1) As Double
        Dim second(n - first.Length - 1) As Double
        second(second.Length - 1) = 1
        Dim test = Model({first, second})
        CheckOmnibus(test.compute(), h, hc, p, pc)
        CheckPooledProbability(pc, CDbl(test.MCP()(0, 3)))
    End Sub

    <TestMethod>
    Public Sub PairCapacityIsCheckedWithWidenedArithmetic()
        Const groupCount As Integer = 65537
        Dim groups = Enumerable.Range(0, groupCount).Select(Function(i) New Double() {i}).ToArray()
        Dim test = Model(groups)
        Dim result = test.Compare(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dunn), 0.05)
        Assert.AreEqual(CLng(groupCount) * (groupCount - 1) \ 2, result.FamilySize)
        Assert.AreEqual(0, result.Pairs.Count)
        StringAssert.Contains(result.FamilyReason, "computation limit")
        Assert.ThrowsException(Of ArgumentException)(Sub() test.MCP())
    End Sub

    <TestMethod>
    Public Sub CancellationAndInvalidOptionValuesNeverFallBack()
        Dim test = Model(ThreeSeparatedGroups(4))
        Using cancellation As New CancellationTokenSource
            cancellation.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(Sub() test.compute(cancellation.Token))
            test.compute()
            For Each method In {KruskalWallisPostHocMethod.Dunn, KruskalWallisPostHocMethod.ConoverIman, KruskalWallisPostHocMethod.Dscf}
                Assert.ThrowsException(Of OperationCanceledException)(
                    Sub() test.Compare(New KruskalWallisPostHocOptions(method), 0.05, cancellation.Token))
            Next
        End Using
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() Assert.IsNotNull(New KruskalWallisPostHocOptions(CType(99, KruskalWallisPostHocMethod))))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(
            Sub() Assert.IsNotNull(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dunn, CType(99, KruskalWallisAdjustment))))
        Assert.ThrowsException(Of ArgumentException)(
            Sub() Assert.IsNotNull(New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dscf, KruskalWallisAdjustment.Holm)))
    End Sub

    <DataTestMethod>
    <DataRow(KruskalWallisPostHocMethod.Dunn, 800, 5.944198507010142E-118, -1070.2811792801269)>
    <DataRow(KruskalWallisPostHocMethod.ConoverIman, 300, 3.333502942624041E-216, -989.0264986758072)>
    Public Sub UnderflowingExtremePairKeepsCompleteAdjustedFamily(method As KruskalWallisPostHocMethod, n As Integer, adjacent As Double, extremeLog As Double)
        Dim test = Model(ThreeSeparatedGroups(n))
        For Each adjustment In {KruskalWallisAdjustment.Bonferroni, KruskalWallisAdjustment.Holm}
            Dim family = test.Compare(New KruskalWallisPostHocOptions(method, adjustment), 0.05)
            CheckOrder(family, 3)
            Dim factor = If(adjustment = KruskalWallisAdjustment.Bonferroni, 3, 2)
            For Each i As Integer In {0, 2}
                CheckSmallTail(adjacent, family.Pairs(i).RawProbability.Value)
                CheckSmallTail(factor * adjacent, family.Pairs(i).FamilyProbability.Value)
                Assert.IsTrue(family.Pairs(i).Reject.Value)
            Next
            Assert.IsFalse(family.Pairs(1).RawProbability.HasValue)
            Assert.AreEqual(extremeLog, family.Pairs(1).RawLogProbability.Value, 1.0E-9)
            Assert.AreEqual(extremeLog + Math.Log(3), family.Pairs(1).FamilyLogProbability.Value, 1.0E-9)
            Assert.IsTrue(family.Pairs(1).Reject.Value)
        Next
    End Sub

    <DataTestMethod>
    <DataRow(KruskalWallisAdjustment.Bonferroni)>
    <DataRow(KruskalWallisAdjustment.Holm)>
    Public Sub AdjustmentRecoversSubnormalAndKeepsEqualTailsUnderPermutation(adjustment As KruskalWallisAdjustment)
        Dim groups = {Enumerable.Repeat(0.0, 495).ToArray(), Enumerable.Repeat(1.0, 495).ToArray(), Enumerable.Repeat(2.0, 495).ToArray()}
        Dim options As New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dunn, adjustment)
        Dim original = Model(groups).Compare(options, Double.Epsilon)
        Dim permuted = Model({groups(1), groups(2), groups(0)}).Compare(options, Double.Epsilon)
        Dim extreme = original.Pairs(1)
        Assert.IsFalse(extreme.RawProbability.HasValue)
        Assert.AreEqual(-745.877712287512, extreme.RawLogProbability.Value, 1.0E-10)
        Assert.AreEqual(Double.Epsilon, extreme.FamilyProbability.Value)
        Assert.IsTrue(extreme.Reject.Value)
        Assert.IsFalse(original.Pairs(0).Reject.Value)
        Assert.IsFalse(original.Pairs(2).Reject.Value)
        Assert.AreEqual(original.Pairs(0).FamilyLogProbability, original.Pairs(2).FamilyLogProbability)
        Assert.AreEqual(extreme.FamilyLogProbability, permuted.Pairs(2).FamilyLogProbability)
        Assert.AreEqual(-extreme.Statistic.Value, permuted.Pairs(2).Statistic.Value)
        Dim control = Model({groups(0), groups(0), groups(0)}).Compare(options, 0.05)
        Assert.IsTrue(control.Pairs.All(Function(pair) Not pair.RawLogProbability.HasValue AndAlso Not pair.Reject.HasValue))
    End Sub

    Private Shared Function ThreeSeparatedGroups(size As Integer) As Double()()
        Return Enumerable.Range(0, 3).Select(Function(g) Enumerable.Range(g * size, size).Select(Function(i) CDbl(i)).ToArray()).ToArray()
    End Function

    Private Shared Function Model(groups As Double()()) As KruskallWalis
        Dim names = If(groups.Length <= 4, {"A", "B", "C", "D"}.Take(groups.Length).ToArray(),
                       Enumerable.Range(1, groups.Length).Select(Function(i) i.ToString()).ToArray())
        Return New KruskallWalis(groups, names)
    End Function

    Private Shared Sub CheckOrder(result As KruskalWallisPostHocResult, k As Integer)
        Assert.IsNull(result.FamilyReason)
        Assert.AreEqual(CLng(k) * (k - 1) \ 2, result.FamilySize)
        Assert.AreEqual(CInt(result.FamilySize), result.Pairs.Count)
        Dim index As Integer = 0
        For first As Integer = 0 To k - 2
            For second As Integer = first + 1 To k - 1
                Assert.AreEqual(first, result.Pairs(index).FirstGroup)
                Assert.AreEqual(second, result.Pairs(index).SecondGroup)
                index += 1
            Next
        Next
    End Sub

    Private Sub CheckOmnibus(result As BESHStatNG.Core.TestResult, h As Double, hc As Double, p As Double, pc As Double)
        CheckStatistic(h, result.TestStatistics1)
        CheckStatistic(hc, result.TestStatistics2)
        CheckPooledProbability(p, result.Pvalue)
        CheckPooledProbability(pc, result.Pvalue2)
    End Sub

    Private Sub CheckPooled(pair As KruskalWallisPair, stat As Double, raw As Double, adjusted As Double, reject As Boolean)
        Assert.IsNull(pair.UnavailableReason)
        CheckStatistic(stat, pair.Statistic.Value)
        CheckPooledProbability(raw, pair.RawProbability.Value)
        CheckPooledProbability(adjusted, pair.FamilyProbability.Value)
        Assert.AreEqual(reject, pair.Reject.Value)
    End Sub

    Private Sub CheckDscf(pair As KruskalWallisPair, q As Double, p As Double, reject As Boolean)
        Assert.IsNull(pair.UnavailableReason)
        Assert.IsFalse(pair.RawProbability.HasValue)
        CheckStatistic(q, pair.RangeStatistic.Value)
        Dim probability = pair.FamilyProbability.Value
        _dscfError = Math.Max(_dscfError, Math.Abs(p - probability))
        Assert.AreEqual(p, probability, DscfProbabilityTolerance)
        Assert.AreEqual(reject, pair.Reject.Value)
    End Sub

    Private Sub CheckStatistic(expected As Double, actual As Double)
        _statError = Math.Max(_statError, Math.Abs(expected - actual))
        Assert.AreEqual(expected, actual, StatisticTolerance)
    End Sub

    Private Sub CheckPooledProbability(expected As Double, actual As Double)
        _pooledError = Math.Max(_pooledError, Math.Abs(expected - actual))
        Assert.AreEqual(expected, actual, PooledProbabilityTolerance)
    End Sub

    Private Sub CheckSmallTail(expected As Double, actual As Double)
        Assert.IsTrue(actual > 0.0)
        Dim relativeError = Math.Abs(actual / expected - 1.0)
        _relativeError = Math.Max(_relativeError, relativeError)
        Assert.IsTrue(relativeError <= SmallTailRelativeTolerance, FormattableString.Invariant($"Expected {expected:R}, got {actual:R}"))
    End Sub
End Class
