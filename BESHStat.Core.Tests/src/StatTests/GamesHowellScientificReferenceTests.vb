Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.parametric

<TestClass, DoNotParallelize>
Public Class GamesHowellScientificReferenceTests
    Private Shared ReadOnly Invariant As CultureInfo = CultureInfo.InvariantCulture
    Private Shared ReadOnly Tab As Char = Convert.ToChar(9)

    Private Shared Function Fixture(name As String) As String
        Return Path.Combine(AppContext.BaseDirectory, "TestData", "GamesHowellReferences", name)
    End Function

    Private Shared Function VisibleData() As Double()()
        Dim names As New List(Of String)(), groups As New List(Of List(Of Double))()
        Dim lines = File.ReadAllLines(Fixture("visible-long.tsv"))
        For row As Integer = 1 To lines.Length - 1
            If lines(row).Length = 0 Then Continue For
            Dim cells = lines(row).Split(Tab), index = names.IndexOf(cells(0))
            If index < 0 Then
                index = names.Count : names.Add(cells(0)) : groups.Add(New List(Of Double)())
            End If
            groups(index).Add(Double.Parse(cells(1), Invariant))
        Next
        CollectionAssert.AreEqual(New String() {"41F", "49E", "66D", "93C", "1A", "7D"}, names.ToArray())
        Dim result(groups.Count - 1)() As Double
        For i As Integer = 0 To groups.Count - 1
            result(i) = groups(i).ToArray()
        Next
        Return result
    End Function

    Private Shared Function Bits(data As Double()()) As Long()
        Dim result As New List(Of Long)()
        For Each group As Double() In data
            result.Add(group.Length)
            For Each value As Double In group
                result.Add(BitConverter.DoubleToInt64Bits(value))
            Next
        Next
        Return result.ToArray()
    End Function

    Private Shared Sub Close(expected As Double, actual As Double, tolerance As Double, field As String)
        Assert.IsFalse(Double.IsNaN(actual) OrElse Double.IsInfinity(actual), field)
        Assert.AreEqual(expected, actual, tolerance, field)
    End Sub

    <DataTestMethod, DataRow(0.05), DataRow(0.03)>
    Public Sub VisibleUnequalFamily_AllPairsMatchIndependentPositiveLaw(alpha As Double)
        Dim data = VisibleData(), original = Bits(data)
        Dim packet = GamesHowellBounded.Compute(data, alpha)
        Assert.AreEqual(15, packet.Pairs.Count)
        Assert.IsTrue(packet.Evaluations > 0, "The optimized default still accounts for executed numerical work; original-reference work is checked separately.")
        Assert.AreEqual(15000000, packet.Evaluations + packet.RemainingWork)
        Assert.IsTrue(packet.RemainingWork >= 0)
        CollectionAssert.AreEqual(original, Bits(data), "The input must retain its exact bits and order.")

        Dim lines = File.ReadAllLines(Fixture("visible-pairs.tsv")), matched As Integer = 0
        For row As Integer = 1 To lines.Length - 1
            Dim c = lines(row).Split(Tab)
            If Double.Parse(c(0), Invariant) <> alpha Then Continue For
            Dim actual = packet.Pairs(matched), i = Integer.Parse(c(1), Invariant), j = Integer.Parse(c(2), Invariant)
            Dim difference = Double.Parse(c(5), Invariant), se = Double.Parse(c(6), Invariant)
            Dim q = Double.Parse(c(7), Invariant), df = Double.Parse(c(8), Invariant)
            Dim p = Double.Parse(c(9), Invariant), critical = Double.Parse(c(10), Invariant)
            Dim lower = Double.Parse(c(11), Invariant), upper = Double.Parse(c(12), Invariant)
            Dim referenceError = Double.Parse(c(13), Invariant)
            Dim name = c(3) & "/" & c(4)
            Assert.AreEqual(i, actual.I, name) : Assert.AreEqual(j, actual.J, name)
            Close(difference, actual.Difference, 0.000000001R, name & " difference")
            Close(se, actual.StandardError, 0.000000001R, name & " SE")
            Close(q, actual.Q, 0.000000001R, name & " q")
            Close(df, actual.DegreesOfFreedom, 0.000000001R, name & " df")
            Assert.IsTrue(referenceError < p * 0.000000025R, name & " independent reference uncertainty")
            Close(p, actual.P, p * 0.0000001R, name & " direct positive survival")
            Dim endpointBudget = Math.Abs(se / Math.Sqrt(2.0R)) * 0.000002R * Math.Abs(critical) +
                0.000000001R * (1.0R + Math.Abs(critical) / Math.Sqrt(2.0R))
            Close(lower, actual.Lower, endpointBudget, name & " lower")
            Close(upper, actual.Upper, endpointBudget, name & " upper")
            Dim recoveredCritical = (actual.Upper - actual.Lower) / (Math.Sqrt(2.0R) * actual.StandardError)
            Close(critical, recoveredCritical, critical * 0.000002R, name & " critical recovered from both endpoints")
            Dim reject = i = 4 AndAlso j = 5
            Assert.AreEqual(reject, actual.P < alpha, name & " adjusted probability decision")
            Assert.AreEqual(reject, actual.Lower > 0.0R OrElse actual.Upper < 0.0R, name & " simultaneous interval decision")
            matched += 1
        Next
        Assert.AreEqual(15, matched)
    End Sub

    <TestMethod>
    Public Sub ExplicitOriginalBudget_StillFailsAtomicallyForVisibleFamily()
        Dim result = Assert.ThrowsException(Of GamesHowellUnavailableException)(
            Sub() GamesHowellBounded.Compute(VisibleData(), 0.05R, 8000000))
        Assert.AreEqual(GamesHowellUnavailableReason.FamilyWorkLimit, result.Reason)
        Assert.AreEqual(8000000, result.WorkLimit)
        Assert.IsTrue(result.WorkUsed <= result.WorkLimit AndAlso result.WorkUsed > result.WorkLimit - 32)
        Assert.IsTrue(result.PairI >= 0 AndAlso result.PairJ > result.PairI)
        Assert.AreEqual("GAMES_HOWELL_FAMILY_WORK_LIMIT", result.DiagnosticCode)
    End Sub

    <DataTestMethod, DataRow(0.05), DataRow(0.03)>
    Public Sub TwoGroupTinyPositiveTail_MatchesExactStudentReference(alpha As Double)
        ' Independently computed with R 4.5.1: 2*pt(q/sqrt(2),4,lower.tail=FALSE).
        Dim data As Double()() = {New Double() {-1.0R, 0.0R, 1.0R}, New Double() {1048575.0R, 1048576.0R, 1048577.0R}}
        Dim result = GamesHowellBounded.Compute(data, alpha)
        Assert.AreEqual(1, result.Pairs.Count)
        Dim pair = result.Pairs(0), expected = 2.2058149667991579E-24R
        Close(4.0R, pair.DegreesOfFreedom, 0.000000001R, "Student df")
        Assert.IsTrue(pair.P > 0.0R)
        Close(expected, pair.P, expected * 0.0000001R, "Direct tiny survival without absolute floor")
        Assert.IsTrue(pair.Upper < 0.0R)
    End Sub

    <TestMethod>
    Public Sub SmallFamily_DefaultAndExplicitAllowancePreserveScientificBits()
        Dim data As Double()() = {New Double() {1.0R, 2.0R, 3.0R}, New Double() {2.0R, 3.0R, 4.0R}}
        Dim normal = GamesHowellBounded.Compute(data, 0.05R), original = GamesHowellBounded.Compute(data, 0.05R, 8000000)
        Assert.AreEqual(8000000, normal.Evaluations + normal.RemainingWork)
        Assert.AreEqual(original.Evaluations, normal.Evaluations)
        Dim a = normal.Pairs(0), b = original.Pairs(0)
        CollectionAssert.AreEqual(Bits(New Double()() {New Double() {a.Difference, a.StandardError, a.Q, a.DegreesOfFreedom, a.P, a.Lower, a.Upper}}),
                                  Bits(New Double()() {New Double() {b.Difference, b.StandardError, b.Q, b.DegreesOfFreedom, b.P, b.Lower, b.Upper}}))
    End Sub

    <TestMethod>
    Public Sub ExplicitRestrictiveAndInvalidBudgetsRemainEffective()
        Dim data = VisibleData()
        Dim result = Assert.ThrowsException(Of GamesHowellUnavailableException)(Sub() GamesHowellBounded.Compute(data, 0.05R, 32))
        Assert.AreEqual(GamesHowellUnavailableReason.FamilyWorkLimit, result.Reason)
        Assert.AreEqual(32, result.WorkLimit)
        Assert.IsTrue(result.WorkUsed <= 32)
        For Each invalid As Integer In New Integer() {0, 31, 8000001, 32000000}
            Assert.ThrowsException(Of ArgumentException)(Sub() GamesHowellBounded.Compute(data, 0.05R, invalid))
        Next
    End Sub

    <TestMethod>
    Public Sub CancellationBeforeAndDuringNumericalWork_RemainsAnException()
        Dim previous = CoreServices.Regression.CancellationRequested
        Try
            CoreServices.Regression.CancellationRequested = Function() True
            Assert.ThrowsException(Of OperationCanceledException)(Sub() GamesHowellBounded.Compute(VisibleData(), 0.05R))
            Dim checks As Integer = 0
            CoreServices.Regression.CancellationRequested = Function()
                                                                 checks += 1
                                                                 Return checks >= 20
                                                             End Function
            Assert.ThrowsException(Of OperationCanceledException)(Sub() GamesHowellBounded.Compute(VisibleData(), 0.05R))
            Assert.IsTrue(checks >= 20)
        Finally
            CoreServices.Regression.CancellationRequested = previous
        End Try
    End Sub

    <TestMethod>
    Public Sub InputAndProbabilityDomains_AreNotBroadened()
        Dim data As Double()() = {New Double() {1.0R, 2.0R}, New Double() {2.0R, 3.0R}}
        For Each alpha As Double In New Double() {0.0R, 1.0R, Double.NaN, Double.PositiveInfinity}
            Assert.ThrowsException(Of ArgumentException)(Sub() GamesHowellBounded.Compute(data, alpha))
        Next
        Assert.ThrowsException(Of ArgumentException)(Sub() GamesHowellBounded.Compute(Nothing, 0.05R))
        Assert.ThrowsException(Of ArgumentException)(Sub() GamesHowellBounded.Compute(New Double()() {New Double() {1.0R}, New Double() {2.0R, 3.0R}}, 0.05R))
        Assert.ThrowsException(Of ArgumentException)(Sub() GamesHowellBounded.Compute(New Double()() {New Double() {1.0R, Double.NaN}, New Double() {2.0R, 3.0R}}, 0.05R))
        For Each df As Double In New Double() {0.999R, 10000.001R, Double.NaN}
            Dim work As Integer = 8000000, value = GamesHowellBounded.Survival(2.0R, 6, df, work)
            Assert.IsFalse(value.Available) : Assert.IsTrue(Double.IsNaN(value.Value))
        Next
        For Each groups As Integer In New Integer() {1, 33}
            Dim work As Integer = 8000000, value = GamesHowellBounded.Survival(2.0R, groups, 4.0R, work)
            Assert.IsFalse(value.Available) : Assert.IsTrue(Double.IsNaN(value.Value))
        Next
    End Sub

    <TestMethod>
    Public Sub DegenerateVariance_HasTypedUnavailableDiagnostic()
        Dim data As Double()() = {New Double() {1.0R, 1.0R}, New Double() {2.0R, 2.0R}}
        Dim result = Assert.ThrowsException(Of GamesHowellUnavailableException)(Sub() GamesHowellBounded.Compute(data, 0.05R))
        Assert.AreEqual(GamesHowellUnavailableReason.DegenerateVariance, result.Reason)
        Assert.AreEqual("GAMES_HOWELL_DEGENERATE_VARIANCE", result.DiagnosticCode)
    End Sub
End Class
