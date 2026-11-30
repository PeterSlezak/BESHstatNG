Option Strict On
Option Explicit On
Imports BESHStatNG.Core

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports BESHStatNG.Core.survival
Imports BESHStatNG.Core.AppInfrastructure
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class LogRankRiskSetCorrectionTests
    Private Shared Function Records(times As Double(), events As Integer(), Optional strata As Integer() = Nothing) As List(Of SurvivalRecord)
        Dim result As New List(Of SurvivalRecord)()
        For i As Integer = 0 To times.Length - 1
            Dim group As Integer = i Mod 2
            Dim stratum As String = If(strata Is Nothing, "1", strata(i).ToString(CultureInfo.InvariantCulture))
            result.Add(New SurvivalRecord With {.Time = times(i), .Censorship = events(i), .Group = group,
                       .strGroup = If(group = 0, "A", "B"), .Stratum = stratum, .strStratum = stratum, .Index = i + 1})
        Next
        Return result
    End Function

    <TestInitialize>
    Public Sub Initialize()
        CoreServices.Logger = New NullLogger()
        CoreServices.UserMessages = New NullUserMessageService()
    End Sub

    <DataTestMethod>
    <DataRow("", 1.0)>
    <DataRow("sk-SK", 1.0)>
    <DataRow("", 0.5)>
    <DataRow("sk-SK", 0.5)>
    Public Sub EarliestCensorUsesPreEventRiskSet(culture As String, censorTime As Double)
        Dim previous As CultureInfo = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim records = LogRankRiskSetCorrectionTests.Records({censorTime, 1.0, 2.0, 3.0, 4.0, 4.0}, {0, 1, 1, 1, 0, 1})
            Dim result = New Survival_KM_LR(records).WeightedLogRankTest("logrank")
            Assert.IsNotNull(result)
            ' Direct two-group hypergeometric sums; censor strictly before event is omitted.
            Dim expectedChi As Double = If(censorTime = 1.0, 5.0 / 7.0, 242.0 / 433.0)
            Assert.AreEqual(expectedChi, result.TestStatistics1, 0.000000000002)
            Assert.IsTrue(result.Pvalue > 0.0 AndAlso result.Pvalue < 1.0)
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <TestMethod>
    Public Sub SeveralIdenticalStrataAddIndependentScoresAndCovariance()
        Dim records = LogRankRiskSetCorrectionTests.Records({1.0, 1.0, 2.0, 3.0, 4.0, 4.0,
                                                           1.0, 1.0, 2.0, 3.0, 4.0, 4.0,
                                                           1.0, 1.0, 2.0, 3.0, 4.0, 4.0},
                                                          {0, 1, 1, 1, 0, 1, 0, 1, 1, 1, 0, 1, 0, 1, 1, 1, 0, 1},
                                                          {1, 1, 1, 1, 1, 1, 2, 2, 2, 2, 2, 2, 3, 3, 3, 3, 3, 3})
        Dim result = New Survival_KM_LR(records).WeightedLogRankTest("logrank")
        Assert.AreEqual(15.0 / 7.0, result.TestStatistics1, 0.000000000005)
    End Sub

    <DataTestMethod>
    <DataRow(False)>
    <DataRow(True)>
    Public Sub ExistingAllCensoredGroupAvailabilityIsRetained(allCensored As Boolean)
        Dim events As Integer() = If(allCensored, New Integer() {0, 0, 0, 0}, New Integer() {0, 1, 0, 1})
        Dim records = LogRankRiskSetCorrectionTests.Records({1.0, 1.0, 2.0, 3.0}, events)
        Assert.IsNull(New Survival_KM_LR(records).WeightedLogRankTest("logrank"))
    End Sub
End Class
