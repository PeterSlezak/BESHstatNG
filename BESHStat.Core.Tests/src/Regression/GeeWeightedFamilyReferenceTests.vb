Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class GeeWeightedFamilyReferenceTests
    Public Property TestContext As TestContext
    'Independently authored score/root/linear algebra references frozen before
    'candidate comparison. Each row selects a qualified root without discarding
    'the original difficult reference attempts. No product-generated golden.
    'Frozen inputs and script/source hashes are retained in the private field ledger.
    Private Shared Function ParseCsv(value As String) As Double()
        Return value.Split(","c).Select(Function(item) Double.Parse(item, CultureInfo.InvariantCulture)).ToArray()
    End Function

    Private Sub Check(field As String, expected As Double, actual As Double)
        Dim absBudget As Double = 0.0000000001R, relBudget As Double = 0.000000001R
        If field.StartsWith("cov", StringComparison.Ordinal) OrElse field.StartsWith("SE", StringComparison.Ordinal) OrElse field.StartsWith("CI", StringComparison.Ordinal) Then absBudget = 0.0000000002R : relBudget = 0.00000001R
        If field.StartsWith("z", StringComparison.Ordinal) Then absBudget = 0.000000001R : relBudget = 0.00000001R
        If field.StartsWith("pvalue", StringComparison.Ordinal) Then relBudget = 0.00000001R
        Dim errorValue As Double = Math.Abs(expected - actual), allowed As Double = absBudget + relBudget * Math.Abs(expected)
        TestContext.WriteLine("FIELD|{0}|expected={1:R}|actual={2:R}|error={3:R}|budget={4:R}", field, expected, actual, errorValue, allowed)
        Assert.IsTrue(Not Double.IsNaN(actual) AndAlso Not Double.IsInfinity(actual) AndAlso errorValue <= allowed, field & " exceeded its frozen field budget.")
    End Sub

    Private Sub CheckVector(field As String, expected() As Double, actual() As Double)
        Assert.IsNotNull(actual, field) : Assert.AreEqual(expected.Length, actual.Length, field)
        For i As Integer = 0 To expected.Length - 1 : Check(field & "[" & i.ToString(CultureInfo.InvariantCulture) & "]", expected(i), actual(i)) : Next
    End Sub

    <DataTestMethod>
    <DataRow("Gaussian|Identity|power0.5|interceptTrue|Independence|UsePFalse", 0)>
    <DataRow("Gaussian|Identity|power0.5|interceptTrue|Independence|UsePTrue", 1)>
    <DataRow("Gaussian|Identity|power0.5|interceptTrue|Exchangeable|UsePFalse", 2)>
    <DataRow("Gaussian|Identity|power0.5|interceptTrue|Exchangeable|UsePTrue", 3)>
    <DataRow("Gaussian|Identity|power0.5|interceptFalse|Independence|UsePFalse", 4)>
    <DataRow("Gaussian|Identity|power0.5|interceptFalse|Independence|UsePTrue", 5)>
    <DataRow("Gaussian|Identity|power0.5|interceptFalse|Exchangeable|UsePFalse", 6)>
    <DataRow("Gaussian|Identity|power0.5|interceptFalse|Exchangeable|UsePTrue", 7)>
    <DataRow("Gaussian|Log|power0.5|interceptTrue|Independence|UsePFalse", 8)>
    <DataRow("Gaussian|Log|power0.5|interceptTrue|Independence|UsePTrue", 9)>
    <DataRow("Gaussian|Log|power0.5|interceptTrue|Exchangeable|UsePFalse", 10)>
    <DataRow("Gaussian|Log|power0.5|interceptTrue|Exchangeable|UsePTrue", 11)>
    <DataRow("Gaussian|Log|power0.5|interceptFalse|Independence|UsePFalse", 12)>
    <DataRow("Gaussian|Log|power0.5|interceptFalse|Independence|UsePTrue", 13)>
    <DataRow("Gaussian|Log|power0.5|interceptFalse|Exchangeable|UsePFalse", 14)>
    <DataRow("Gaussian|Log|power0.5|interceptFalse|Exchangeable|UsePTrue", 15)>
    <DataRow("Gaussian|Inverse|power0.5|interceptTrue|Independence|UsePFalse", 16)>
    <DataRow("Gaussian|Inverse|power0.5|interceptTrue|Independence|UsePTrue", 17)>
    <DataRow("Gaussian|Inverse|power0.5|interceptTrue|Exchangeable|UsePFalse", 18)>
    <DataRow("Gaussian|Inverse|power0.5|interceptTrue|Exchangeable|UsePTrue", 19)>
    <DataRow("Gaussian|Inverse|power0.5|interceptFalse|Independence|UsePFalse", 20)>
    <DataRow("Gaussian|Inverse|power0.5|interceptFalse|Independence|UsePTrue", 21)>
    <DataRow("Gaussian|Inverse|power0.5|interceptFalse|Exchangeable|UsePFalse", 22)>
    <DataRow("Gaussian|Inverse|power0.5|interceptFalse|Exchangeable|UsePTrue", 23)>
    <DataRow("Gaussian|Sqrt|power0.5|interceptTrue|Independence|UsePFalse", 24)>
    <DataRow("Gaussian|Sqrt|power0.5|interceptTrue|Independence|UsePTrue", 25)>
    <DataRow("Gaussian|Sqrt|power0.5|interceptTrue|Exchangeable|UsePFalse", 26)>
    <DataRow("Gaussian|Sqrt|power0.5|interceptTrue|Exchangeable|UsePTrue", 27)>
    <DataRow("Gaussian|Sqrt|power0.5|interceptFalse|Independence|UsePFalse", 28)>
    <DataRow("Gaussian|Sqrt|power0.5|interceptFalse|Independence|UsePTrue", 29)>
    <DataRow("Gaussian|Sqrt|power0.5|interceptFalse|Exchangeable|UsePFalse", 30)>
    <DataRow("Gaussian|Sqrt|power0.5|interceptFalse|Exchangeable|UsePTrue", 31)>
    <DataRow("Gaussian|Power|power0.5|interceptTrue|Independence|UsePFalse", 32)>
    <DataRow("Gaussian|Power|power0.5|interceptTrue|Independence|UsePTrue", 33)>
    <DataRow("Gaussian|Power|power0.5|interceptTrue|Exchangeable|UsePFalse", 34)>
    <DataRow("Gaussian|Power|power0.5|interceptTrue|Exchangeable|UsePTrue", 35)>
    <DataRow("Gaussian|Power|power0.5|interceptFalse|Independence|UsePFalse", 36)>
    <DataRow("Gaussian|Power|power0.5|interceptFalse|Independence|UsePTrue", 37)>
    <DataRow("Gaussian|Power|power0.5|interceptFalse|Exchangeable|UsePFalse", 38)>
    <DataRow("Gaussian|Power|power0.5|interceptFalse|Exchangeable|UsePTrue", 39)>
    <DataRow("Gaussian|Power|power2.0|interceptTrue|Independence|UsePFalse", 40)>
    <DataRow("Gaussian|Power|power2.0|interceptTrue|Independence|UsePTrue", 41)>
    <DataRow("Gaussian|Power|power2.0|interceptTrue|Exchangeable|UsePFalse", 42)>
    <DataRow("Gaussian|Power|power2.0|interceptTrue|Exchangeable|UsePTrue", 43)>
    <DataRow("Gaussian|Power|power2.0|interceptFalse|Independence|UsePFalse", 44)>
    <DataRow("Gaussian|Power|power2.0|interceptFalse|Independence|UsePTrue", 45)>
    <DataRow("Gaussian|Power|power2.0|interceptFalse|Exchangeable|UsePFalse", 46)>
    <DataRow("Gaussian|Power|power2.0|interceptFalse|Exchangeable|UsePTrue", 47)>
    <DataRow("Binomial|Logit|power0.5|interceptTrue|Independence|UsePFalse", 48)>
    <DataRow("Binomial|Logit|power0.5|interceptTrue|Independence|UsePTrue", 49)>
    <DataRow("Binomial|Logit|power0.5|interceptTrue|Exchangeable|UsePFalse", 50)>
    <DataRow("Binomial|Logit|power0.5|interceptTrue|Exchangeable|UsePTrue", 51)>
    <DataRow("Binomial|Logit|power0.5|interceptFalse|Independence|UsePFalse", 52)>
    <DataRow("Binomial|Logit|power0.5|interceptFalse|Independence|UsePTrue", 53)>
    <DataRow("Binomial|Logit|power0.5|interceptFalse|Exchangeable|UsePFalse", 54)>
    <DataRow("Binomial|Logit|power0.5|interceptFalse|Exchangeable|UsePTrue", 55)>
    <DataRow("Binomial|Probit|power0.5|interceptTrue|Independence|UsePFalse", 56)>
    <DataRow("Binomial|Probit|power0.5|interceptTrue|Independence|UsePTrue", 57)>
    <DataRow("Binomial|Probit|power0.5|interceptTrue|Exchangeable|UsePFalse", 58)>
    <DataRow("Binomial|Probit|power0.5|interceptTrue|Exchangeable|UsePTrue", 59)>
    <DataRow("Binomial|Probit|power0.5|interceptFalse|Independence|UsePFalse", 60)>
    <DataRow("Binomial|Probit|power0.5|interceptFalse|Independence|UsePTrue", 61)>
    <DataRow("Binomial|Probit|power0.5|interceptFalse|Exchangeable|UsePFalse", 62)>
    <DataRow("Binomial|Probit|power0.5|interceptFalse|Exchangeable|UsePTrue", 63)>
    <DataRow("Binomial|Log|power0.5|interceptTrue|Independence|UsePFalse", 64)>
    <DataRow("Binomial|Log|power0.5|interceptTrue|Independence|UsePTrue", 65)>
    <DataRow("Binomial|Log|power0.5|interceptTrue|Exchangeable|UsePFalse", 66)>
    <DataRow("Binomial|Log|power0.5|interceptTrue|Exchangeable|UsePTrue", 67)>
    <DataRow("Binomial|Log|power0.5|interceptFalse|Independence|UsePFalse", 68)>
    <DataRow("Binomial|Log|power0.5|interceptFalse|Independence|UsePTrue", 69)>
    <DataRow("Binomial|Log|power0.5|interceptFalse|Exchangeable|UsePFalse", 70)>
    <DataRow("Binomial|Log|power0.5|interceptFalse|Exchangeable|UsePTrue", 71)>
    <DataRow("Binomial|Identity|power0.5|interceptTrue|Independence|UsePFalse", 72)>
    <DataRow("Binomial|Identity|power0.5|interceptTrue|Independence|UsePTrue", 73)>
    <DataRow("Binomial|Identity|power0.5|interceptTrue|Exchangeable|UsePFalse", 74)>
    <DataRow("Binomial|Identity|power0.5|interceptTrue|Exchangeable|UsePTrue", 75)>
    <DataRow("Binomial|Identity|power0.5|interceptFalse|Independence|UsePFalse", 76)>
    <DataRow("Binomial|Identity|power0.5|interceptFalse|Independence|UsePTrue", 77)>
    <DataRow("Binomial|Identity|power0.5|interceptFalse|Exchangeable|UsePFalse", 78)>
    <DataRow("Binomial|Identity|power0.5|interceptFalse|Exchangeable|UsePTrue", 79)>
    <DataRow("Poisson|Log|power0.5|interceptTrue|Independence|UsePFalse", 80)>
    <DataRow("Poisson|Log|power0.5|interceptTrue|Independence|UsePTrue", 81)>
    <DataRow("Poisson|Log|power0.5|interceptTrue|Exchangeable|UsePFalse", 82)>
    <DataRow("Poisson|Log|power0.5|interceptTrue|Exchangeable|UsePTrue", 83)>
    <DataRow("Poisson|Log|power0.5|interceptFalse|Independence|UsePFalse", 84)>
    <DataRow("Poisson|Log|power0.5|interceptFalse|Independence|UsePTrue", 85)>
    <DataRow("Poisson|Log|power0.5|interceptFalse|Exchangeable|UsePFalse", 86)>
    <DataRow("Poisson|Log|power0.5|interceptFalse|Exchangeable|UsePTrue", 87)>
    <DataRow("Poisson|Identity|power0.5|interceptTrue|Independence|UsePFalse", 88)>
    <DataRow("Poisson|Identity|power0.5|interceptTrue|Independence|UsePTrue", 89)>
    <DataRow("Poisson|Identity|power0.5|interceptTrue|Exchangeable|UsePFalse", 90)>
    <DataRow("Poisson|Identity|power0.5|interceptTrue|Exchangeable|UsePTrue", 91)>
    <DataRow("Poisson|Identity|power0.5|interceptFalse|Independence|UsePFalse", 92)>
    <DataRow("Poisson|Identity|power0.5|interceptFalse|Independence|UsePTrue", 93)>
    <DataRow("Poisson|Identity|power0.5|interceptFalse|Exchangeable|UsePFalse", 94)>
    <DataRow("Poisson|Identity|power0.5|interceptFalse|Exchangeable|UsePTrue", 95)>
    <DataRow("Poisson|Sqrt|power0.5|interceptTrue|Independence|UsePFalse", 96)>
    <DataRow("Poisson|Sqrt|power0.5|interceptTrue|Independence|UsePTrue", 97)>
    <DataRow("Poisson|Sqrt|power0.5|interceptTrue|Exchangeable|UsePFalse", 98)>
    <DataRow("Poisson|Sqrt|power0.5|interceptTrue|Exchangeable|UsePTrue", 99)>
    <DataRow("Poisson|Sqrt|power0.5|interceptFalse|Independence|UsePFalse", 100)>
    <DataRow("Poisson|Sqrt|power0.5|interceptFalse|Independence|UsePTrue", 101)>
    <DataRow("Poisson|Sqrt|power0.5|interceptFalse|Exchangeable|UsePFalse", 102)>
    <DataRow("Poisson|Sqrt|power0.5|interceptFalse|Exchangeable|UsePTrue", 103)>
    <DataRow("Poisson|Power|power0.5|interceptTrue|Independence|UsePFalse", 104)>
    <DataRow("Poisson|Power|power0.5|interceptTrue|Independence|UsePTrue", 105)>
    <DataRow("Poisson|Power|power0.5|interceptTrue|Exchangeable|UsePFalse", 106)>
    <DataRow("Poisson|Power|power0.5|interceptTrue|Exchangeable|UsePTrue", 107)>
    <DataRow("Poisson|Power|power0.5|interceptFalse|Independence|UsePFalse", 108)>
    <DataRow("Poisson|Power|power0.5|interceptFalse|Independence|UsePTrue", 109)>
    <DataRow("Poisson|Power|power0.5|interceptFalse|Exchangeable|UsePFalse", 110)>
    <DataRow("Poisson|Power|power0.5|interceptFalse|Exchangeable|UsePTrue", 111)>
    <DataRow("Poisson|Power|power2.0|interceptTrue|Independence|UsePFalse", 112)>
    <DataRow("Poisson|Power|power2.0|interceptTrue|Independence|UsePTrue", 113)>
    <DataRow("Poisson|Power|power2.0|interceptTrue|Exchangeable|UsePFalse", 114)>
    <DataRow("Poisson|Power|power2.0|interceptTrue|Exchangeable|UsePTrue", 115)>
    <DataRow("Poisson|Power|power2.0|interceptFalse|Independence|UsePFalse", 116)>
    <DataRow("Poisson|Power|power2.0|interceptFalse|Independence|UsePTrue", 117)>
    <DataRow("Poisson|Power|power2.0|interceptFalse|Exchangeable|UsePFalse", 118)>
    <DataRow("Poisson|Power|power2.0|interceptFalse|Exchangeable|UsePTrue", 119)>
    <DataRow("NegativeBinomial|Log|power0.5|interceptTrue|Independence|UsePFalse", 120)>
    <DataRow("NegativeBinomial|Log|power0.5|interceptTrue|Independence|UsePTrue", 121)>
    <DataRow("NegativeBinomial|Log|power0.5|interceptTrue|Exchangeable|UsePFalse", 122)>
    <DataRow("NegativeBinomial|Log|power0.5|interceptTrue|Exchangeable|UsePTrue", 123)>
    <DataRow("NegativeBinomial|Log|power0.5|interceptFalse|Independence|UsePFalse", 124)>
    <DataRow("NegativeBinomial|Log|power0.5|interceptFalse|Independence|UsePTrue", 125)>
    <DataRow("NegativeBinomial|Log|power0.5|interceptFalse|Exchangeable|UsePFalse", 126)>
    <DataRow("NegativeBinomial|Log|power0.5|interceptFalse|Exchangeable|UsePTrue", 127)>
    <DataRow("NegativeBinomial|Identity|power0.5|interceptTrue|Independence|UsePFalse", 128)>
    <DataRow("NegativeBinomial|Identity|power0.5|interceptTrue|Independence|UsePTrue", 129)>
    <DataRow("NegativeBinomial|Identity|power0.5|interceptTrue|Exchangeable|UsePFalse", 130)>
    <DataRow("NegativeBinomial|Identity|power0.5|interceptTrue|Exchangeable|UsePTrue", 131)>
    <DataRow("NegativeBinomial|Identity|power0.5|interceptFalse|Independence|UsePFalse", 132)>
    <DataRow("NegativeBinomial|Identity|power0.5|interceptFalse|Independence|UsePTrue", 133)>
    <DataRow("NegativeBinomial|Identity|power0.5|interceptFalse|Exchangeable|UsePFalse", 134)>
    <DataRow("NegativeBinomial|Identity|power0.5|interceptFalse|Exchangeable|UsePTrue", 135)>
    <DataRow("NegativeBinomial|Power|power0.5|interceptTrue|Independence|UsePFalse", 136)>
    <DataRow("NegativeBinomial|Power|power0.5|interceptTrue|Independence|UsePTrue", 137)>
    <DataRow("NegativeBinomial|Power|power0.5|interceptTrue|Exchangeable|UsePFalse", 138)>
    <DataRow("NegativeBinomial|Power|power0.5|interceptTrue|Exchangeable|UsePTrue", 139)>
    <DataRow("NegativeBinomial|Power|power0.5|interceptFalse|Independence|UsePFalse", 140)>
    <DataRow("NegativeBinomial|Power|power0.5|interceptFalse|Independence|UsePTrue", 141)>
    <DataRow("NegativeBinomial|Power|power0.5|interceptFalse|Exchangeable|UsePFalse", 142)>
    <DataRow("NegativeBinomial|Power|power0.5|interceptFalse|Exchangeable|UsePTrue", 143)>
    <DataRow("NegativeBinomial|Power|power2.0|interceptTrue|Independence|UsePFalse", 144)>
    <DataRow("NegativeBinomial|Power|power2.0|interceptTrue|Independence|UsePTrue", 145)>
    <DataRow("NegativeBinomial|Power|power2.0|interceptTrue|Exchangeable|UsePFalse", 146)>
    <DataRow("NegativeBinomial|Power|power2.0|interceptTrue|Exchangeable|UsePTrue", 147)>
    <DataRow("NegativeBinomial|Power|power2.0|interceptFalse|Independence|UsePFalse", 148)>
    <DataRow("NegativeBinomial|Power|power2.0|interceptFalse|Independence|UsePTrue", 149)>
    <DataRow("NegativeBinomial|Power|power2.0|interceptFalse|Exchangeable|UsePFalse", 150)>
    <DataRow("NegativeBinomial|Power|power2.0|interceptFalse|Exchangeable|UsePTrue", 151)>
    <DataRow("Gamma|Log|power0.5|interceptTrue|Independence|UsePFalse", 152)>
    <DataRow("Gamma|Log|power0.5|interceptTrue|Independence|UsePTrue", 153)>
    <DataRow("Gamma|Log|power0.5|interceptTrue|Exchangeable|UsePFalse", 154)>
    <DataRow("Gamma|Log|power0.5|interceptTrue|Exchangeable|UsePTrue", 155)>
    <DataRow("Gamma|Log|power0.5|interceptFalse|Independence|UsePFalse", 156)>
    <DataRow("Gamma|Log|power0.5|interceptFalse|Independence|UsePTrue", 157)>
    <DataRow("Gamma|Log|power0.5|interceptFalse|Exchangeable|UsePFalse", 158)>
    <DataRow("Gamma|Log|power0.5|interceptFalse|Exchangeable|UsePTrue", 159)>
    <DataRow("Gamma|Identity|power0.5|interceptTrue|Independence|UsePFalse", 160)>
    <DataRow("Gamma|Identity|power0.5|interceptTrue|Independence|UsePTrue", 161)>
    <DataRow("Gamma|Identity|power0.5|interceptTrue|Exchangeable|UsePFalse", 162)>
    <DataRow("Gamma|Identity|power0.5|interceptTrue|Exchangeable|UsePTrue", 163)>
    <DataRow("Gamma|Identity|power0.5|interceptFalse|Independence|UsePFalse", 164)>
    <DataRow("Gamma|Identity|power0.5|interceptFalse|Independence|UsePTrue", 165)>
    <DataRow("Gamma|Identity|power0.5|interceptFalse|Exchangeable|UsePFalse", 166)>
    <DataRow("Gamma|Identity|power0.5|interceptFalse|Exchangeable|UsePTrue", 167)>
    <DataRow("Gamma|Inverse|power0.5|interceptTrue|Independence|UsePFalse", 168)>
    <DataRow("Gamma|Inverse|power0.5|interceptTrue|Independence|UsePTrue", 169)>
    <DataRow("Gamma|Inverse|power0.5|interceptTrue|Exchangeable|UsePFalse", 170)>
    <DataRow("Gamma|Inverse|power0.5|interceptTrue|Exchangeable|UsePTrue", 171)>
    <DataRow("Gamma|Inverse|power0.5|interceptFalse|Independence|UsePFalse", 172)>
    <DataRow("Gamma|Inverse|power0.5|interceptFalse|Independence|UsePTrue", 173)>
    <DataRow("Gamma|Inverse|power0.5|interceptFalse|Exchangeable|UsePFalse", 174)>
    <DataRow("Gamma|Inverse|power0.5|interceptFalse|Exchangeable|UsePTrue", 175)>
    <DataRow("Gamma|Sqrt|power0.5|interceptTrue|Independence|UsePFalse", 176)>
    <DataRow("Gamma|Sqrt|power0.5|interceptTrue|Independence|UsePTrue", 177)>
    <DataRow("Gamma|Sqrt|power0.5|interceptTrue|Exchangeable|UsePFalse", 178)>
    <DataRow("Gamma|Sqrt|power0.5|interceptTrue|Exchangeable|UsePTrue", 179)>
    <DataRow("Gamma|Sqrt|power0.5|interceptFalse|Independence|UsePFalse", 180)>
    <DataRow("Gamma|Sqrt|power0.5|interceptFalse|Independence|UsePTrue", 181)>
    <DataRow("Gamma|Sqrt|power0.5|interceptFalse|Exchangeable|UsePFalse", 182)>
    <DataRow("Gamma|Sqrt|power0.5|interceptFalse|Exchangeable|UsePTrue", 183)>
    <DataRow("Gamma|Power|power0.5|interceptTrue|Independence|UsePFalse", 184)>
    <DataRow("Gamma|Power|power0.5|interceptTrue|Independence|UsePTrue", 185)>
    <DataRow("Gamma|Power|power0.5|interceptTrue|Exchangeable|UsePFalse", 186)>
    <DataRow("Gamma|Power|power0.5|interceptTrue|Exchangeable|UsePTrue", 187)>
    <DataRow("Gamma|Power|power0.5|interceptFalse|Independence|UsePFalse", 188)>
    <DataRow("Gamma|Power|power0.5|interceptFalse|Independence|UsePTrue", 189)>
    <DataRow("Gamma|Power|power0.5|interceptFalse|Exchangeable|UsePFalse", 190)>
    <DataRow("Gamma|Power|power0.5|interceptFalse|Exchangeable|UsePTrue", 191)>
    <DataRow("Gamma|Power|power2.0|interceptTrue|Independence|UsePFalse", 192)>
    <DataRow("Gamma|Power|power2.0|interceptTrue|Independence|UsePTrue", 193)>
    <DataRow("Gamma|Power|power2.0|interceptTrue|Exchangeable|UsePFalse", 194)>
    <DataRow("Gamma|Power|power2.0|interceptTrue|Exchangeable|UsePTrue", 195)>
    <DataRow("Gamma|Power|power2.0|interceptFalse|Independence|UsePFalse", 196)>
    <DataRow("Gamma|Power|power2.0|interceptFalse|Independence|UsePTrue", 197)>
    <DataRow("Gamma|Power|power2.0|interceptFalse|Exchangeable|UsePFalse", 198)>
    <DataRow("Gamma|Power|power2.0|interceptFalse|Exchangeable|UsePTrue", 199)>
    Public Sub FullJointWeightedFamilyReference(id As String, referenceRow As Integer)
        CheckReferenceCase(id, referenceRow, False)
    End Sub

    <DataTestMethod>
    <DataRow("Gaussian|Inverse|power0.5|interceptTrue|Exchangeable|UsePFalse", 18)>
    <DataRow("Gaussian|Inverse|power0.5|interceptTrue|Exchangeable|UsePTrue", 19)>
    Public Sub SuppliedStartCanSelectIndependentlyCertifiedLowRootThroughDeclaredFallback(id As String, referenceRow As Integer)
        CheckReferenceCase(id, referenceRow, True)
    End Sub

    Private Sub CheckReferenceCase(id As String, referenceRow As Integer, suppliedLowRoot As Boolean)
        Dim fixturePath As String = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "GeeWeightedReferences", "family-case-fields.tsv")
        Dim fixtureFields() As String = File.ReadLines(fixturePath).Skip(referenceRow).First().Split(Convert.ToChar(9))
        Assert.AreEqual(id, fixtureFields(0), "Independent case identity must match its exact row.")
        Dim frozen As String = fixtureFields(1)
        If Not suppliedLowRoot AndAlso (referenceRow = 18 OrElse referenceRow = 19) Then
            'Owner D4 elects the independently certified primary root. Keep the
            'original low-root fixture byte-exact and select only this two-row
            'complete independent successor, never an output-driven rebaseline.
            Dim primaryPath As String = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "GeeWeightedReferences", "primary-root-fields.tsv")
            frozen = File.ReadLines(primaryPath).Single(Function(line) line.StartsWith(id & Convert.ToChar(9), StringComparison.Ordinal)).Split(Convert.ToChar(9))(1)
        End If
        Dim identity() As String = id.Split("|"c), blocks() As String = frozen.Split(";"c)
        Dim family As Family
        Select Case identity(0)
            Case "Gaussian" : family = New Gaussian()
            Case "Gamma" : family = New Gamma()
            Case "Poisson" : family = New Poisson()
            Case "Binomial" : family = New Binomial()
            Case "NegativeBinomial" : family = New NegativeBinomial(0.8R)
            Case Else : Throw New InvalidOperationException(id)
        End Select
        Dim link As Link
        Select Case identity(1)
            Case "Identity" : link = New Identity()
            Case "Log" : link = New Log()
            Case "Inverse" : link = New Inverse()
            Case "Sqrt" : link = New Sqrt()
            Case "Logit" : link = New Logit()
            Case "Probit" : link = New Probit()
            Case "Power" : link = New Power(Double.Parse(identity(2).Substring(5), CultureInfo.InvariantCulture))
            Case Else : Throw New InvalidOperationException(id)
        End Select
        Dim intercept As Boolean = Boolean.Parse(identity(3).Substring(9)), useP As Boolean = Boolean.Parse(identity(5).Substring(4))
        Dim x() As Double = ParseCsv(blocks(0)), y() As Double = ParseCsv(blocks(1)), weights() As Double = ParseCsv(blocks(2))
        Dim data(y.Length - 1, 1) As Double, clusters(y.Length - 1) As Object
        For i As Integer = 0 To y.Length - 1 : data(i, 0) = y(i) : data(i, 1) = x(i) : clusters(i) = i \ 3 : Next
        Dim model As New GEE(family, link, GEEcovStructUtils.createGEEcovMat(identity(4)), "Robust")
        model.SetDataWithDesign(data, clusters, intercept, ParseCsv(blocks(5)).Select(Function(value) CInt(value)).ToArray(), ParseCsv(blocks(3)), weights, ParseCsv(blocks(4)))
        model.setVarNames({"y", "x"}, "cluster", "offset", "case weights", "time")
        model.settingInputs(0.05R, 1000, 0.0000000000001R, useP)
        model.bComputeResiduals = True
        If suppliedLowRoot Then
            'This exact valid beta/rho0 request was independently frozen before
            'product comparison. Its primary fails the joint certificate, and
            'the declared first-certified fallback reaches the original low root.
            model.startParams = New Double() {-1.2999999999999998R, 1.4999999999999998R}
            model.Fit(True)
        Else
            model.Fit(False)
        End If
        TestContext.WriteLine("GEE_STATE|id={0}|beta={1}|alpha={2:R}|mu={3}|diagnostics={4}", id, String.Join(",", model.results.Coeffs_est.Select(Function(value) value.ToString("R", CultureInfo.InvariantCulture))), model.WorkingCorrelationMatrix(0, 1), String.Join(",", model.PredictedResponsesInInputOrder.Select(Function(value) value.ToString("R", CultureInfo.InvariantCulture))), String.Join(" || ", model.Diagnostics))
        Assert.AreEqual("True", Convert.ToString(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Converged?"), 0), CultureInfo.InvariantCulture), "A reference comparison requires the actual current joint score/moment convergence certificate.")
        If suppliedLowRoot Then
            Assert.IsTrue(model.Diagnostics.Any(Function(message) message.Contains("route: coupled fallback seed")), "The original low root is an actual public supplied-start fit through the declared fallback, not an injected private association state.")
            Assert.IsTrue(model.Diagnostics.Any(Function(message) message.Contains("primary route did not establish the joint certificate")))
        ElseIf referenceRow = 18 OrElse referenceRow = 19 Then
            Assert.IsTrue(model.Diagnostics.Any(Function(message) message.Contains("route: primary weighted Independence start with rho0")), "The elected high root must be the certified primary; no alternate-root search by oracle or QL.")
        End If
        CheckVector("beta", ParseCsv(blocks(6)), model.results.Coeffs_est)
        Dim expectedScalars() As Double = ParseCsv(blocks(7))
        Check("alpha", expectedScalars(0), model.WorkingCorrelationMatrix(0, 1))
        Dim actualR(,) As Double = model.WorkingCorrelationMatrix
        Assert.AreEqual(3, actualR.GetLength(0)) : Assert.AreEqual(3, actualR.GetLength(1))
        For i As Integer = 0 To 2
            For j As Integer = 0 To 2 : Check("R[" & i & "," & j & "]", If(i = j, 1.0R, expectedScalars(0)), actualR(i, j)) : Next
        Next
        Check("phi", expectedScalars(1), Convert.ToDouble(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Scale"), 0), CultureInfo.InvariantCulture))
        Check("QL", expectedScalars(2), Convert.ToDouble(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Quasi Likelihood"), 0), CultureInfo.InvariantCulture))
        Dim kinds() As String = {"Robust", "Naive", "Bias Reduced"}
        For k As Integer = 0 To 2
            Dim expected() As Double = ParseCsv(blocks(8 + k)), actual(,) As Double = model.GetParameterCovarianceMatrix(kinds(k))
            Assert.AreEqual(model.Nparams, actual.GetLength(0)) : Assert.AreEqual(model.Nparams, actual.GetLength(1))
            For i As Integer = 0 To model.Nparams - 1
                For j As Integer = 0 To model.Nparams - 1 : Check("cov" & kinds(k) & "[" & i & "," & j & "]", expected(i * model.Nparams + j), actual(i, j)) : Next
            Next
            Dim minimumEigenvalue As Double = actual(0, 0)
            If model.Nparams = 2 Then
                Dim symmetryError As Double = Math.Abs(actual(0, 1) - actual(1, 0))
                Assert.IsTrue(symmetryError <= 0.000000000001R + 0.000000000001R * Math.Abs(actual(0, 1)), "Frozen covariance symmetry budget.")
                Dim offDiagonal As Double = (actual(0, 1) + actual(1, 0)) / 2.0R
                minimumEigenvalue = 0.5R * (actual(0, 0) + actual(1, 1) - Math.Sqrt((actual(0, 0) - actual(1, 1)) ^ 2 + 4.0R * offDiagonal * offDiagonal))
            End If
            Assert.IsTrue(minimumEigenvalue >= -0.000000000001R, "Frozen covariance PSD eigenvalue budget.")
            TestContext.WriteLine("MATRIX|{0}|minimumEigenvalue={1:R}", kinds(k), minimumEigenvalue)
        Next
        Assert.AreEqual(model.Nparams, model.ClusterScoreNumericRank)
        Assert.AreEqual(model.Nparams, model.StationaryRobustRankUpperBound)
        Assert.IsTrue(model.FullRankRobustJointInferenceAvailable)
        CheckVector("SE", ParseCsv(blocks(11)), model.results.Coeffs_SEs)
        CheckVector("z", ParseCsv(blocks(12)), model.results.Coeffs_Zstat)
        CheckVector("pvalue", ParseCsv(blocks(13)), model.results.Coeffs_PvaluesZ)
        CheckVector("CIlo", ParseCsv(blocks(14)), model.results.Coeffs_CIlowZ)
        CheckVector("CIhi", ParseCsv(blocks(15)), model.results.Coeffs_CIhighZ)
        CheckVector("mu", ParseCsv(blocks(16)), model.PredictedResponsesInInputOrder)
        CheckVector("eta", ParseCsv(blocks(17)), model.LinearPredictors)
        CheckVector("resRaw", ParseCsv(blocks(18)), model.RawResiduals)
        CheckVector("resPearson", ParseCsv(blocks(19)), model.PearsonResiduals)
        CheckVector("resDeviance", ParseCsv(blocks(20)), model.DevianceResiduals)
        CheckVector("resWorking", ParseCsv(blocks(21)), model.WorkingResiduals)
        CheckVector("resScaledPearson", ParseCsv(blocks(25)), model.ScaledPearsonResiduals)
        CheckVector("resScaledDeviance", ParseCsv(blocks(26)), model.ScaledDevianceResiduals)
        model.Residuals(useWeights:=True, scaleResiduals:=False)
        CheckVector("resWeightedPearson", ParseCsv(blocks(22)), model.PearsonResiduals)
        CheckVector("resWeightedDeviance", ParseCsv(blocks(23)), model.DevianceResiduals)
        CheckVector("resWeightedWorking", ParseCsv(blocks(24)), model.WorkingResiduals)
        Assert.AreEqual(intercept, model.results.bIntercept)
        Assert.AreEqual(If(intercept, 2, 1), model.Nparams)
        Assert.IsTrue(model.Diagnostics.Any(Function(message) message.Contains("Weighted QIC/QICu are unavailable")))
    End Sub
End Class
