Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

#If BESHSTAT_WINDOWS_PARALLEL_POLICY Then
<TestClass>
Public Class GeeWeightedFullStructureReferenceTests
#Else
<TestClass, DoNotParallelize>
Public Class GeeWeightedFullStructureReferenceTests
#End If
    Public Property TestContext As TestContext
    Private Shared Function Parse(value As String) As Double()
        Return value.Split(","c).Select(Function(item) Double.Parse(item, CultureInfo.InvariantCulture)).ToArray()
    End Function
    Private Sub Check(field As String, expected As Double, actual As Double)
        Dim absolute As Double = 0.0000000001R, relative As Double = 0.000000001R
        If field.StartsWith("cov", StringComparison.Ordinal) OrElse field.StartsWith("SE", StringComparison.Ordinal) OrElse field.StartsWith("CI", StringComparison.Ordinal) Then absolute = 0.0000000002R : relative = 0.00000001R
        If field.StartsWith("z", StringComparison.Ordinal) Then absolute = 0.000000001R : relative = 0.00000001R
        If field.StartsWith("pvalue", StringComparison.Ordinal) Then relative = 0.00000001R
        Dim errorValue As Double = Math.Abs(expected - actual), allowed As Double = absolute + relative * Math.Abs(expected)
        TestContext.WriteLine("FULL_STRUCTURE_FIELD|{0}|expected={1:R}|actual={2:R}|error={3:R}|budget={4:R}", field, expected, actual, errorValue, allowed)
        Assert.IsTrue(Not Double.IsNaN(actual) AndAlso Not Double.IsInfinity(actual) AndAlso errorValue <= allowed, field & " exceeded its unchanged frozen field budget.")
    End Sub
    Private Sub Vector(field As String, expected() As Double, actual() As Double)
        Assert.IsNotNull(actual, field) : Assert.AreEqual(expected.Length, actual.Length, field)
        For index As Integer = 0 To expected.Length - 1 : Check(field & "[" & index.ToString(CultureInfo.InvariantCulture) & "]", expected(index), actual(index)) : Next
    End Sub
    Private Sub MatrixFields(field As String, expected() As Double, actual(,) As Double)
        Assert.IsNotNull(actual, field) : Assert.AreEqual(expected.Length, actual.Length, field)
        For i As Integer = 0 To actual.GetLength(0) - 1
            For j As Integer = 0 To actual.GetLength(1) - 1 : Check(field & "[" & i & "," & j & "]", expected(i * actual.GetLength(1) + j), actual(i, j)) : Next
        Next
    End Sub

    Private Shared Function MinimumSymmetricEigenvalue(matrix(,) As Double) As Double
        'Bounded test-only symmetric Jacobi eigencheck, independent of production SVD.
        Dim a(,) As Double = DirectCast(matrix.Clone(), Double(,)), size As Integer = a.GetLength(0)
        For sweep As Integer = 0 To 31
            Dim first As Integer = 0, second As Integer = 1, largest As Double = 0.0
            For i As Integer = 0 To size - 1
                For j As Integer = i + 1 To size - 1
                    If Math.Abs(a(i, j)) > largest Then largest = Math.Abs(a(i, j)) : first = i : second = j
                Next
            Next
            If largest = 0.0 Then Exit For
            Dim angle As Double = 0.5 * Math.Atan2(2.0 * a(first, second), a(second, second) - a(first, first)), c As Double = Math.Cos(angle), sn As Double = Math.Sin(angle)
            Dim aa As Double = a(first, first), bb As Double = a(second, second), ab As Double = a(first, second)
            For i As Integer = 0 To size - 1
                If i <> first AndAlso i <> second Then
                    Dim x As Double = a(i, first), y As Double = a(i, second)
                    a(i, first) = c * x - sn * y : a(first, i) = a(i, first)
                    a(i, second) = sn * x + c * y : a(second, i) = a(i, second)
                End If
            Next
            a(first, first) = c * c * aa - 2.0 * c * sn * ab + sn * sn * bb
            a(second, second) = sn * sn * aa + 2.0 * c * sn * ab + c * c * bb
            a(first, second) = 0.0 : a(second, first) = 0.0
        Next
        Dim result As Double = a(0, 0)
        For i As Integer = 1 To size - 1 : result = Math.Min(result, a(i, i)) : Next
        Return result
    End Function

    'These 300 independent, domain-preserving binary/count/Gamma/Gaussian fixtures
    'supplement the difficult unbalanced roots and genuinely coupled Gaussian cases.
    'Their beta-zero score/pair cancellation locally decouples the mean and association;
    'they do not establish uniqueness, difficult-trajectory success or universal support.
    'Input/proof SHA256: 7df5ba729cc0d9ba0af180b3c3b6a73766bdfa2271345583ff6d83f16aa6c52f.
    <DataTestMethod>
    <DataRow("discrete-Walsh64x4-Gaussian-Identity-power0.5-interceptTrue|AR1|UsePFalse", 0)>
    <DataRow("discrete-Walsh64x4-Gaussian-Identity-power0.5-interceptTrue|AR1|UsePTrue", 1)>
    <DataRow("discrete-Walsh64x4-Gaussian-Log-power0.5-interceptTrue|AR1|UsePFalse", 2)>
    <DataRow("discrete-Walsh64x4-Gaussian-Log-power0.5-interceptTrue|AR1|UsePTrue", 3)>
    <DataRow("discrete-Walsh64x4-Gaussian-Inverse-power0.5-interceptTrue|AR1|UsePFalse", 4)>
    <DataRow("discrete-Walsh64x4-Gaussian-Inverse-power0.5-interceptTrue|AR1|UsePTrue", 5)>
    <DataRow("discrete-Walsh64x4-Gaussian-Sqrt-power0.5-interceptTrue|AR1|UsePFalse", 6)>
    <DataRow("discrete-Walsh64x4-Gaussian-Sqrt-power0.5-interceptTrue|AR1|UsePTrue", 7)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power0.5-interceptTrue|AR1|UsePFalse", 8)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power0.5-interceptTrue|AR1|UsePTrue", 9)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power2.0-interceptTrue|AR1|UsePFalse", 10)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power2.0-interceptTrue|AR1|UsePTrue", 11)>
    <DataRow("discrete-Walsh64x4-Binomial-Logit-power0.5-interceptTrue|AR1|UsePFalse", 12)>
    <DataRow("discrete-Walsh64x4-Binomial-Logit-power0.5-interceptTrue|AR1|UsePTrue", 13)>
    <DataRow("discrete-Walsh64x4-Binomial-Probit-power0.5-interceptTrue|AR1|UsePFalse", 14)>
    <DataRow("discrete-Walsh64x4-Binomial-Probit-power0.5-interceptTrue|AR1|UsePTrue", 15)>
    <DataRow("discrete-Walsh64x4-Binomial-Log-power0.5-interceptTrue|AR1|UsePFalse", 16)>
    <DataRow("discrete-Walsh64x4-Binomial-Log-power0.5-interceptTrue|AR1|UsePTrue", 17)>
    <DataRow("discrete-Walsh64x4-Binomial-Identity-power0.5-interceptTrue|AR1|UsePFalse", 18)>
    <DataRow("discrete-Walsh64x4-Binomial-Identity-power0.5-interceptTrue|AR1|UsePTrue", 19)>
    <DataRow("discrete-Walsh64x4-Poisson-Log-power0.5-interceptTrue|AR1|UsePFalse", 20)>
    <DataRow("discrete-Walsh64x4-Poisson-Log-power0.5-interceptTrue|AR1|UsePTrue", 21)>
    <DataRow("discrete-Walsh64x4-Poisson-Identity-power0.5-interceptTrue|AR1|UsePFalse", 22)>
    <DataRow("discrete-Walsh64x4-Poisson-Identity-power0.5-interceptTrue|AR1|UsePTrue", 23)>
    <DataRow("discrete-Walsh64x4-Poisson-Sqrt-power0.5-interceptTrue|AR1|UsePFalse", 24)>
    <DataRow("discrete-Walsh64x4-Poisson-Sqrt-power0.5-interceptTrue|AR1|UsePTrue", 25)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power0.5-interceptTrue|AR1|UsePFalse", 26)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power0.5-interceptTrue|AR1|UsePTrue", 27)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power2.0-interceptTrue|AR1|UsePFalse", 28)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power2.0-interceptTrue|AR1|UsePTrue", 29)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Log-power0.5-interceptTrue|AR1|UsePFalse", 30)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Log-power0.5-interceptTrue|AR1|UsePTrue", 31)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Identity-power0.5-interceptTrue|AR1|UsePFalse", 32)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Identity-power0.5-interceptTrue|AR1|UsePTrue", 33)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power0.5-interceptTrue|AR1|UsePFalse", 34)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power0.5-interceptTrue|AR1|UsePTrue", 35)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power2.0-interceptTrue|AR1|UsePFalse", 36)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power2.0-interceptTrue|AR1|UsePTrue", 37)>
    <DataRow("discrete-Walsh64x4-Gamma-Log-power0.5-interceptTrue|AR1|UsePFalse", 38)>
    <DataRow("discrete-Walsh64x4-Gamma-Log-power0.5-interceptTrue|AR1|UsePTrue", 39)>
    <DataRow("discrete-Walsh64x4-Gamma-Identity-power0.5-interceptTrue|AR1|UsePFalse", 40)>
    <DataRow("discrete-Walsh64x4-Gamma-Identity-power0.5-interceptTrue|AR1|UsePTrue", 41)>
    <DataRow("discrete-Walsh64x4-Gamma-Inverse-power0.5-interceptTrue|AR1|UsePFalse", 42)>
    <DataRow("discrete-Walsh64x4-Gamma-Inverse-power0.5-interceptTrue|AR1|UsePTrue", 43)>
    <DataRow("discrete-Walsh64x4-Gamma-Sqrt-power0.5-interceptTrue|AR1|UsePFalse", 44)>
    <DataRow("discrete-Walsh64x4-Gamma-Sqrt-power0.5-interceptTrue|AR1|UsePTrue", 45)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power0.5-interceptTrue|AR1|UsePFalse", 46)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power0.5-interceptTrue|AR1|UsePTrue", 47)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power2.0-interceptTrue|AR1|UsePFalse", 48)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power2.0-interceptTrue|AR1|UsePTrue", 49)>
    <DataRow("discrete-Walsh64x4-Gaussian-Identity-power0.5-interceptFalse|AR1|UsePFalse", 50)>
    <DataRow("discrete-Walsh64x4-Gaussian-Identity-power0.5-interceptFalse|AR1|UsePTrue", 51)>
    <DataRow("discrete-Walsh64x4-Gaussian-Log-power0.5-interceptFalse|AR1|UsePFalse", 52)>
    <DataRow("discrete-Walsh64x4-Gaussian-Log-power0.5-interceptFalse|AR1|UsePTrue", 53)>
    <DataRow("discrete-Walsh64x4-Gaussian-Inverse-power0.5-interceptFalse|AR1|UsePFalse", 54)>
    <DataRow("discrete-Walsh64x4-Gaussian-Inverse-power0.5-interceptFalse|AR1|UsePTrue", 55)>
    <DataRow("discrete-Walsh64x4-Gaussian-Sqrt-power0.5-interceptFalse|AR1|UsePFalse", 56)>
    <DataRow("discrete-Walsh64x4-Gaussian-Sqrt-power0.5-interceptFalse|AR1|UsePTrue", 57)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power0.5-interceptFalse|AR1|UsePFalse", 58)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power0.5-interceptFalse|AR1|UsePTrue", 59)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power2.0-interceptFalse|AR1|UsePFalse", 60)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power2.0-interceptFalse|AR1|UsePTrue", 61)>
    <DataRow("discrete-Walsh64x4-Binomial-Logit-power0.5-interceptFalse|AR1|UsePFalse", 62)>
    <DataRow("discrete-Walsh64x4-Binomial-Logit-power0.5-interceptFalse|AR1|UsePTrue", 63)>
    <DataRow("discrete-Walsh64x4-Binomial-Probit-power0.5-interceptFalse|AR1|UsePFalse", 64)>
    <DataRow("discrete-Walsh64x4-Binomial-Probit-power0.5-interceptFalse|AR1|UsePTrue", 65)>
    <DataRow("discrete-Walsh64x4-Binomial-Log-power0.5-interceptFalse|AR1|UsePFalse", 66)>
    <DataRow("discrete-Walsh64x4-Binomial-Log-power0.5-interceptFalse|AR1|UsePTrue", 67)>
    <DataRow("discrete-Walsh64x4-Binomial-Identity-power0.5-interceptFalse|AR1|UsePFalse", 68)>
    <DataRow("discrete-Walsh64x4-Binomial-Identity-power0.5-interceptFalse|AR1|UsePTrue", 69)>
    <DataRow("discrete-Walsh64x4-Poisson-Log-power0.5-interceptFalse|AR1|UsePFalse", 70)>
    <DataRow("discrete-Walsh64x4-Poisson-Log-power0.5-interceptFalse|AR1|UsePTrue", 71)>
    <DataRow("discrete-Walsh64x4-Poisson-Identity-power0.5-interceptFalse|AR1|UsePFalse", 72)>
    <DataRow("discrete-Walsh64x4-Poisson-Identity-power0.5-interceptFalse|AR1|UsePTrue", 73)>
    <DataRow("discrete-Walsh64x4-Poisson-Sqrt-power0.5-interceptFalse|AR1|UsePFalse", 74)>
    <DataRow("discrete-Walsh64x4-Poisson-Sqrt-power0.5-interceptFalse|AR1|UsePTrue", 75)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power0.5-interceptFalse|AR1|UsePFalse", 76)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power0.5-interceptFalse|AR1|UsePTrue", 77)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power2.0-interceptFalse|AR1|UsePFalse", 78)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power2.0-interceptFalse|AR1|UsePTrue", 79)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Log-power0.5-interceptFalse|AR1|UsePFalse", 80)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Log-power0.5-interceptFalse|AR1|UsePTrue", 81)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Identity-power0.5-interceptFalse|AR1|UsePFalse", 82)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Identity-power0.5-interceptFalse|AR1|UsePTrue", 83)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power0.5-interceptFalse|AR1|UsePFalse", 84)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power0.5-interceptFalse|AR1|UsePTrue", 85)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power2.0-interceptFalse|AR1|UsePFalse", 86)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power2.0-interceptFalse|AR1|UsePTrue", 87)>
    <DataRow("discrete-Walsh64x4-Gamma-Log-power0.5-interceptFalse|AR1|UsePFalse", 88)>
    <DataRow("discrete-Walsh64x4-Gamma-Log-power0.5-interceptFalse|AR1|UsePTrue", 89)>
    <DataRow("discrete-Walsh64x4-Gamma-Identity-power0.5-interceptFalse|AR1|UsePFalse", 90)>
    <DataRow("discrete-Walsh64x4-Gamma-Identity-power0.5-interceptFalse|AR1|UsePTrue", 91)>
    <DataRow("discrete-Walsh64x4-Gamma-Inverse-power0.5-interceptFalse|AR1|UsePFalse", 92)>
    <DataRow("discrete-Walsh64x4-Gamma-Inverse-power0.5-interceptFalse|AR1|UsePTrue", 93)>
    <DataRow("discrete-Walsh64x4-Gamma-Sqrt-power0.5-interceptFalse|AR1|UsePFalse", 94)>
    <DataRow("discrete-Walsh64x4-Gamma-Sqrt-power0.5-interceptFalse|AR1|UsePTrue", 95)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power0.5-interceptFalse|AR1|UsePFalse", 96)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power0.5-interceptFalse|AR1|UsePTrue", 97)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power2.0-interceptFalse|AR1|UsePFalse", 98)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power2.0-interceptFalse|AR1|UsePTrue", 99)>
    <DataRow("discrete-Walsh64x4-Gaussian-Identity-power0.5-interceptTrue|Toeplitz|UsePFalse", 100)>
    <DataRow("discrete-Walsh64x4-Gaussian-Identity-power0.5-interceptTrue|Toeplitz|UsePTrue", 101)>
    <DataRow("discrete-Walsh64x4-Gaussian-Log-power0.5-interceptTrue|Toeplitz|UsePFalse", 102)>
    <DataRow("discrete-Walsh64x4-Gaussian-Log-power0.5-interceptTrue|Toeplitz|UsePTrue", 103)>
    <DataRow("discrete-Walsh64x4-Gaussian-Inverse-power0.5-interceptTrue|Toeplitz|UsePFalse", 104)>
    <DataRow("discrete-Walsh64x4-Gaussian-Inverse-power0.5-interceptTrue|Toeplitz|UsePTrue", 105)>
    <DataRow("discrete-Walsh64x4-Gaussian-Sqrt-power0.5-interceptTrue|Toeplitz|UsePFalse", 106)>
    <DataRow("discrete-Walsh64x4-Gaussian-Sqrt-power0.5-interceptTrue|Toeplitz|UsePTrue", 107)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power0.5-interceptTrue|Toeplitz|UsePFalse", 108)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power0.5-interceptTrue|Toeplitz|UsePTrue", 109)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power2.0-interceptTrue|Toeplitz|UsePFalse", 110)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power2.0-interceptTrue|Toeplitz|UsePTrue", 111)>
    <DataRow("discrete-Walsh64x4-Binomial-Logit-power0.5-interceptTrue|Toeplitz|UsePFalse", 112)>
    <DataRow("discrete-Walsh64x4-Binomial-Logit-power0.5-interceptTrue|Toeplitz|UsePTrue", 113)>
    <DataRow("discrete-Walsh64x4-Binomial-Probit-power0.5-interceptTrue|Toeplitz|UsePFalse", 114)>
    <DataRow("discrete-Walsh64x4-Binomial-Probit-power0.5-interceptTrue|Toeplitz|UsePTrue", 115)>
    <DataRow("discrete-Walsh64x4-Binomial-Log-power0.5-interceptTrue|Toeplitz|UsePFalse", 116)>
    <DataRow("discrete-Walsh64x4-Binomial-Log-power0.5-interceptTrue|Toeplitz|UsePTrue", 117)>
    <DataRow("discrete-Walsh64x4-Binomial-Identity-power0.5-interceptTrue|Toeplitz|UsePFalse", 118)>
    <DataRow("discrete-Walsh64x4-Binomial-Identity-power0.5-interceptTrue|Toeplitz|UsePTrue", 119)>
    <DataRow("discrete-Walsh64x4-Poisson-Log-power0.5-interceptTrue|Toeplitz|UsePFalse", 120)>
    <DataRow("discrete-Walsh64x4-Poisson-Log-power0.5-interceptTrue|Toeplitz|UsePTrue", 121)>
    <DataRow("discrete-Walsh64x4-Poisson-Identity-power0.5-interceptTrue|Toeplitz|UsePFalse", 122)>
    <DataRow("discrete-Walsh64x4-Poisson-Identity-power0.5-interceptTrue|Toeplitz|UsePTrue", 123)>
    <DataRow("discrete-Walsh64x4-Poisson-Sqrt-power0.5-interceptTrue|Toeplitz|UsePFalse", 124)>
    <DataRow("discrete-Walsh64x4-Poisson-Sqrt-power0.5-interceptTrue|Toeplitz|UsePTrue", 125)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power0.5-interceptTrue|Toeplitz|UsePFalse", 126)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power0.5-interceptTrue|Toeplitz|UsePTrue", 127)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power2.0-interceptTrue|Toeplitz|UsePFalse", 128)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power2.0-interceptTrue|Toeplitz|UsePTrue", 129)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Log-power0.5-interceptTrue|Toeplitz|UsePFalse", 130)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Log-power0.5-interceptTrue|Toeplitz|UsePTrue", 131)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Identity-power0.5-interceptTrue|Toeplitz|UsePFalse", 132)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Identity-power0.5-interceptTrue|Toeplitz|UsePTrue", 133)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power0.5-interceptTrue|Toeplitz|UsePFalse", 134)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power0.5-interceptTrue|Toeplitz|UsePTrue", 135)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power2.0-interceptTrue|Toeplitz|UsePFalse", 136)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power2.0-interceptTrue|Toeplitz|UsePTrue", 137)>
    <DataRow("discrete-Walsh64x4-Gamma-Log-power0.5-interceptTrue|Toeplitz|UsePFalse", 138)>
    <DataRow("discrete-Walsh64x4-Gamma-Log-power0.5-interceptTrue|Toeplitz|UsePTrue", 139)>
    <DataRow("discrete-Walsh64x4-Gamma-Identity-power0.5-interceptTrue|Toeplitz|UsePFalse", 140)>
    <DataRow("discrete-Walsh64x4-Gamma-Identity-power0.5-interceptTrue|Toeplitz|UsePTrue", 141)>
    <DataRow("discrete-Walsh64x4-Gamma-Inverse-power0.5-interceptTrue|Toeplitz|UsePFalse", 142)>
    <DataRow("discrete-Walsh64x4-Gamma-Inverse-power0.5-interceptTrue|Toeplitz|UsePTrue", 143)>
    <DataRow("discrete-Walsh64x4-Gamma-Sqrt-power0.5-interceptTrue|Toeplitz|UsePFalse", 144)>
    <DataRow("discrete-Walsh64x4-Gamma-Sqrt-power0.5-interceptTrue|Toeplitz|UsePTrue", 145)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power0.5-interceptTrue|Toeplitz|UsePFalse", 146)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power0.5-interceptTrue|Toeplitz|UsePTrue", 147)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power2.0-interceptTrue|Toeplitz|UsePFalse", 148)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power2.0-interceptTrue|Toeplitz|UsePTrue", 149)>
    <DataRow("discrete-Walsh64x4-Gaussian-Identity-power0.5-interceptFalse|Toeplitz|UsePFalse", 150)>
    <DataRow("discrete-Walsh64x4-Gaussian-Identity-power0.5-interceptFalse|Toeplitz|UsePTrue", 151)>
    <DataRow("discrete-Walsh64x4-Gaussian-Log-power0.5-interceptFalse|Toeplitz|UsePFalse", 152)>
    <DataRow("discrete-Walsh64x4-Gaussian-Log-power0.5-interceptFalse|Toeplitz|UsePTrue", 153)>
    <DataRow("discrete-Walsh64x4-Gaussian-Inverse-power0.5-interceptFalse|Toeplitz|UsePFalse", 154)>
    <DataRow("discrete-Walsh64x4-Gaussian-Inverse-power0.5-interceptFalse|Toeplitz|UsePTrue", 155)>
    <DataRow("discrete-Walsh64x4-Gaussian-Sqrt-power0.5-interceptFalse|Toeplitz|UsePFalse", 156)>
    <DataRow("discrete-Walsh64x4-Gaussian-Sqrt-power0.5-interceptFalse|Toeplitz|UsePTrue", 157)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power0.5-interceptFalse|Toeplitz|UsePFalse", 158)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power0.5-interceptFalse|Toeplitz|UsePTrue", 159)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power2.0-interceptFalse|Toeplitz|UsePFalse", 160)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power2.0-interceptFalse|Toeplitz|UsePTrue", 161)>
    <DataRow("discrete-Walsh64x4-Binomial-Logit-power0.5-interceptFalse|Toeplitz|UsePFalse", 162)>
    <DataRow("discrete-Walsh64x4-Binomial-Logit-power0.5-interceptFalse|Toeplitz|UsePTrue", 163)>
    <DataRow("discrete-Walsh64x4-Binomial-Probit-power0.5-interceptFalse|Toeplitz|UsePFalse", 164)>
    <DataRow("discrete-Walsh64x4-Binomial-Probit-power0.5-interceptFalse|Toeplitz|UsePTrue", 165)>
    <DataRow("discrete-Walsh64x4-Binomial-Log-power0.5-interceptFalse|Toeplitz|UsePFalse", 166)>
    <DataRow("discrete-Walsh64x4-Binomial-Log-power0.5-interceptFalse|Toeplitz|UsePTrue", 167)>
    <DataRow("discrete-Walsh64x4-Binomial-Identity-power0.5-interceptFalse|Toeplitz|UsePFalse", 168)>
    <DataRow("discrete-Walsh64x4-Binomial-Identity-power0.5-interceptFalse|Toeplitz|UsePTrue", 169)>
    <DataRow("discrete-Walsh64x4-Poisson-Log-power0.5-interceptFalse|Toeplitz|UsePFalse", 170)>
    <DataRow("discrete-Walsh64x4-Poisson-Log-power0.5-interceptFalse|Toeplitz|UsePTrue", 171)>
    <DataRow("discrete-Walsh64x4-Poisson-Identity-power0.5-interceptFalse|Toeplitz|UsePFalse", 172)>
    <DataRow("discrete-Walsh64x4-Poisson-Identity-power0.5-interceptFalse|Toeplitz|UsePTrue", 173)>
    <DataRow("discrete-Walsh64x4-Poisson-Sqrt-power0.5-interceptFalse|Toeplitz|UsePFalse", 174)>
    <DataRow("discrete-Walsh64x4-Poisson-Sqrt-power0.5-interceptFalse|Toeplitz|UsePTrue", 175)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power0.5-interceptFalse|Toeplitz|UsePFalse", 176)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power0.5-interceptFalse|Toeplitz|UsePTrue", 177)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power2.0-interceptFalse|Toeplitz|UsePFalse", 178)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power2.0-interceptFalse|Toeplitz|UsePTrue", 179)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Log-power0.5-interceptFalse|Toeplitz|UsePFalse", 180)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Log-power0.5-interceptFalse|Toeplitz|UsePTrue", 181)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Identity-power0.5-interceptFalse|Toeplitz|UsePFalse", 182)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Identity-power0.5-interceptFalse|Toeplitz|UsePTrue", 183)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power0.5-interceptFalse|Toeplitz|UsePFalse", 184)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power0.5-interceptFalse|Toeplitz|UsePTrue", 185)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power2.0-interceptFalse|Toeplitz|UsePFalse", 186)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power2.0-interceptFalse|Toeplitz|UsePTrue", 187)>
    <DataRow("discrete-Walsh64x4-Gamma-Log-power0.5-interceptFalse|Toeplitz|UsePFalse", 188)>
    <DataRow("discrete-Walsh64x4-Gamma-Log-power0.5-interceptFalse|Toeplitz|UsePTrue", 189)>
    <DataRow("discrete-Walsh64x4-Gamma-Identity-power0.5-interceptFalse|Toeplitz|UsePFalse", 190)>
    <DataRow("discrete-Walsh64x4-Gamma-Identity-power0.5-interceptFalse|Toeplitz|UsePTrue", 191)>
    <DataRow("discrete-Walsh64x4-Gamma-Inverse-power0.5-interceptFalse|Toeplitz|UsePFalse", 192)>
    <DataRow("discrete-Walsh64x4-Gamma-Inverse-power0.5-interceptFalse|Toeplitz|UsePTrue", 193)>
    <DataRow("discrete-Walsh64x4-Gamma-Sqrt-power0.5-interceptFalse|Toeplitz|UsePFalse", 194)>
    <DataRow("discrete-Walsh64x4-Gamma-Sqrt-power0.5-interceptFalse|Toeplitz|UsePTrue", 195)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power0.5-interceptFalse|Toeplitz|UsePFalse", 196)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power0.5-interceptFalse|Toeplitz|UsePTrue", 197)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power2.0-interceptFalse|Toeplitz|UsePFalse", 198)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power2.0-interceptFalse|Toeplitz|UsePTrue", 199)>
    <DataRow("discrete-Walsh64x4-Gaussian-Identity-power0.5-interceptTrue|Unstructured|UsePFalse", 200)>
    <DataRow("discrete-Walsh64x4-Gaussian-Identity-power0.5-interceptTrue|Unstructured|UsePTrue", 201)>
    <DataRow("discrete-Walsh64x4-Gaussian-Log-power0.5-interceptTrue|Unstructured|UsePFalse", 202)>
    <DataRow("discrete-Walsh64x4-Gaussian-Log-power0.5-interceptTrue|Unstructured|UsePTrue", 203)>
    <DataRow("discrete-Walsh64x4-Gaussian-Inverse-power0.5-interceptTrue|Unstructured|UsePFalse", 204)>
    <DataRow("discrete-Walsh64x4-Gaussian-Inverse-power0.5-interceptTrue|Unstructured|UsePTrue", 205)>
    <DataRow("discrete-Walsh64x4-Gaussian-Sqrt-power0.5-interceptTrue|Unstructured|UsePFalse", 206)>
    <DataRow("discrete-Walsh64x4-Gaussian-Sqrt-power0.5-interceptTrue|Unstructured|UsePTrue", 207)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power0.5-interceptTrue|Unstructured|UsePFalse", 208)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power0.5-interceptTrue|Unstructured|UsePTrue", 209)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power2.0-interceptTrue|Unstructured|UsePFalse", 210)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power2.0-interceptTrue|Unstructured|UsePTrue", 211)>
    <DataRow("discrete-Walsh64x4-Binomial-Logit-power0.5-interceptTrue|Unstructured|UsePFalse", 212)>
    <DataRow("discrete-Walsh64x4-Binomial-Logit-power0.5-interceptTrue|Unstructured|UsePTrue", 213)>
    <DataRow("discrete-Walsh64x4-Binomial-Probit-power0.5-interceptTrue|Unstructured|UsePFalse", 214)>
    <DataRow("discrete-Walsh64x4-Binomial-Probit-power0.5-interceptTrue|Unstructured|UsePTrue", 215)>
    <DataRow("discrete-Walsh64x4-Binomial-Log-power0.5-interceptTrue|Unstructured|UsePFalse", 216)>
    <DataRow("discrete-Walsh64x4-Binomial-Log-power0.5-interceptTrue|Unstructured|UsePTrue", 217)>
    <DataRow("discrete-Walsh64x4-Binomial-Identity-power0.5-interceptTrue|Unstructured|UsePFalse", 218)>
    <DataRow("discrete-Walsh64x4-Binomial-Identity-power0.5-interceptTrue|Unstructured|UsePTrue", 219)>
    <DataRow("discrete-Walsh64x4-Poisson-Log-power0.5-interceptTrue|Unstructured|UsePFalse", 220)>
    <DataRow("discrete-Walsh64x4-Poisson-Log-power0.5-interceptTrue|Unstructured|UsePTrue", 221)>
    <DataRow("discrete-Walsh64x4-Poisson-Identity-power0.5-interceptTrue|Unstructured|UsePFalse", 222)>
    <DataRow("discrete-Walsh64x4-Poisson-Identity-power0.5-interceptTrue|Unstructured|UsePTrue", 223)>
    <DataRow("discrete-Walsh64x4-Poisson-Sqrt-power0.5-interceptTrue|Unstructured|UsePFalse", 224)>
    <DataRow("discrete-Walsh64x4-Poisson-Sqrt-power0.5-interceptTrue|Unstructured|UsePTrue", 225)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power0.5-interceptTrue|Unstructured|UsePFalse", 226)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power0.5-interceptTrue|Unstructured|UsePTrue", 227)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power2.0-interceptTrue|Unstructured|UsePFalse", 228)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power2.0-interceptTrue|Unstructured|UsePTrue", 229)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Log-power0.5-interceptTrue|Unstructured|UsePFalse", 230)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Log-power0.5-interceptTrue|Unstructured|UsePTrue", 231)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Identity-power0.5-interceptTrue|Unstructured|UsePFalse", 232)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Identity-power0.5-interceptTrue|Unstructured|UsePTrue", 233)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power0.5-interceptTrue|Unstructured|UsePFalse", 234)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power0.5-interceptTrue|Unstructured|UsePTrue", 235)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power2.0-interceptTrue|Unstructured|UsePFalse", 236)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power2.0-interceptTrue|Unstructured|UsePTrue", 237)>
    <DataRow("discrete-Walsh64x4-Gamma-Log-power0.5-interceptTrue|Unstructured|UsePFalse", 238)>
    <DataRow("discrete-Walsh64x4-Gamma-Log-power0.5-interceptTrue|Unstructured|UsePTrue", 239)>
    <DataRow("discrete-Walsh64x4-Gamma-Identity-power0.5-interceptTrue|Unstructured|UsePFalse", 240)>
    <DataRow("discrete-Walsh64x4-Gamma-Identity-power0.5-interceptTrue|Unstructured|UsePTrue", 241)>
    <DataRow("discrete-Walsh64x4-Gamma-Inverse-power0.5-interceptTrue|Unstructured|UsePFalse", 242)>
    <DataRow("discrete-Walsh64x4-Gamma-Inverse-power0.5-interceptTrue|Unstructured|UsePTrue", 243)>
    <DataRow("discrete-Walsh64x4-Gamma-Sqrt-power0.5-interceptTrue|Unstructured|UsePFalse", 244)>
    <DataRow("discrete-Walsh64x4-Gamma-Sqrt-power0.5-interceptTrue|Unstructured|UsePTrue", 245)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power0.5-interceptTrue|Unstructured|UsePFalse", 246)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power0.5-interceptTrue|Unstructured|UsePTrue", 247)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power2.0-interceptTrue|Unstructured|UsePFalse", 248)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power2.0-interceptTrue|Unstructured|UsePTrue", 249)>
    <DataRow("discrete-Walsh64x4-Gaussian-Identity-power0.5-interceptFalse|Unstructured|UsePFalse", 250)>
    <DataRow("discrete-Walsh64x4-Gaussian-Identity-power0.5-interceptFalse|Unstructured|UsePTrue", 251)>
    <DataRow("discrete-Walsh64x4-Gaussian-Log-power0.5-interceptFalse|Unstructured|UsePFalse", 252)>
    <DataRow("discrete-Walsh64x4-Gaussian-Log-power0.5-interceptFalse|Unstructured|UsePTrue", 253)>
    <DataRow("discrete-Walsh64x4-Gaussian-Inverse-power0.5-interceptFalse|Unstructured|UsePFalse", 254)>
    <DataRow("discrete-Walsh64x4-Gaussian-Inverse-power0.5-interceptFalse|Unstructured|UsePTrue", 255)>
    <DataRow("discrete-Walsh64x4-Gaussian-Sqrt-power0.5-interceptFalse|Unstructured|UsePFalse", 256)>
    <DataRow("discrete-Walsh64x4-Gaussian-Sqrt-power0.5-interceptFalse|Unstructured|UsePTrue", 257)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power0.5-interceptFalse|Unstructured|UsePFalse", 258)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power0.5-interceptFalse|Unstructured|UsePTrue", 259)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power2.0-interceptFalse|Unstructured|UsePFalse", 260)>
    <DataRow("discrete-Walsh64x4-Gaussian-Power-power2.0-interceptFalse|Unstructured|UsePTrue", 261)>
    <DataRow("discrete-Walsh64x4-Binomial-Logit-power0.5-interceptFalse|Unstructured|UsePFalse", 262)>
    <DataRow("discrete-Walsh64x4-Binomial-Logit-power0.5-interceptFalse|Unstructured|UsePTrue", 263)>
    <DataRow("discrete-Walsh64x4-Binomial-Probit-power0.5-interceptFalse|Unstructured|UsePFalse", 264)>
    <DataRow("discrete-Walsh64x4-Binomial-Probit-power0.5-interceptFalse|Unstructured|UsePTrue", 265)>
    <DataRow("discrete-Walsh64x4-Binomial-Log-power0.5-interceptFalse|Unstructured|UsePFalse", 266)>
    <DataRow("discrete-Walsh64x4-Binomial-Log-power0.5-interceptFalse|Unstructured|UsePTrue", 267)>
    <DataRow("discrete-Walsh64x4-Binomial-Identity-power0.5-interceptFalse|Unstructured|UsePFalse", 268)>
    <DataRow("discrete-Walsh64x4-Binomial-Identity-power0.5-interceptFalse|Unstructured|UsePTrue", 269)>
    <DataRow("discrete-Walsh64x4-Poisson-Log-power0.5-interceptFalse|Unstructured|UsePFalse", 270)>
    <DataRow("discrete-Walsh64x4-Poisson-Log-power0.5-interceptFalse|Unstructured|UsePTrue", 271)>
    <DataRow("discrete-Walsh64x4-Poisson-Identity-power0.5-interceptFalse|Unstructured|UsePFalse", 272)>
    <DataRow("discrete-Walsh64x4-Poisson-Identity-power0.5-interceptFalse|Unstructured|UsePTrue", 273)>
    <DataRow("discrete-Walsh64x4-Poisson-Sqrt-power0.5-interceptFalse|Unstructured|UsePFalse", 274)>
    <DataRow("discrete-Walsh64x4-Poisson-Sqrt-power0.5-interceptFalse|Unstructured|UsePTrue", 275)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power0.5-interceptFalse|Unstructured|UsePFalse", 276)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power0.5-interceptFalse|Unstructured|UsePTrue", 277)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power2.0-interceptFalse|Unstructured|UsePFalse", 278)>
    <DataRow("discrete-Walsh64x4-Poisson-Power-power2.0-interceptFalse|Unstructured|UsePTrue", 279)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Log-power0.5-interceptFalse|Unstructured|UsePFalse", 280)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Log-power0.5-interceptFalse|Unstructured|UsePTrue", 281)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Identity-power0.5-interceptFalse|Unstructured|UsePFalse", 282)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Identity-power0.5-interceptFalse|Unstructured|UsePTrue", 283)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power0.5-interceptFalse|Unstructured|UsePFalse", 284)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power0.5-interceptFalse|Unstructured|UsePTrue", 285)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power2.0-interceptFalse|Unstructured|UsePFalse", 286)>
    <DataRow("discrete-Walsh64x4-NegativeBinomial-Power-power2.0-interceptFalse|Unstructured|UsePTrue", 287)>
    <DataRow("discrete-Walsh64x4-Gamma-Log-power0.5-interceptFalse|Unstructured|UsePFalse", 288)>
    <DataRow("discrete-Walsh64x4-Gamma-Log-power0.5-interceptFalse|Unstructured|UsePTrue", 289)>
    <DataRow("discrete-Walsh64x4-Gamma-Identity-power0.5-interceptFalse|Unstructured|UsePFalse", 290)>
    <DataRow("discrete-Walsh64x4-Gamma-Identity-power0.5-interceptFalse|Unstructured|UsePTrue", 291)>
    <DataRow("discrete-Walsh64x4-Gamma-Inverse-power0.5-interceptFalse|Unstructured|UsePFalse", 292)>
    <DataRow("discrete-Walsh64x4-Gamma-Inverse-power0.5-interceptFalse|Unstructured|UsePTrue", 293)>
    <DataRow("discrete-Walsh64x4-Gamma-Sqrt-power0.5-interceptFalse|Unstructured|UsePFalse", 294)>
    <DataRow("discrete-Walsh64x4-Gamma-Sqrt-power0.5-interceptFalse|Unstructured|UsePTrue", 295)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power0.5-interceptFalse|Unstructured|UsePFalse", 296)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power0.5-interceptFalse|Unstructured|UsePTrue", 297)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power2.0-interceptFalse|Unstructured|UsePFalse", 298)>
    <DataRow("discrete-Walsh64x4-Gamma-Power-power2.0-interceptFalse|Unstructured|UsePTrue", 299)>
    Public Sub IndependentFullJointFieldsAcrossWeightedStructures(id As String, rowIndex As Integer)
        CheckReferenceCase(id, rowIndex, False)
    End Sub

    'Positive sparse-cell and mixed-singleton fixtures supplement the identified
    'balanced/unbalanced main panels. Unresolved old root attempts remain OPEN.
    <DataTestMethod>
    <DataRow("prospective-positive-AR-mixed-singleton-L0-allweight-denominator|AR1|UsePTrue", 0)>
    <DataRow("prospective-positive-T-UN-sparse-N-less-p-fallback|Toeplitz|UsePTrue", 1)>
    <DataRow("prospective-positive-Toeplitz-N-equal-p-cell-omission-identified-lag|Toeplitz|UsePTrue", 2)>
    <DataRow("prospective-analytic-UN-N-less-p-6paired-clusters-full-indicator-nointercept|Unstructured|UsePTrue", 3)>
    Public Sub IndependentPositiveSparseAndSingletonAssociationFields(id As String, rowIndex As Integer)
        CheckReferenceCase(id, rowIndex, True)
    End Sub

    Private Sub CheckReferenceCase(id As String, rowIndex As Integer, edge As Boolean)
        Dim folder As String = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "GeeWeightedReferences")
        Dim row() As String = ReferenceFixtureLines.ReadLine(Path.Combine(folder, If(edge, "full-structure-edge-case-fields.tsv", "full-structure-case-fields.tsv")), rowIndex).Split(Convert.ToChar(9))
        Assert.AreEqual(id, row(0))
        Dim inputRow() As String = File.ReadLines(Path.Combine(folder, If(edge, "full-structure-edge-inputs.tsv", "full-structure-inputs.tsv"))).Single(Function(line) line.StartsWith(row(1) & Convert.ToChar(9), StringComparison.Ordinal)).Split(Convert.ToChar(9))
        Dim input() As String = inputRow(1).Split(";"c), expected() As String = row(4).Split(";"c)
        Dim family As Family
        Select Case input(0)
            Case "Gaussian" : family = New Gaussian()
            Case "Gamma" : family = New Gamma()
            Case "Poisson" : family = New Poisson()
            Case "Binomial" : family = New Binomial()
            Case "NegativeBinomial" : family = New NegativeBinomial(0.8R)
            Case Else : Throw New InvalidOperationException(input(0))
        End Select
        Dim link As Link
        Select Case input(1)
            Case "Identity" : link = New Identity()
            Case "Log" : link = New Log()
            Case "Inverse" : link = New Inverse()
            Case "Sqrt" : link = New Sqrt()
            Case "Logit" : link = New Logit()
            Case "Probit" : link = New Probit()
            Case "Power" : link = New Power(Double.Parse(input(2), CultureInfo.InvariantCulture))
            Case Else : Throw New InvalidOperationException(input(1))
        End Select
        Dim intercept As Boolean = Boolean.Parse(input(3)), n As Integer = Integer.Parse(input(4), CultureInfo.InvariantCulture), columns As Integer = Integer.Parse(input(5), CultureInfo.InvariantCulture)
        Dim y() As Double = Parse(input(6)), predictors() As Double = Parse(input(7)), groups() As Object = input(8).Split(","c).Cast(Of Object)().ToArray()
        Dim data(n - 1, columns) As Double
        For i As Integer = 0 To n - 1
            data(i, 0) = y(i)
            For j As Integer = 0 To columns - 1 : data(i, j + 1) = predictors(i * columns + j) : Next
        Next
        Dim working As GEEcovStruct = GEEcovStructUtils.createGEEcovMat(row(3))
        Dim model As New GEE(family, link, working, "Robust")
        model.SetDataWithDesign(data, groups, intercept, Parse(input(12)).Select(Function(value) CInt(value)).ToArray(), Parse(input(9)), Parse(input(10)), Parse(input(11)))
        model.setVarNames(New String() {"y"}.Concat(Enumerable.Range(1, columns).Select(Function(value) "x" & value)).ToArray(), "cluster", "offset", "case weights", "time")
        model.settingInputs(0.05R, 1000, 0.0000000000001R, Boolean.Parse(row(2))) : model.bComputeResiduals = True
        model.Fit(False)
        TestContext.WriteLine("FULL_STRUCTURE_STATE|id={0}|diagnostics={1}", id, String.Join(" || ", model.Diagnostics))
        Assert.AreEqual("True", Convert.ToString(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Converged?"), 0), CultureInfo.InvariantCulture))
        Vector("beta", Parse(expected(0)), model.results.Coeffs_est)
        Dim scalar() As Double = Parse(expected(1))
        Check("phi", scalar(0), Convert.ToDouble(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Scale"), 0), CultureInfo.InvariantCulture))
        Check("QL", scalar(1), Convert.ToDouble(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Quasi Likelihood"), 0), CultureInfo.InvariantCulture))
        If row(3) = "AR1" Then
            'The existing raw dependence query exposes scalar rho for AR;
            'its full independently authored raw matrix has rho at [0,1].
            Dim raw(,) As Double = working.DepParams(model, False)
            Assert.AreEqual(1, raw.GetLength(0)) : Assert.AreEqual(1, raw.GetLength(1))
            Check("rawRho", Parse(expected(2))(1), raw(0, 0))
        Else
            MatrixFields("rawR", Parse(expected(2)), working.DepParams(model, False))
        End If
        MatrixFields("effectiveR", Parse(expected(3)), model.WorkingCorrelationMatrix)
        Dim expectedBlocks() As Double = Parse(expected(4)), start As Integer = 0, cached = model.CachedMeans
        For group As Integer = 0 To model.NoGroup - 1
            Dim actual(,) As Double = working.covarianceMatrix(cached(group).Item1, model, group)
            MatrixFields("clusterR" & group, expectedBlocks.Skip(start).Take(actual.Length).ToArray(), actual) : start += actual.Length
        Next
        Assert.AreEqual(expectedBlocks.Length, start)
        Dim kinds() As String = {"Robust", "Naive", "Bias Reduced"}
        For mode As Integer = 0 To 2
            Dim actual(,) As Double = model.GetParameterCovarianceMatrix(kinds(mode))
            MatrixFields("cov" & kinds(mode), Parse(expected(5 + mode)), actual)
            For i As Integer = 0 To model.Nparams - 1
                For j As Integer = 0 To model.Nparams - 1
                    Assert.IsTrue(Math.Abs(actual(i, j) - actual(j, i)) <= 0.000000000001R + 0.000000000001R * Math.Abs(actual(i, j)), "Frozen covariance symmetry budget.")
                Next
            Next
            Dim minimum As Double = MinimumSymmetricEigenvalue(actual)
            TestContext.WriteLine("FULL_STRUCTURE_PSD|{0}|minimumEigenvalue={1:R}", kinds(mode), minimum)
            Assert.IsTrue(minimum >= -0.000000000001R, "Frozen signed covariance PSD eigenvalue budget.")
        Next
        Vector("SE", Parse(expected(8)), model.results.Coeffs_SEs) : Vector("z", Parse(expected(9)), model.results.Coeffs_Zstat)
        Vector("pvalue", Parse(expected(10)), model.results.Coeffs_PvaluesZ) : Vector("CIlo", Parse(expected(11)), model.results.Coeffs_CIlowZ) : Vector("CIhi", Parse(expected(12)), model.results.Coeffs_CIhighZ)
        Vector("mu", Parse(expected(13)), model.PredictedResponsesInInputOrder) : Vector("eta", Parse(expected(14)), model.LinearPredictors)
        Vector("resRaw", Parse(expected(15)), model.RawResiduals) : Vector("resPearson", Parse(expected(16)), model.PearsonResiduals)
        Vector("resDeviance", Parse(expected(17)), model.DevianceResiduals) : Vector("resWorking", Parse(expected(18)), model.WorkingResiduals)
        Vector("resScaledPearson", Parse(expected(19)), model.ScaledPearsonResiduals) : Vector("resScaledDeviance", Parse(expected(20)), model.ScaledDevianceResiduals)
        model.Residuals(useWeights:=True, scaleResiduals:=False)
        Vector("resWeightedPearson", Parse(expected(21)), model.PearsonResiduals) : Vector("resWeightedDeviance", Parse(expected(22)), model.DevianceResiduals) : Vector("resWeightedWorking", Parse(expected(23)), model.WorkingResiduals)
        Dim rank() As Double = Parse(expected(24))
        Assert.AreEqual(CInt(rank(0)), model.ClusterScoreNumericRank) : Assert.AreEqual(CInt(rank(1)), model.StationaryRobustRankUpperBound)
        Assert.IsTrue(model.FullRankRobustJointInferenceAvailable) : Assert.AreEqual(intercept, model.results.bIntercept)
        Assert.AreEqual(row(3) = "AR1", model.WorkingCorrelationUsesObservationPositions)
        Assert.IsTrue(model.Diagnostics.Any(Function(value) value.Contains("Weighted QIC/QICu are unavailable")))
    End Sub
End Class
