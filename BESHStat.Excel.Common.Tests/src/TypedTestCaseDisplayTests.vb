Option Explicit On
Option Strict On
Imports System
Imports System.Globalization
Imports System.Reflection
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class TypedTestCaseDisplayTests
    Public Shared Sub Sample(value As String)
    End Sub
    Public Shared Sub Pair(name As String, value As String)
    End Sub

    <DataTestMethod><DataRow("")><DataRow("en-US")><DataRow("sk-SK")>
    Public Sub TypedNamesSeparateNullEmptyTextUnicodeAndScalarBits(culture As String)
        Dim prior = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Assert.AreEqual("M [null]", TypedTestCaseDisplay.TypedName("M", {Nothing}))
            Assert.AreEqual("M [string:0:]", TypedTestCaseDisplay.TypedName("M", {""}))
            Assert.AreEqual("M [string:1:0020]", TypedTestCaseDisplay.TypedName("M", {" "}))
            Assert.AreEqual("M [string:4:006E0075006C006C]", TypedTestCaseDisplay.TypedName("M", {"null"}))
            Assert.AreEqual("M [string:2:017D03B1]", TypedTestCaseDisplay.TypedName("M", {New String({Convert.ToChar(&H17D), Convert.ToChar(&H3B1)})}))
            Assert.AreEqual("M [string:1:D800]", TypedTestCaseDisplay.TypedName("M", {New String(Convert.ToChar(&HD800), 1)}))
            Assert.AreEqual("M [int32:-7;boolean:true;binary64:0000000000000000;binary64:8000000000000000;binary32:00000000;binary32:80000000]",
                TypedTestCaseDisplay.TypedName("M", {-7, True, 0.0R, BitConverter.Int64BitsToDouble(Long.MinValue), 0.0F, BitConverter.ToSingle(BitConverter.GetBytes(Integer.MinValue), 0)}))
        Finally
            CultureInfo.CurrentCulture = prior
        End Try
    End Sub

    <TestMethod>
    Public Sub CallbackPreservesFrameworkDefaultsAndNeverMutatesInputs()
        Dim method = GetType(TypedTestCaseDisplayTests).GetMethod(NameOf(Pair)), rows = New Object() {"name", "ordinary"}
        Dim original = DirectCast(rows.Clone(), Object())
        Dim framework As New DynamicDataAttribute("__display_only__", DynamicDataSourceType.Method)
        Assert.AreEqual(framework.GetDisplayName(method, rows), TypedTestCaseDisplay.GetDisplayName(method, rows))
        CollectionAssert.AreEqual(original, rows)
        Dim eligible = New Object() {"name", Nothing}
        Assert.AreEqual(If(Environment.Version.Major < 5, TypedTestCaseDisplay.TypedName(method.Name, eligible), framework.GetDisplayName(method, eligible)), TypedTestCaseDisplay.GetDisplayName(method, eligible))
        Assert.IsNull(eligible(1))
        Dim cultureOnly = New Object() {"", "ordinary"}
        Assert.AreEqual(framework.GetDisplayName(method, cultureOnly), TypedTestCaseDisplay.GetDisplayName(method, cultureOnly))
    End Sub

    <TestMethod>
    Public Sub InvalidCallbackShapeAndUnsupportedScalarFailExplicitly()
        Dim method = GetType(TypedTestCaseDisplayTests).GetMethod(NameOf(Sample))
        Assert.ThrowsException(Of ArgumentNullException)(Sub() TypedTestCaseDisplay.GetDisplayName(Nothing, {"x"}))
        Assert.ThrowsException(Of ArgumentNullException)(Sub() TypedTestCaseDisplay.GetDisplayName(method, Nothing))
        Assert.ThrowsException(Of ArgumentException)(Sub() TypedTestCaseDisplay.GetDisplayName(method, {}))
        Assert.ThrowsException(Of ArgumentException)(Sub() TypedTestCaseDisplay.TypedName("M", {New Object()}))
    End Sub
End Class
