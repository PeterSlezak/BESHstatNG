Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Security.Cryptography
Imports System.Text
Imports BESHStatNG.Core
Imports BESHStatNG.Core.survival
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

' New prospective expectations from independent subject-level conditional arithmetic.
' Original frozen fixtures and their original comparator remain immutable.
Public NotInheritable Class WeightedLogrankWorkflowReference
    Private Const ReferenceHash As String = "74d2cfda30e68cef71fca6d57afb12de15f00b8a3b40e17ca352bbf3769b2d49"
    Private Const OriginalCellPinsHash As String = "73c7f7fa952c3fe7dca405107cb29fc85bf2ed511197640489c4087f857a3d53"
    Private Shared ReadOnly FieldSeparator As Char = Convert.ToChar(9)

    Private Shared Function ReferencePath(name As String) As String
        Return Path.Combine(RegressionWorkflowFixture.Root(), "BESHStat.Excel.Common.Tests", "TestData", "SurvivalWorkflow", name)
    End Function

    Private Shared Function HashFile(file As String) As String
        Using algorithm = SHA256.Create()
            Return BitConverter.ToString(algorithm.ComputeHash(System.IO.File.ReadAllBytes(file))).Replace("-", "").ToLowerInvariant()
        End Using
    End Function

    Private Shared Function ReferenceRows() As String()()
        Dim file = ReferencePath("WeightedLogrankReference.tsv")
        Assert.AreEqual(ReferenceHash, HashFile(file), "Independent reference bytes must retain their authenticated identity.")
        Return System.IO.File.ReadAllLines(file).Skip(1).Select(Function(line) line.Split(FieldSeparator)).ToArray()
    End Function

    Public Shared Function CorrectedCases() As IEnumerable(Of Object())
        Return ReferenceRows().Select(Function(row) New Object() {row(0)})
    End Function

    Public Shared Function UnchangedCases() As IEnumerable(Of Object())
        Dim corrected As New HashSet(Of String)(ReferenceRows().Select(Function(row) row(0)), StringComparer.Ordinal)
        ' Exact retirement of fourteen independently corrected keys from these two
        ' active original methods; the original shared Cases source is unchanged.
        Return SurvivalWorkflowFixture.Cases().Where(Function(row) Not corrected.Contains(CStr(row(0))))
    End Function

    Private Shared Function Number(text As String) As Double
        Return Double.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture)
    End Function

    Private Shared Function Replacement(reference As String(), row As Integer) As String
        If row = 5 Then
            ' Independent endpoints; preserve the established Single display
            ' contract and actual runtime/culture formatting without calling the
            ' production formatter or deriving expectations from the subject.
            Dim lower = CSng(Number(reference(4))), upper = CSng(Number(reference(5)))
            Dim value = lower.ToString(CultureInfo.CurrentCulture) & " to " & upper.ToString(CultureInfo.CurrentCulture)
            Return "String:" & Convert.ToBase64String(Encoding.UTF8.GetBytes(value))
        End If
        Dim column = If(row = 2, 1, If(row = 3, 2, 3))
        Return "D:" & Number(reference(column)).ToString("R", CultureInfo.InvariantCulture)
    End Function

    Public Shared Function CorrectedExpected(key As String, culture As String, ByRef original As String()) As String()
        Dim reference = ReferenceRows().Single(Function(row) String.Equals(row(0), key, StringComparison.Ordinal))
        Dim file = Path.Combine(RegressionWorkflowFixture.Root(), "evidence", "04A13", "baselines", SurvivalWorkflowFixture.FileName(key, culture))
        Dim runtime = If(Environment.Version.Major < 5, "net48", "net10.0")
        Dim pinFile = ReferencePath("WeightedLogrankOriginalCellPins.tsv")
        Assert.AreEqual(OriginalCellPinsHash, HashFile(pinFile), "Original-cell provenance bytes changed.")
        Dim pins = System.IO.File.ReadAllLines(pinFile).Skip(1).Select(Function(line) line.Split(FieldSeparator)).
            Where(Function(row) row(0) = runtime AndAlso row(1) = key AndAlso row(2) = culture).ToArray()
        Assert.AreEqual(If(key.EndsWith("|three", StringComparison.Ordinal), 2, 4), pins.Length)
        Assert.AreEqual(pins(0)(3), HashFile(file), "Original physical fixture bytes changed; do not rebaseline them.")
        original = System.IO.File.ReadAllLines(file)
        Dim expected = DirectCast(original.Clone(), String())
        Assert.AreEqual(Integer.Parse(pins(0)(4), CultureInfo.InvariantCulture), original.Length)
        Assert.AreEqual("04A13-Core-NOT_GOLDEN", original(0))
        Assert.AreEqual(key, original(1))
        Dim tables = original.Select(Function(line, index) New With {.Line = line, .Index = index}).
            Where(Function(item) item.Line.StartsWith("TABLE ", StringComparison.Ordinal)).ToArray()
        For Each pin In pins
            Dim table = Integer.Parse(pin(5), CultureInfo.InvariantCulture), row = Integer.Parse(pin(6), CultureInfo.InvariantCulture)
            Dim column = Integer.Parse(pin(7), CultureInfo.InvariantCulture), line = Integer.Parse(pin(8), CultureInfo.InvariantCulture)
            Dim start = tables(table).Index, shape = original(start + 1).Split(" "c)
            Assert.AreEqual(2, Integer.Parse(shape(1), CultureInfo.InvariantCulture))
            Assert.AreEqual(start + 2 + row * 2 + column, line)
            Assert.AreEqual(1, column)
            Assert.IsTrue(row >= 2 AndAlso row <= If(pins.Length = 2, 3, 5))
            Assert.AreEqual(pin(9), original(line), "Exact original assertion cell must remain resolvable.")
            expected(line) = Replacement(reference, row)
        Next
        ' Controlled old-result probe: every old risk-set output must be rejected
        ' by the prospective expectations with the unchanged original comparator.
        Dim oldSnapshot = original
        Assert.ThrowsException(Of AssertFailedException)(Sub() LinearBinomialRegressionFixture.AssertCapture(expected, oldSnapshot, key & " old risk-set probe"))
        Return expected
    End Function
End Class

<TestClass>
Public Class WeightedLogrankWorkflowTests
    <DataTestMethod><DynamicData(NameOf(WeightedLogrankWorkflowReference.CorrectedCases), GetType(WeightedLogrankWorkflowReference), DynamicDataSourceType.Method)>
    Public Sub CorrectedCoreRiskSetsPreserveAllOtherTablesCurvesAndSourceRows(key As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            For Each culture In {"", "sk-SK"}
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
                Dim original As String() = Nothing
                Dim expected = WeightedLogrankWorkflowReference.CorrectedExpected(key, culture, original)
                Dim actual = SurvivalWorkflowFixture.Snapshot(key)
                LinearBinomialRegressionFixture.AssertCapture(expected, actual, key)
            Next
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <DataTestMethod><DynamicData(NameOf(WeightedLogrankWorkflowReference.CorrectedCases), GetType(WeightedLogrankWorkflowReference), DynamicDataSourceType.Method)>
    Public Sub CorrectedCommonRiskSetsPreserveAllOtherReportsCurvesAndSourceRows(key As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            For Each culture In {"", "sk-SK"}
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
                Dim original As String() = Nothing
                Dim expected = WeightedLogrankWorkflowReference.CorrectedExpected(key, culture, original)
                Dim intent = SurvivalWorkflowRequests.Km(key)
                Assert.IsTrue(intent.Validation.IsValid)
                Dim model = intent.Execute()
                Dim report = SurvivalReportPolicy.Compose(intent, model.wrapResults())
                Dim actual = SurvivalWorkflowFixture.Snapshot(key, kmModel:=model, projectedTables:=report.LegacyTables())
                Assert.AreEqual(1, report.BlankRowsBetweenTables)
                LinearBinomialRegressionFixture.AssertCapture(expected, actual, key)
            Next
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub
End Class
