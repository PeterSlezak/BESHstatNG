Option Explicit On
Option Strict On
Imports System
Imports System.IO
Imports System.Linq
Imports System.Text.Json.Nodes
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class NamespaceSourceProvenanceTests
    <DataTestMethod>
    <DataRow("BESHStat.Excel.Common/src/Analysis/KruskalWallisApplicationService.vb")>
    <DataRow("BESHStat.Excel.Common/src/Analysis/OneWayAnovaApplicationService.vb")>
    <DataRow("BESHStat.Excel.Common/src/Analysis/SpreadsheetAnalysisContracts.vb")>
    <DataRow("BESHStat.Excel.Common/src/Input/GroupedNumericRangeParser.vb")>
    Public Sub NamespaceMigrationKeepsTheOriginalFixtureSourcePin(relative As String)
        Dim fixture = SpreadsheetTableReferenceFixture.Load(If(relative.EndsWith("KruskalWallisApplicationService.vb", StringComparison.Ordinal), "C30-SYN-KW", "C30-SYN-ANOVA"))
        SpreadsheetTableReferenceFixture.Validate(fixture)
        Dim pin = fixture("source_pins").AsArray().Single(Function(item) item("path").GetValue(Of String)() = relative)
        Dim currentHash = SpreadsheetTableReferenceFixture.FileHash(Path.Combine(SpreadsheetTableReferenceFixture.SourceRoot(), relative))
        Assert.AreNotEqual(currentHash, pin("sha256").GetValue(Of String)())
        pin("sha256") = JsonValue.Create(currentHash)
        Assert.ThrowsException(Of InvalidDataException)(Sub() SpreadsheetTableReferenceFixture.Validate(fixture))
    End Sub
    <TestMethod>
    Public Sub SourcePinsRejectAMissingPath()
        Dim fixture = SpreadsheetTableReferenceFixture.Load("C30-SYN-ANOVA")
        fixture("source_pins").AsArray().RemoveAt(0)
        Assert.ThrowsException(Of InvalidDataException)(Sub() SpreadsheetTableReferenceFixture.Validate(fixture))
    End Sub

    <TestMethod>
    Public Sub SourcePinsRejectADuplicatePath()
        Dim fixture = SpreadsheetTableReferenceFixture.Load("C30-SYN-ANOVA")
        Dim pins = fixture("source_pins").AsArray()
        pins(1)("path") = JsonValue.Create(pins(0)("path").GetValue(Of String)())
        Assert.ThrowsException(Of InvalidDataException)(Sub() SpreadsheetTableReferenceFixture.Validate(fixture))
    End Sub

    <TestMethod>
    Public Sub SourcePinsRejectAnUnexpectedPath()
        Dim fixture = SpreadsheetTableReferenceFixture.Load("C30-SYN-ANOVA")
        fixture("source_pins").AsArray()(0)("path") = JsonValue.Create("unexpected-source.vb")
        Assert.ThrowsException(Of InvalidDataException)(Sub() SpreadsheetTableReferenceFixture.Validate(fixture))
    End Sub

    <TestMethod>
    Public Sub SourcePinsRejectSwappedHistoricalHashes()
        Dim fixture = SpreadsheetTableReferenceFixture.Load("C30-SYN-ANOVA")
        Dim pins = fixture("source_pins").AsArray()
        Dim original = pins(0)("sha256").GetValue(Of String)()
        pins(0)("sha256") = JsonValue.Create(pins(1)("sha256").GetValue(Of String)())
        pins(1)("sha256") = JsonValue.Create(original)
        Assert.ThrowsException(Of InvalidDataException)(Sub() SpreadsheetTableReferenceFixture.Validate(fixture))
    End Sub
    <TestMethod>
    Public Sub ReviewedAnovaSourceMatchesItsExactGamesHowellTransition()
        Dim source = Path.Combine(SpreadsheetTableReferenceFixture.SourceRoot(),
                                  "BESHStat.Excel.Common/src/Analysis/OneWayAnovaApplicationService.vb")
        Dim predecessor = GroupedAnalysisSourceLineage.AcceptedPredecessor(GroupedAnalysisSourceLineage.AnovaPath)
        Assert.IsTrue(SpreadsheetTableReferenceFixture.MatchesReviewedAnovaPredecessor(predecessor),
                      "The original exact namespace/Games-Howell transition remains a prerequisite.")
        Assert.IsTrue(SpreadsheetTableReferenceFixture.MatchesReviewedAnovaSource(File.ReadAllBytes(source)))
    End Sub

    <DataTestMethod>
    <DataRow("Public Class OneWayAnovaApplicationResult", "Public Class ChangedAnovaApplicationResult")>
    <DataRow("Catch ex As GamesHowellUnavailableException", "Catch ex As Exception")>
    Public Sub ReviewedAnovaSourceRejectsAnUnrelatedEditOrBroaderCatch(original As String, replacement As String)
        Dim source = Path.Combine(SpreadsheetTableReferenceFixture.SourceRoot(),
                                  "BESHStat.Excel.Common/src/Analysis/OneWayAnovaApplicationService.vb")
        Dim accepted = File.ReadAllText(source)
        Dim changed = accepted.Replace(original, replacement)
        Assert.AreNotEqual(accepted, changed, "The requested tamper must change actual source.")
        Assert.IsFalse(SpreadsheetTableReferenceFixture.MatchesReviewedAnovaSource(System.Text.Encoding.UTF8.GetBytes(changed)))
    End Sub
End Class
