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
        Dim fixture = MigrationFixture04A02.Load(If(relative.EndsWith("KruskalWallisApplicationService.vb", StringComparison.Ordinal), "C30-SYN-KW", "C30-SYN-ANOVA"))
        MigrationFixture04A02.Validate(fixture)
        Dim pin = fixture("source_pins").AsArray().Single(Function(item) item("path").GetValue(Of String)() = relative)
        Dim currentHash = MigrationFixture04A02.FileHash(Path.Combine(MigrationFixture04A02.SourceRoot(), relative))
        Assert.AreNotEqual(currentHash, pin("sha256").GetValue(Of String)())
        pin("sha256") = JsonValue.Create(currentHash)
        Assert.ThrowsException(Of InvalidDataException)(Sub() MigrationFixture04A02.Validate(fixture))
    End Sub
End Class
