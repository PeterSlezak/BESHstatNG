Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Text.Json.Nodes
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class GroupedAnalysisSourceLineageTests
    Private Shared Function Registry() As JsonObject
        Return JsonNode.Parse(Encoding.UTF8.GetString(GroupedAnalysisSourceLineage.ReadManifest())).AsObject()
    End Function

    Private Shared Function Entry(relative As String) As JsonNode
        Return Registry()("entries").AsArray().Single(Function(row) row("path").GetValue(Of String)() = relative)
    End Function

    Private Shared Function Current(relative As String) As Byte()
        Return File.ReadAllBytes(Path.Combine(SpreadsheetTableReferenceFixture.SourceRoot(), relative))
    End Function

    <TestMethod>
    Public Sub ReviewedThreeStageRegistryPinsExactScopedSourcesWithoutChangingHistoricalFixtures()
        Dim successors = GroupedAnalysisSourceLineage.ValidateRegistry(GroupedAnalysisSourceLineage.ReadManifest(), AddressOf GroupedAnalysisSourceLineage.ReadSnapshot)
        Assert.AreEqual(3, successors.Count)
        For Each row In Registry()("entries").AsArray()
            Dim relative = row("path").GetValue(Of String)(), historical = row("historical_fixture_sha256").GetValue(Of String)()
            Assert.IsTrue(GroupedAnalysisSourceLineage.MatchesSource(relative, historical, Current(relative)), relative)
            CollectionAssert.AreEqual(GroupedAnalysisSourceSuccessor.Resolve(relative, successors(relative)), Current(relative))
            Assert.AreEqual(2, row("transitions").AsArray().Count)
            Assert.AreNotEqual(row("stages")("accepted-predecessor")("sha256").GetValue(Of String)(),
                               row("stages")("original-supplementary-candidate")("sha256").GetValue(Of String)())
            Assert.AreEqual(row("stages")("original-supplementary-candidate")("sha256").GetValue(Of String)(),
                            row("stages")("corrected-successor")("sha256").GetValue(Of String)(),
                            "The bounded correction leaves these production files unchanged; identity is explicit.")
        Next
        For Each id In SpreadsheetTableReferenceFixture.CaseIds
            Dim fixture = SpreadsheetTableReferenceFixture.Load(id)
            SpreadsheetTableReferenceFixture.Validate(fixture)
            Assert.AreEqual("NOT_APPROVED", fixture("reference_status").GetValue(Of String)())
            Assert.AreEqual("CANDIDATE_ONLY", fixture("output_status").GetValue(Of String)())
            Assert.IsNull(fixture("expected_numerical_reference"))
        Next
    End Sub

    <DataTestMethod>
    <DataRow(GroupedAnalysisSourceLineage.ContractsPath)>
    <DataRow(GroupedAnalysisSourceLineage.AnovaPath)>
    <DataRow(GroupedAnalysisSourceLineage.KruskalPath)>
    Public Sub UnauthorizedSourceBytesAndWrongHistoricalPinAreRejected(relative As String)
        Dim historical = Entry(relative)("historical_fixture_sha256").GetValue(Of String)()
        Dim changed = Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(Current(relative)) & "' Unreviewed extra source line" & vbLf)
        Assert.IsFalse(GroupedAnalysisSourceLineage.MatchesSource(relative, historical, changed))
        Assert.IsFalse(GroupedAnalysisSourceLineage.MatchesSource(relative, New String("0"c, 64), Current(relative)))
        Assert.IsFalse(GroupedAnalysisSourceLineage.MatchesSource(relative, SpreadsheetTableReferenceFixture.FileHash(Path.Combine(SpreadsheetTableReferenceFixture.SourceRoot(), relative)), Current(relative)),
                       "The current hash cannot replace the original historical fixture pin.")
        Assert.IsFalse(GroupedAnalysisSourceLineage.MatchesSource(relative, historical, Nothing))
    End Sub

    <DataTestMethod>
    <DataRow(GroupedAnalysisSourceLineage.ContractsPath)>
    <DataRow(GroupedAnalysisSourceLineage.AnovaPath)>
    <DataRow(GroupedAnalysisSourceLineage.KruskalPath)>
    Public Sub AcceptedPredecessorCannotMasqueradeAsTheReviewedSuccessor(relative As String)
        Dim historical = Entry(relative)("historical_fixture_sha256").GetValue(Of String)()
        Assert.IsFalse(GroupedAnalysisSourceLineage.MatchesSource(relative, historical, GroupedAnalysisSourceLineage.AcceptedPredecessor(relative)))
    End Sub

    <DataTestMethod>
    <DataRow("schema")> <DataRow("version")> <DataRow("path")> <DataRow("historical-pin")>
    <DataRow("predecessor")> <DataRow("candidate")> <DataRow("successor")> <DataRow("edge-predecessor")>
    <DataRow("edge-successor")> <DataRow("edge-version")> <DataRow("snapshot-path")> <DataRow("entry-count")>
    Public Sub RegistryRejectsWrongVersionPathOrAnySourceTransitionBinding(defect As String)
        Dim root = Registry(), row = root("entries")(0)
        Select Case defect
            Case "schema" : root("schema") = JsonValue.Create("unreviewed")
            Case "version" : root("version") = JsonValue.Create(2)
            Case "path" : row("path") = JsonValue.Create("BESHStat.Excel.Common/src/Input/GroupedNumericRangeParser.vb")
            Case "historical-pin" : row("historical_fixture_sha256") = JsonValue.Create(New String("0"c, 64))
            Case "predecessor" : row("stages")("accepted-predecessor")("sha256") = JsonValue.Create(New String("0"c, 64))
            Case "candidate" : row("stages")("original-supplementary-candidate")("sha256") = JsonValue.Create(New String("0"c, 64))
            Case "successor" : row("stages")("corrected-successor")("sha256") = JsonValue.Create(New String("0"c, 64))
            Case "edge-predecessor" : row("transitions")(1)("predecessor") = JsonValue.Create("accepted-predecessor")
            Case "edge-successor" : row("transitions")(0)("successor_sha256") = JsonValue.Create(New String("0"c, 64))
            Case "edge-version" : row("transitions")(1)("version") = JsonValue.Create(1)
            Case "snapshot-path" : row("stages")("corrected-successor")("snapshot") = JsonValue.Create("../outside.txt")
            Case "entry-count" : root("entries").AsArray().RemoveAt(0)
        End Select
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceLineage.ValidateRegistry(
            Encoding.UTF8.GetBytes(root.ToJsonString() & vbLf), AddressOf GroupedAnalysisSourceLineage.ReadSnapshot), defect)
    End Sub

    <DataTestMethod>
    <DataRow("accepted-predecessor")> <DataRow("original-supplementary-candidate")> <DataRow("corrected-successor")>
    Public Sub EveryStoredStageRejectsAByteMutation(stage As String)
        Dim target = Entry(GroupedAnalysisSourceLineage.AnovaPath)("stages")(stage)("snapshot").GetValue(Of String)()
        Dim reader As Func(Of String, Byte()) = Function(relative)
                                                   Dim bytes = GroupedAnalysisSourceLineage.ReadSnapshot(relative)
                                                   Return If(relative = target, bytes.Concat(New Byte() {10}).ToArray(), bytes)
                                               End Function
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceLineage.ValidateRegistry(
            GroupedAnalysisSourceLineage.ReadManifest(), reader), stage)
    End Sub

    <DataTestMethod>
    <DataRow("BESHStat.Excel.Common/src/Input/GroupedNumericRangeParser.vb")>
    <DataRow("../SpreadsheetAnalysisContracts.vb")>
    <DataRow("BESHStat.Excel.Common/src/Analysis/OtherService.vb")>
    Public Sub ScopedLineageCannotAuthorizeAnotherPath(relative As String)
        Assert.IsFalse(GroupedAnalysisSourceLineage.MatchesSource(relative,
            Entry(GroupedAnalysisSourceLineage.ContractsPath)("historical_fixture_sha256").GetValue(Of String)(),
            Current(GroupedAnalysisSourceLineage.ContractsPath)))
    End Sub

    <DataTestMethod> <DataRow("bom")> <DataRow("crlf")> <DataRow("no-final-lf")>
    Public Sub PhysicalSourceConventionIsExactAndNotAnImplicitNormalization(defect As String)
        Dim original = Current(GroupedAnalysisSourceLineage.ContractsPath), changed As Byte()
        Select Case defect
            Case "bom" : changed = New Byte() {&HEF, &HBB, &HBF}.Concat(original).ToArray()
            Case "crlf" : changed = Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(original).Replace(vbLf, vbCrLf))
            Case Else : changed = original.Take(original.Length - 1).ToArray()
        End Select
        Dim rejected = Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceLineage.MatchesSource(
            GroupedAnalysisSourceLineage.ContractsPath,
            Entry(GroupedAnalysisSourceLineage.ContractsPath)("historical_fixture_sha256").GetValue(Of String)(), changed))
        Assert.AreEqual("Source lineage UTF-8/noBOM/LF/finalLF bytes", rejected.Message)
    End Sub

    <DataTestMethod> <DataRow("fixture")> <DataRow("historical-pin")>
    Public Sub OriginalFixtureAdmissionAndHistoricalPinsStillRejectMutation(defect As String)
        Dim fixture = SpreadsheetTableReferenceFixture.Load("C30-SYN-ANOVA")
        If defect = "fixture" Then
            fixture("options")("IncludeWelch") = JsonValue.Create(True)
        Else
            fixture("source_pins").AsArray().Single(Function(row) row("path").GetValue(Of String)() = GroupedAnalysisSourceLineage.ContractsPath)("sha256") =
                JsonValue.Create(Entry(GroupedAnalysisSourceLineage.ContractsPath)("stages")("corrected-successor")("sha256").GetValue(Of String)())
        End If
        Assert.ThrowsException(Of InvalidDataException)(Sub() SpreadsheetTableReferenceFixture.Validate(fixture))
    End Sub

    <TestMethod>
    Public Sub OriginalNamespaceAndGamesHowellProofRejectsBaselineOrCatchChanges()
        Dim baselinePath = Path.Combine(SpreadsheetTableReferenceFixture.SourceRoot(), "BESHStat.Excel.Common.Tests/TestData/SourceProvenance/OneWayAnovaApplicationService.namespace-baseline.txt")
        Dim baseline = File.ReadAllBytes(baselinePath), predecessor = GroupedAnalysisSourceLineage.AcceptedPredecessor(GroupedAnalysisSourceLineage.AnovaPath)
        Assert.IsTrue(SpreadsheetTableReferenceFixture.MatchesReviewedGamesHowellTransition(predecessor, baseline))
        Dim changedBaseline = baseline.Concat(New Byte() {10}).ToArray()
        Assert.ThrowsException(Of InvalidDataException)(Sub() SpreadsheetTableReferenceFixture.MatchesReviewedGamesHowellTransition(predecessor, changedBaseline))
        Dim text = Encoding.UTF8.GetString(predecessor)
        Dim changed = text.Replace("Catch ex As GamesHowellUnavailableException", "Catch ex As Exception")
        Assert.AreNotEqual(text, changed)
        Assert.IsFalse(SpreadsheetTableReferenceFixture.MatchesReviewedGamesHowellTransition(Encoding.UTF8.GetBytes(changed), baseline))
    End Sub

    <DataTestMethod>
    <DataRow("old-value")>
    <DataRow("additional-member")>
    <DataRow("reordered-members")>
    <DataRow("unrelated-contract-text")>
    Public Sub FinalFactorDiscriminantSuccessorRejectsAnyOtherByteChange(mutation As String)
        Const path = GroupedAnalysisSourceLineage.ContractsPath
        Const additions As String = "        FactorAnalysis = 67" & vbLf & "        DiscriminantAnalysis = 68" & vbLf
        Dim actual = Encoding.UTF8.GetString(Current(path))
        Dim changed As String
        Select Case mutation
            Case "old-value"
                changed = actual.Replace("HierarchicalClustering = 66", "HierarchicalClustering = 65")
            Case "additional-member"
                changed = actual.Replace(additions, additions & "        UnexpectedAnalysis = 69" & vbLf)
            Case "reordered-members"
                changed = actual.Replace(additions, "        DiscriminantAnalysis = 68" & vbLf & "        FactorAnalysis = 67" & vbLf)
            Case Else
                changed = actual.Replace("Option Strict On", "Option Strict Off")
        End Select
        Assert.AreNotEqual(actual, changed)
        Dim historical = Entry(path)("historical_fixture_sha256").GetValue(Of String)()
        Assert.IsFalse(GroupedAnalysisSourceLineage.MatchesSource(path, historical, Encoding.UTF8.GetBytes(changed)))
    End Sub
End Class
