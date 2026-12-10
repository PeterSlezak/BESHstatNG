Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Linq
Imports System.Security.Cryptography
Imports System.Text
Imports System.Text.Json
Imports System.Text.Json.Nodes

' Test-only, explicitly reviewed source identity. These bytes are not numerical
' references and do not change admission of the historical C30 fixtures.
Friend NotInheritable Class GroupedAnalysisSourceLineage
    Friend Const ManifestRelativePath As String = "BESHStat.Excel.Common.Tests/TestData/SourceProvenance/GroupedAnalysis/lineage.v1.json"
    Friend Const ManifestSha256 As String = "3d7e0569647529301495f6acf9871e96b89f23e9d877bcd236b29f5f85ce4552"
    Friend Const AnovaPath As String = "BESHStat.Excel.Common/src/Analysis/OneWayAnovaApplicationService.vb"
    Friend Const ContractsPath As String = "BESHStat.Excel.Common/src/Analysis/SpreadsheetAnalysisContracts.vb"
    Friend Const KruskalPath As String = "BESHStat.Excel.Common/src/Analysis/KruskalWallisApplicationService.vb"
    Private Const SnapshotPrefix As String = "BESHStat.Excel.Common.Tests/TestData/SourceProvenance/GroupedAnalysis/"

    Private NotInheritable Class ExpectedSource
        Friend Sub New(path As String, historical As String, predecessor As String, candidate As String, successor As String)
            Me.Path = path : Me.Historical = historical : Me.Predecessor = predecessor
            Me.Candidate = candidate : Me.Successor = successor
        End Sub
        Friend ReadOnly Path As String
        Friend ReadOnly Historical As String
        Friend ReadOnly Predecessor As String
        Friend ReadOnly Candidate As String
        Friend ReadOnly Successor As String
    End Class

    ' All hashes are fixed owner-authenticated or explicitly reviewed literals.
    ' The bounded correction leaves these three production files unchanged from
    ' the original supplementary candidate, so the second edge is explicit identity.
    Private Shared Function ExpectedSources() As ExpectedSource()
        Return {
            New ExpectedSource(ContractsPath,
                "7c6ff02d9810d23e702ef07af8a6facc0d38920d97f58ea75971bbac180a5bae",
                "28a7ea65314c07204ae2501a3f327e1f6a572473df33987a0c3fba5cc0947c6c",
                "1a325a04adf72d1909429e23806b9d7b9d4096e82128e6ede1a7b3f147437edf",
                "1a325a04adf72d1909429e23806b9d7b9d4096e82128e6ede1a7b3f147437edf"),
            New ExpectedSource(AnovaPath,
                "c064aa54540f643df972aed60c84c2ab1bcc5a31b8212831445336f3f4919bd5",
                "f8d5142eee3eb6a2f02ebff896bc198a03a4d7f816a49ee03754d9a5058e0f1f",
                "b1be2b3648efedff2b99d1508277cd12c074120c5859405c74a263dc8ac9a40e",
                "b1be2b3648efedff2b99d1508277cd12c074120c5859405c74a263dc8ac9a40e"),
            New ExpectedSource(KruskalPath,
                "31ea5324a34fec6e44bda405ed8cacdb9c66b09797603457d4edada4e4a6a1f3",
                "a464220f4a5d125f739d0ba063733e3075cce1fef739d1f603b7259b19e5079a",
                "e1ddcde8d41039d55a15bb62e375c2ff8b22bd08ae8cd170b00e8069a5c94da7",
                "e1ddcde8d41039d55a15bb62e375c2ff8b22bd08ae8cd170b00e8069a5c94da7")}
    End Function

    Friend Shared Function ReadManifest() As Byte()
        Return File.ReadAllBytes(Path.Combine(SpreadsheetTableReferenceFixture.SourceRoot(), ManifestRelativePath))
    End Function

    Friend Shared Function ReadSnapshot(relative As String) As Byte()
        Require(relative.StartsWith(SnapshotPrefix, StringComparison.Ordinal) AndAlso
                relative.IndexOf("..", StringComparison.Ordinal) < 0 AndAlso relative.IndexOf("\"c) < 0,
                "Source lineage snapshot path")
        Return File.ReadAllBytes(Path.Combine(SpreadsheetTableReferenceFixture.SourceRoot(), relative))
    End Function

    Friend Shared Function MatchesSource(relative As String, historicalFixtureHash As String, actual As Byte()) As Boolean
        If actual Is Nothing Then Return False
        Dim expected = ExpectedSources().SingleOrDefault(Function(row) String.Equals(row.Path, relative, StringComparison.Ordinal))
        If expected Is Nothing OrElse expected.Historical <> historicalFixtureHash Then Return False
        Try
            Dim successors = ValidateRegistry(ReadManifest(), AddressOf ReadSnapshot)
            RequireCanonical(actual)
            Return actual.SequenceEqual(GroupedAnalysisSourceSuccessor.Resolve(relative, successors(relative)))
        Catch ex As Exception When TypeOf ex Is IOException OrElse TypeOf ex Is InvalidOperationException OrElse
                                   TypeOf ex Is JsonException OrElse TypeOf ex Is FormatException OrElse
                                   TypeOf ex Is KeyNotFoundException OrElse TypeOf ex Is ArgumentException
            Return False
        End Try
    End Function

    Friend Shared Function AcceptedPredecessor(relative As String) As Byte()
        ValidateRegistry(ReadManifest(), AddressOf ReadSnapshot)
        Dim expected = ExpectedSources().Single(Function(row) row.Path = relative)
        Return ReadSnapshot(SnapshotPath(expected, "accepted-predecessor"))
    End Function

    ' The injectable reader exercises immutable snapshot tampering without ever
    ' changing historical fixtures or production files on disk.
    Friend Shared Function ValidateRegistry(raw As Byte(), read As Func(Of String, Byte())) As Dictionary(Of String, Byte())
        Require(raw IsNot Nothing AndAlso read IsNot Nothing AndAlso Hash(raw) = ManifestSha256, "Reviewed source lineage manifest bytes")
        RequireCanonical(raw)
        Dim root = JsonNode.Parse(Encoding.UTF8.GetString(raw)).AsObject()
        Require(root("schema").GetValue(Of String)() = "beshstat.test.grouped-analysis-source-lineage" AndAlso
                root("version").GetValue(Of Integer)() = 1 AndAlso
                root("classification").GetValue(Of String)() = "SOURCE_IDENTITY_ONLY_NOT_SCIENTIFIC_GOLDEN", "Reviewed source lineage identity")
        Dim entries = root("entries").AsArray(), expectedRows = ExpectedSources()
        Require(entries.Count = expectedRows.Length, "Exactly three scoped source transitions")
        Dim remaining As New HashSet(Of String)(expectedRows.Select(Function(row) row.Path), StringComparer.Ordinal)
        Dim successors As New Dictionary(Of String, Byte())(StringComparer.Ordinal)
        For Each entry In entries
            Dim relative = entry("path").GetValue(Of String)()
            Require(remaining.Remove(relative), "Unexpected or duplicate source transition path")
            Dim expected = expectedRows.Single(Function(row) row.Path = relative)
            Require(entry("historical_fixture_sha256").GetValue(Of String)() = expected.Historical, "Original fixture source pin")
            Dim stages = entry("stages").AsObject()
            Require(stages.Count = 3, "Three explicit source identity stages")
            Dim predecessor = ReadStage(stages, expected, "accepted-predecessor", expected.Predecessor, read)
            ReadStage(stages, expected, "original-supplementary-candidate", expected.Candidate, read)
            Dim successor = ReadStage(stages, expected, "corrected-successor", expected.Successor, read)
            If relative = AnovaPath Then
                Require(SpreadsheetTableReferenceFixture.MatchesReviewedAnovaPredecessor(predecessor),
                        "Retained exact namespace and Games-Howell predecessor proof")
            End If
            Dim edges = entry("transitions").AsArray()
            Require(edges.Count = 2, "Two explicit source transition versions")
            CheckEdge(edges(0), 1, "accepted-predecessor", "original-supplementary-candidate", expected.Predecessor, expected.Candidate)
            CheckEdge(edges(1), 2, "original-supplementary-candidate", "corrected-successor", expected.Candidate, expected.Successor)
            Require(edges(1)("classification").GetValue(Of String)() = "explicit_identity_transition_source_unchanged_by_bounded_correction",
                    "Explicit unchanged correction source stage")
            successors.Add(relative, successor)
        Next
        Require(remaining.Count = 0, "Missing source transition")
        Return successors
    End Function

    Private Shared Function SnapshotPath(expected As ExpectedSource, stage As String) As String
        Return SnapshotPrefix & Path.GetFileNameWithoutExtension(expected.Path) & "." & stage & ".txt"
    End Function

    Private Shared Function ReadStage(stages As JsonObject, expected As ExpectedSource, stage As String,
                                     digest As String, read As Func(Of String, Byte())) As Byte()
        Dim node = stages(stage).AsObject(), relative = node("snapshot").GetValue(Of String)()
        Require(relative = SnapshotPath(expected, stage), "Exact source stage snapshot path")
        Require(node("sha256").GetValue(Of String)() = digest, "Exact reviewed source stage digest")
        Dim raw = read(relative)
        Require(raw IsNot Nothing AndAlso raw.Length = node("bytes").GetValue(Of Integer)() AndAlso Hash(raw) = digest, "Exact reviewed source stage bytes")
        RequireCanonical(raw)
        Return raw
    End Function

    Private Shared Sub CheckEdge(node As JsonNode, version As Integer, predecessor As String, successor As String,
                                before As String, after As String)
        Require(node("version").GetValue(Of Integer)() = version AndAlso
                node("predecessor").GetValue(Of String)() = predecessor AndAlso node("successor").GetValue(Of String)() = successor AndAlso
                node("predecessor_sha256").GetValue(Of String)() = before AndAlso node("successor_sha256").GetValue(Of String)() = after,
                "Exact versioned source transition edge")
    End Sub

    Private Shared Sub RequireCanonical(raw As Byte())
        Require(raw IsNot Nothing AndAlso raw.Length > 0 AndAlso raw(raw.Length - 1) = 10 AndAlso
                Not raw.Contains(CByte(13)) AndAlso Not (raw.Length >= 3 AndAlso raw(0) = &HEF AndAlso raw(1) = &HBB AndAlso raw(2) = &HBF),
                "Source lineage UTF-8/noBOM/LF/finalLF bytes")
        Dim utf8 As New UTF8Encoding(False, True)
        Require(utf8.GetBytes(utf8.GetString(raw)).SequenceEqual(raw), "Canonical source encoding")
    End Sub

    Private Shared Function Hash(raw As Byte()) As String
        Return Convert.ToHexString(SHA256.HashData(raw)).ToLowerInvariant()
    End Function

    Private Shared Sub Require(condition As Boolean, message As String)
        If Not condition Then Throw New InvalidDataException(message)
    End Sub
End Class
