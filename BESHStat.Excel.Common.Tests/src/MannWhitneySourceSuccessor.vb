Option Explicit On
Option Strict On
Imports System
Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Text.Json.Nodes

Friend NotInheritable Class MannWhitneySourceSuccessor
    Friend Const ManifestPath As String = "BESHStat.Excel.Common.Tests/TestData/SourceProvenance/GroupedAnalysis/mann-whitney-successor.v1.json"
    Friend Const ManifestHash As String = "8ae78e629aeaa82f17eef336f464d7c3ebe22d13ee1558e136c64eb0a235c5b3"
    Friend Const SnapshotPath As String = "BESHStat.Excel.Common.Tests/TestData/SourceProvenance/GroupedAnalysis/SpreadsheetAnalysisContracts.mann-whitney-successor.txt"
    Friend Const PredecessorHash As String = "fa7daa4b8af0ff3397937b40fed02dae9cafb8c948e415ce93525a97145c617b"
    Friend Const SuccessorHash As String = "722c69f1223b6ff4ab0a1e9a0fd2c4a2e962f56eb3365859d9a55dfc0e7f751a"
    Friend Shared Function Resolve(relative As String, predecessor As Byte()) As Byte()
        If relative <> GroupedAnalysisSourceLineage.ContractsPath Then Throw New InvalidDataException("Unpaired successor requires the exact contracts path.")
        Return Validate(File.ReadAllBytes(Path.Combine(SpreadsheetTableReferenceFixture.SourceRoot(), ManifestPath)), AddressOf GroupedAnalysisSourceLineage.ReadSnapshot, predecessor)
    End Function
    Friend Shared Function Validate(raw As Byte(), read As Func(Of String, Byte()), predecessor As Byte()) As Byte()
        If raw Is Nothing OrElse read Is Nothing OrElse Hash(raw) <> ManifestHash OrElse predecessor Is Nothing OrElse Hash(predecessor) <> PredecessorHash Then Throw New InvalidDataException("Exact Mann-Whitney predecessor/manifest required.")
        Dim r = JsonNode.Parse(Encoding.UTF8.GetString(raw))
        If r("schema").GetValue(Of String)() <> "beshstat.test.mann-whitney-analysis-prospective-successor" OrElse r("version").GetValue(Of Integer)() <> 1 OrElse
           r("classification").GetValue(Of String)() <> "SOURCE_IDENTITY_ONLY_NOT_SCIENTIFIC_GOLDEN" OrElse
           r("predecessor_manifest")("path").GetValue(Of String)() <> UnpairedAnalysisSourceSuccessor.ManifestPath OrElse
           r("predecessor_manifest")("sha256").GetValue(Of String)() <> UnpairedAnalysisSourceSuccessor.ManifestHash OrElse
           r("path").GetValue(Of String)() <> GroupedAnalysisSourceLineage.ContractsPath OrElse r("predecessor_sha256").GetValue(Of String)() <> PredecessorHash OrElse
           r("successor_sha256").GetValue(Of String)() <> SuccessorHash OrElse r("successor_snapshot").GetValue(Of String)() <> SnapshotPath Then Throw New InvalidDataException("Unknown Mann-Whitney source edge.")
        Dim current = read(SnapshotPath)
        If current Is Nothing OrElse current.Length <> r("successor_bytes").GetValue(Of Integer)() OrElse Hash(current) <> SuccessorHash Then Throw New InvalidDataException("Corrupt Mann-Whitney source image.")
        If Encoding.UTF8.GetString(predecessor).Replace("UnpairedTTest = 4", "UnpairedTTest = 4" & vbLf & "        MannWhitney = 5") <> Encoding.UTF8.GetString(current) Then Throw New InvalidDataException("Only enum5 addition is permitted.")
        Return current
    End Function
    Private Shared Function Hash(raw As Byte()) As String
        Return Convert.ToHexString(Security.Cryptography.SHA256.HashData(raw)).ToLowerInvariant()
    End Function
End Class
