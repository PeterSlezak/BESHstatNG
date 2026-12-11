Option Explicit On
Option Strict On
Imports System
Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Text.Json.Nodes

Friend NotInheritable Class UnpairedAnalysisSourceSuccessor
    Friend Const ManifestPath As String = "BESHStat.Excel.Common.Tests/TestData/SourceProvenance/GroupedAnalysis/unpaired-successor.v1.json"
    Friend Const ManifestHash As String = "557fc6daac139dfd6bfa6209db691d88620ed0c727ed875c57790233994edfbe"
    Friend Const SnapshotPath As String = "BESHStat.Excel.Common.Tests/TestData/SourceProvenance/GroupedAnalysis/SpreadsheetAnalysisContracts.unpaired-successor.txt"
    Friend Const PredecessorHash As String = "5d358a2ad7c16b6cbc8b1b472dbe72fd0ff61f2e82d9efe1607e53e39e4cbbb3"
    Friend Const SuccessorHash As String = "fa7daa4b8af0ff3397937b40fed02dae9cafb8c948e415ce93525a97145c617b"
    Friend Shared Function Resolve(relative As String, predecessor As Byte()) As Byte()
        If relative <> GroupedAnalysisSourceLineage.ContractsPath Then Throw New InvalidDataException("Unpaired successor requires the exact contracts path.")
        Return Validate(File.ReadAllBytes(Path.Combine(SpreadsheetTableReferenceFixture.SourceRoot(), ManifestPath)), AddressOf GroupedAnalysisSourceLineage.ReadSnapshot, predecessor)
    End Function
    Friend Shared Function Validate(raw As Byte(), read As Func(Of String, Byte()), predecessor As Byte()) As Byte()
        If raw Is Nothing OrElse read Is Nothing OrElse Hash(raw) <> ManifestHash OrElse predecessor Is Nothing OrElse Hash(predecessor) <> PredecessorHash Then Throw New InvalidDataException("Exact unpaired predecessor/manifest required.")
        Dim r = JsonNode.Parse(Encoding.UTF8.GetString(raw))
        If r("schema").GetValue(Of String)() <> "beshstat.test.unpaired-analysis-prospective-successor" OrElse r("version").GetValue(Of Integer)() <> 1 OrElse
           r("classification").GetValue(Of String)() <> "SOURCE_IDENTITY_ONLY_NOT_SCIENTIFIC_GOLDEN" OrElse
           r("predecessor_manifest")("path").GetValue(Of String)() <> GroupedAnalysisSourceSuccessor.ManifestPath OrElse
           r("predecessor_manifest")("sha256").GetValue(Of String)() <> GroupedAnalysisSourceSuccessor.ManifestHash OrElse
           r("path").GetValue(Of String)() <> GroupedAnalysisSourceLineage.ContractsPath OrElse r("predecessor_sha256").GetValue(Of String)() <> PredecessorHash OrElse
           r("successor_sha256").GetValue(Of String)() <> SuccessorHash OrElse r("successor_snapshot").GetValue(Of String)() <> SnapshotPath Then Throw New InvalidDataException("Unknown unpaired source edge.")
        Dim current = read(SnapshotPath)
        If current Is Nothing OrElse current.Length <> r("successor_bytes").GetValue(Of Integer)() OrElse Hash(current) <> SuccessorHash Then Throw New InvalidDataException("Corrupt unpaired source image.")
        If Encoding.UTF8.GetString(predecessor).Replace("DescriptiveStatistics = 3", "DescriptiveStatistics = 3" & vbLf & "        UnpairedTTest = 4") <> Encoding.UTF8.GetString(current) Then Throw New InvalidDataException("Only enum4 addition is permitted.")
        Return current
    End Function
    Private Shared Function Hash(raw As Byte()) As String
        Return Convert.ToHexString(Security.Cryptography.SHA256.HashData(raw)).ToLowerInvariant()
    End Function
End Class
