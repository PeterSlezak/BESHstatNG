Option Explicit On
Option Strict On
Imports System
Imports System.IO
Imports System.Linq
Imports System.Text
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting
<TestClass>
Public Class UnpairedAnalysisRegistrationTests
    <TestMethod>
    Public Sub ExactlyOneMethodAndTwoTypedSignaturesFollowTheOriginalThreeAndSixInOrder()
        CollectionAssert.AreEqual(New String() {"anova.oneway", "nonparametric.kruskal-wallis", "descriptive.statistics", "parametric.unpaired-t-test"}, AnalysisCatalog.All.Take(4).Select(Function(d) d.Id).ToArray())
        CollectionAssert.AreEqual(New String() {"anova.oneway", "anova.oneway", "nonparametric.kruskal-wallis", "nonparametric.kruskal-wallis", "descriptive.statistics", "descriptive.statistics", "parametric.unpaired-t-test", "parametric.unpaired-t-test"}, AnalysisHandlerRegistry.All.Take(8).Select(Function(h) h.AnalysisId).ToArray())
        For i = 0 To 3
            Assert.AreEqual(GetType(SpreadsheetRangeData), AnalysisHandlerRegistry.All(2 * i).InputType)
            Assert.AreEqual(GetType(GroupedNumericData), AnalysisHandlerRegistry.All(2 * i + 1).InputType)
        Next
        Assert.AreEqual(GetType(UnpairedTTestAnalysisOptions), AnalysisCatalog.All(3).OptionsType)
        Assert.AreEqual(4, CInt(SpreadsheetAnalysisKind.UnpairedTTest))
        Assert.AreEqual(AnalysisIds.MannWhitney, GeneratedMethodMetadata.GetByKey("MannWhitneyTest").AnalysisId)
        Assert.AreEqual(AnalysisIds.PairedTTest, GeneratedMethodMetadata.GetByKey("PairedSingleSampleTTests").AnalysisId)
        Assert.AreEqual(AnalysisIds.SampleSizeUnpairedTTest, GeneratedMethodMetadata.GetByKey("UnpairedTTest").AnalysisId)
        Assert.AreEqual(AnalysisIds.SampleSizePairedTTest, GeneratedMethodMetadata.GetByKey("PairedTTest").AnalysisId)
        Assert.AreEqual(AnalysisIds.Histogram, GeneratedMethodMetadata.GetByKey("Histogram").AnalysisId)
        Assert.ThrowsException(Of ArgumentException)(Function() SharedAnalysisApplicationService.Run(AnalysisIds.PairedTTest, New GroupedNumericData({"A", "B"}, {New Double() {1, 2}, New Double() {2, 3}})))
    End Sub
    <DataTestMethod> <DataRow("manifest")> <DataRow("predecessor")> <DataRow("snapshot")> <DataRow("unknown")>
    Public Sub ExactSuccessorRejectsCorruptOrUnknownSources(kind As String)
        Dim historical = GroupedAnalysisSourceLineage.ValidateRegistry(GroupedAnalysisSourceLineage.ReadManifest(), AddressOf GroupedAnalysisSourceLineage.ReadSnapshot)(GroupedAnalysisSourceLineage.ContractsPath)
        Dim predecessor = GroupedAnalysisSourceSuccessor.ValidateRegistry(GroupedAnalysisSourceSuccessor.ReadManifest(), AddressOf GroupedAnalysisSourceLineage.ReadSnapshot, historical)
        Dim raw = File.ReadAllBytes(Path.Combine(SpreadsheetTableReferenceFixture.SourceRoot(), UnpairedAnalysisSourceSuccessor.ManifestPath))
        Dim reader As Func(Of String, Byte()) = AddressOf GroupedAnalysisSourceLineage.ReadSnapshot
        Select Case kind
            Case "manifest" : raw = raw.Concat(New Byte() {10}).ToArray()
            Case "predecessor" : predecessor = predecessor.Concat(New Byte() {10}).ToArray()
            Case "snapshot" : reader = Function(path) GroupedAnalysisSourceLineage.ReadSnapshot(path).Concat(New Byte() {10}).ToArray()
            Case "unknown" : Assert.ThrowsException(Of InvalidDataException)(Function() UnpairedAnalysisSourceSuccessor.Resolve("unknown.vb", predecessor)) : Return
        End Select
        Assert.ThrowsException(Of InvalidDataException)(Function() UnpairedAnalysisSourceSuccessor.Validate(raw, reader, predecessor))
    End Sub
End Class
