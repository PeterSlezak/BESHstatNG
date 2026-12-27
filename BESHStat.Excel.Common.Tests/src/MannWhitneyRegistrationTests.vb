Option Explicit On
Option Strict On
Imports System
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting
<TestClass>
Public Class MannWhitneyRegistrationTests
    <TestMethod>
    Public Sub FifthMethodAddsExactlyTwoSignaturesAndPreservesTheExistingEight()
        Assert.AreEqual(60, AnalysisCatalog.All.Count) : Assert.AreEqual(120, AnalysisHandlerRegistry.All.Count)
        CollectionAssert.AreEqual(New String(){"anova.oneway","nonparametric.kruskal-wallis","descriptive.statistics","parametric.unpaired-t-test"},AnalysisCatalog.All.Take(4).Select(Function(d) d.Id).ToArray())
        Assert.AreEqual(AnalysisIds.MannWhitney,AnalysisCatalog.All(4).Id) : Assert.AreEqual(5,CInt(SpreadsheetAnalysisKind.MannWhitney))
        Dim handlers=AnalysisHandlerRegistry.All.Where(Function(h) h.AnalysisId=AnalysisIds.MannWhitney).ToArray()
        Assert.AreEqual(2,handlers.Length) : Assert.AreEqual(GetType(SpreadsheetRangeData),handlers(0).InputType) : Assert.AreEqual(GetType(GroupedNumericData),handlers(1).InputType)
        Assert.IsTrue(handlers.All(Function(h) h.OptionsType=GetType(MannWhitneyOptions)))
        Assert.AreEqual(AnalysisIds.PairedTTest, GeneratedMethodMetadata.GetByKey("PairedSingleSampleTTests").AnalysisId)
        Assert.AreEqual(AnalysisIds.SampleSizeUnpairedTTest, GeneratedMethodMetadata.GetByKey("UnpairedTTest").AnalysisId)
        Assert.AreEqual(AnalysisIds.SampleSizePairedTTest, GeneratedMethodMetadata.GetByKey("PairedTTest").AnalysisId)
        Assert.AreEqual(AnalysisIds.Histogram, GeneratedMethodMetadata.GetByKey("Histogram").AnalysisId)
    End Sub
    <DataTestMethod><DataRow("manifest")><DataRow("snapshot")><DataRow("predecessor")><DataRow("unknown")>
    Public Sub FiniteMannWhitneySourceEdgeRejectsEveryUnknownOrCorruptBinding(kind As String)
        Dim before=File.ReadAllBytes(Path.Combine(SpreadsheetTableReferenceFixture.SourceRoot(),UnpairedAnalysisSourceSuccessor.SnapshotPath))
        Dim raw=File.ReadAllBytes(Path.Combine(SpreadsheetTableReferenceFixture.SourceRoot(),MannWhitneySourceSuccessor.ManifestPath))
        Dim reader As Func(Of String,Byte())=AddressOf GroupedAnalysisSourceLineage.ReadSnapshot
        Select Case kind
            Case "manifest":raw=raw.Concat(New Byte(){10}).ToArray()
            Case "snapshot":reader=Function(path) GroupedAnalysisSourceLineage.ReadSnapshot(path).Concat(New Byte(){10}).ToArray()
            Case "predecessor":before=before.Concat(New Byte(){10}).ToArray()
            Case "unknown":Assert.ThrowsException(Of InvalidDataException)(Function() MannWhitneySourceSuccessor.Resolve("unknown.vb",before)):Return
        End Select
        Assert.ThrowsException(Of InvalidDataException)(Function() MannWhitneySourceSuccessor.Validate(raw,reader,before))
    End Sub
End Class
