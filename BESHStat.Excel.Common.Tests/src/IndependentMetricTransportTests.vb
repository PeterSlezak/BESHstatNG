Option Explicit On
Option Strict On
Imports System
Imports System.Globalization
Imports System.Linq
Imports System.Text.Json
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class IndependentMetricTransportTests
    <DataTestMethod> <DataRow(0, False)> <DataRow(0, True)> <DataRow(1, False)> <DataRow(1, True)> <DataRow(2, False)> <DataRow(2, True)>
    Public Sub NumericIntervalsAndAllMetricsRetainExactBitsThroughExistingResultSnapshotTransport(mode As Integer, pooled As Boolean)
        Dim input As New GroupedNumericData({"control", "experimental"}, {New Double() {1, 2, 3, 4, 5}, New Double() {2, 2, 5, 9}})
        Dim options As New UnpairedTTestAnalysisOptions(CType(mode, IndependentMeanHypothesis), If(pooled, IndependentVariance.Pooled, IndependentVariance.Welch),
            margin:=If(mode = 0, CType(Nothing, Nullable(Of Double)), 6.0), includeDescriptive:=False, includeBoxPlot:=False, explicitInputOrder:=mode <> 0)
        Dim actual = SharedAnalysisApplicationService.Run(AnalysisIds.UnpairedTTest, input, options)
        Dim encoded = JsonSerializer.Serialize(actual.Document.ToContractSnapshot(), New JsonSerializerOptions With {.PropertyNamingPolicy = JsonNamingPolicy.CamelCase})
        Using decoded = JsonDocument.Parse(encoded)
            Dim metrics = decoded.RootElement.GetProperty("metrics").EnumerateArray().ToArray()
            Assert.AreEqual(actual.Metrics.Count, metrics.Length)
            For Each expected In actual.Metrics
                Dim observed = metrics.Single(Function(m) m.GetProperty("name").GetString() = expected.Key)
                Assert.AreEqual("Finite", observed.GetProperty("numericKind").GetString())
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(expected.Value), BitConverter.DoubleToInt64Bits(observed.GetProperty("value").GetDouble()), expected.Key)
            Next
            For Each endpoint In New String() {"ConfidenceLower", "ConfidenceUpper", "IntervalAlpha"}
                Assert.IsTrue(metrics.Any(Function(m) m.GetProperty("name").GetString() = endpoint))
            Next
            Assert.AreEqual(AnalysisMetricRole.Statistic, actual.Document.Metrics.Single(Function(m) m.Name = "ConfidenceLower").Role)
            Assert.AreEqual(AnalysisMetricRole.Statistic, actual.Document.Metrics.Single(Function(m) m.Name = "ConfidenceUpper").Role)
            Assert.AreEqual(AnalysisMetricRole.PValue, actual.Document.Metrics.Single(Function(m) m.Name = "PValue").Role)
        End Using
    End Sub
End Class
