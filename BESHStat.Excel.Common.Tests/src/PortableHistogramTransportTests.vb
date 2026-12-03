Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.IO
Imports System.Linq
Imports System.Text
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass> <DoNotParallelize>
Public Class PortableHistogramTransportTests
    Private Shared Sub SameBits(expected As Double, actual As Double)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(expected), BitConverter.DoubleToInt64Bits(actual))
    End Sub
    Private Shared Sub SameBits(expected As Double(), actual As Double())
        If expected Is Nothing Then
            Assert.IsNull(actual) : Return
        End If
        Assert.IsNotNull(actual)
        CollectionAssert.AreEqual(expected.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray(), actual.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray())
    End Sub
    Private Shared Sub SameCell(expected As Object, actual As Object)
        If expected Is Nothing Then
            Assert.IsNull(actual) : Return
        End If
        Assert.IsNotNull(actual)
        Assert.AreEqual(expected.GetType(), actual.GetType(), "No cell or categorical identity coercion.")
        If TypeOf expected Is Double Then
            SameBits(CDbl(expected), CDbl(actual))
        ElseIf TypeOf expected Is Single Then
            CollectionAssert.AreEqual(BitConverter.GetBytes(CSng(expected)), BitConverter.GetBytes(CSng(actual)))
        ElseIf TypeOf expected Is Decimal Then
            CollectionAssert.AreEqual(Decimal.GetBits(CDec(expected)), Decimal.GetBits(CDec(actual)))
        Else
            Assert.AreEqual(expected, actual)
        End If
    End Sub
    Private Shared Sub Capture(key As String, json As String)
        Dim selected = Environment.GetEnvironmentVariable("BESH_TYPED_CAPTURE")
        If String.IsNullOrEmpty(selected) Then Return
        Dim directory = Path.Combine(selected, If(Environment.Version.Major < 5, "net48", "net10"))
        System.IO.Directory.CreateDirectory(directory)
        File.WriteAllText(Path.Combine(directory, key & ".json"), json, New UTF8Encoding(False))
    End Sub

    Public Shared Function AssertExactHistogramRoundTrip(key As String, original As HistogramBinningData) As HistogramBinningData
        Dim json = PortableOutputCodec.WriteHistogram(original), restored = PortableOutputCodec.ReadHistogram(json)
        Dim before = original.Bins, after = restored.Bins
        Assert.AreEqual(before.GetLength(0), after.GetLength(0)) : Assert.AreEqual(before.GetLength(1), after.GetLength(1))
        For row = 0 To before.GetLength(0) - 1
            For column = 0 To before.GetLength(1) - 1
                SameCell(before(row, column), after(row, column))
            Next
        Next
        SameBits(original.Edges, restored.Edges) : SameBits(original.BinWidth, restored.BinWidth)
        Assert.AreEqual(original.PrettyBreaks, restored.PrettyBreaks)
        Assert.AreEqual(original.RequestedRule, restored.RequestedRule) : Assert.AreEqual(original.EffectiveRule, restored.EffectiveRule)
        Assert.AreEqual(original.Diagnostic, restored.Diagnostic)
        Assert.AreEqual(json, PortableOutputCodec.WriteHistogram(restored))
        Capture(key, json)
        Return restored
    End Function

    Public Shared Function AssertExactCategoricalRoundTrip(key As String, original As CategoricalHistogramResult) As CategoricalHistogramResult
        Dim json = PortableOutputCodec.WriteCategoricalHistogram(original), restored = PortableOutputCodec.ReadCategoricalHistogram(json)
        SameBits(original.BinMidpoints, restored.BinMidpoints) : SameBits(original.Edges, restored.Edges)
        SameBits(original.BinWidth, restored.BinWidth) : SameBits(original.BinMinimum, restored.BinMinimum) : SameBits(original.BinMaximum, restored.BinMaximum)
        Assert.AreEqual(original.SourceObservationCount, restored.SourceObservationCount)
        Assert.AreEqual(original.UsableObservationCount, restored.UsableObservationCount)
        Assert.AreEqual(original.ExcludedObservationCount, restored.ExcludedObservationCount)
        Assert.AreEqual(original.GroupCount, restored.GroupCount) : Assert.AreEqual(original.BinCount, restored.BinCount)
        Assert.AreEqual(original.RequestedRule, restored.RequestedRule) : Assert.AreEqual(original.EffectiveRule, restored.EffectiveRule)
        Assert.AreEqual(original.Diagnostic, restored.Diagnostic)
        Dim options = original.Options, roundTripOptions = restored.Options
        Assert.AreEqual(options.PrettyBreaks, roundTripOptions.PrettyBreaks) : Assert.AreEqual(options.PlotType, roundTripOptions.PlotType)
        Assert.AreEqual(options.BinningRule, roundTripOptions.BinningRule) : Assert.AreEqual(options.ComparativeOrientation, roundTripOptions.ComparativeOrientation)
        Dim series = original.Series, restoredSeries = restored.Series
        For index = 0 To series.Length - 1
            Dim before = series(index), after = restoredSeries(index)
            Assert.AreEqual(before.Name, after.Name) : SameCell(before.GroupValue, after.GroupValue)
            Assert.AreEqual(before.SampleSize, after.SampleSize)
            SameBits(before.Counts, after.Counts) : SameBits(before.PerGroupDensity, after.PerGroupDensity)
            SameBits(before.PooledDensityContribution, after.PooledDensityContribution)
            SameBits(before.PerGroupPercent, after.PerGroupPercent) : SameBits(before.PlotValues, after.PlotValues)
        Next
        'The nested optional raw partition (including its original typed cells)
        'is also pinned by deterministic complete serialization, without rebinning.
        Assert.AreEqual(json, PortableOutputCodec.WriteCategoricalHistogram(restored))
        Capture(key, json)
        Return restored
    End Function

    <DataTestMethod>
    <DataRow("(Sturges)", True)> <DataRow("(Sturges)", False)>
    <DataRow("(Doane)", True)> <DataRow("(Doane)", False)>
    <DataRow("(Scott)", True)> <DataRow("(Scott)", False)>
    <DataRow("(Freedman-Diaconis)", True)> <DataRow("(Freedman-Diaconis)", False)>
    Public Sub ActualOrdinaryHistogramRetainsAllRulesAndPrettyChoice(rule As String, pretty As Boolean)
        Dim values = Enumerable.Range(0, 40).Select(Function(index) index * 0.3R + (index Mod 3) * 0.07R).ToArray()
        Dim original = HistogramBinningCore.ComputeWithEdges(values, rule, pretty)
        AssertExactHistogramRoundTrip("histogram-" & rule.Trim("("c, ")"c).ToLowerInvariant() & If(pretty, "-pretty", "-raw"), original)
        Assert.AreEqual(pretty, original.PrettyBreaks)
        Dim bins = original.Bins
        Assert.IsInstanceOfType(bins(0, 0), GetType(Double))
        Assert.IsInstanceOfType(bins(0, 1), GetType(Integer))
    End Sub

    <TestMethod>
    Public Sub ActualRawHistogramRetainsDegenerateAndFallbackMetadata()
        Dim samples As Double()() = {New Double() {0}, New Double() {0, 0, 0, 0}, New Double() {5, 5, 5, 5}, New Double() {-5, -5, -5},
            New Double() {1, 2}, New Double() {0, 0, 0, 0, 0, 1}, New Double() {1, 1 + 2.0R ^ -40, 1 + 2.0R ^ -39}}
        For index = 0 To samples.Length - 1
            Dim rule = If(index = 4, "(Doane)", "(Freedman-Diaconis)")
            Dim data = HistogramBinningCore.ComputeWithEdges(samples(index), rule, False)
            AssertExactHistogramRoundTrip("histogram-raw-edge-" & index, data)
        Next
        Assert.ThrowsException(Of ArgumentException)(Sub() HistogramBinningCore.ComputeWithEdges(New Double() {}, "(Sturges)", False))
        Assert.ThrowsException(Of ArgumentException)(Sub() HistogramBinningCore.ComputeWithEdges({1, Double.PositiveInfinity}, "(Sturges)", False))
    End Sub

    <DataTestMethod> <DataRow(True)> <DataRow(False)>
    Public Sub ActualCategoricalProducerRetainsEveryOptionAndExclusionCounts(pretty As Boolean)
        Dim values = Enumerable.Range(0, 40).Select(Function(index) index * 0.3R + (index Mod 3) * 0.07R).Concat({Double.NaN, 7.0R}).ToArray()
        Dim groups = Enumerable.Range(0, 40).Select(Function(index) CObj(If(index Mod 2 = 0, "α 🧪", "β 🧪"))).Concat(New Object() {"α 🧪", Nothing}).ToArray()
        For rule = 0 To 3
            For plot = 0 To 3
                For orientation = 0 To If(plot = 3, 1, 0)
                    Dim options As New CategoricalHistogramOptions With {.PrettyBreaks = pretty,
                        .BinningRule = CType(rule, CategoricalHistogramBinningRule), .PlotType = CType(plot, CategoricalHistogramPlotType),
                        .ComparativeOrientation = CType(orientation, CategoricalHistogramComparativeOrientation)}
                    Dim data = CategoricalHistogramCore.Compute(values, groups, options)
                    Dim restored = AssertExactCategoricalRoundTrip("categorical-histogram-" & If(pretty, "pretty", "raw") & "-" & rule & "-" & plot & "-" & orientation, data)
                    Assert.AreEqual(42, restored.SourceObservationCount) : Assert.AreEqual(40, restored.UsableObservationCount)
                    Assert.AreEqual(2, restored.ExcludedObservationCount)
                    Assert.AreEqual("α 🧪", restored.Series(0).Name) : Assert.AreEqual("β 🧪", restored.Series(1).Name)
                    If pretty Then Assert.IsNull(restored.Edges) Else Assert.IsNotNull(restored.Edges)
                    If plot = 3 Then Assert.IsTrue(restored.Series.All(Function(item) item.PlotValues.All(Function(value) value >= 0)), "Stored comparative percentages retain their positive sign; host mirroring is separate.")
                Next
            Next
        Next
        Assert.IsTrue(New CategoricalHistogramOptions().PrettyBreaks, "The existing default remains enabled.")
    End Sub

    <TestMethod>
    Public Sub ActualCategoricalGroupIdentityRemainsClosedTypedAndFirstSeen()
        Dim groups As Object() = {CDec(1.25), True, CDec(1.25), True, CSng(7.5), CSng(7.5), CShort(9), CShort(9)}
        Dim data = CategoricalHistogramCore.Compute({1, 2, 3, 4, 5, 6, 7, 8}, groups, New CategoricalHistogramOptions With {.PrettyBreaks = False})
        Dim restored = AssertExactCategoricalRoundTrip("categorical-histogram-typed-groups", data)
        Assert.AreEqual(GetType(Decimal), restored.Series(0).GroupValue.GetType())
        Assert.AreEqual(GetType(Boolean), restored.Series(1).GroupValue.GetType())
        Assert.AreEqual(GetType(Single), restored.Series(2).GroupValue.GetType())
        Assert.AreEqual(GetType(Short), restored.Series(3).GroupValue.GetType())
        Dim unsupported = CategoricalHistogramCore.Compute({1, 2, 3, 4}, New Object() {New UnsupportedGroup(), New UnsupportedGroup(), "B", "B"})
        Assert.ThrowsException(Of ArgumentException)(Sub() PortableOutputCodec.WriteCategoricalHistogram(unsupported))
    End Sub

    Private NotInheritable Class UnsupportedGroup
        Public Overrides Function ToString() As String
            Return "unsupported synthetic group"
        End Function
    End Class

    <TestMethod>
    Public Sub ActualRawCategoricalProducerRetainsConstantSingletonNearlyConstantAndFallbackFacts()
        Dim samples As Double()() = {New Double() {5}, New Double() {0, 0, 0, 0}, New Double() {5, 5, 5, 5}, New Double() {-5, -5, -5, -5},
            New Double() {1, 1 + 2.0R ^ -40, 1 + 2.0R ^ -39, 1 + 3 * 2.0R ^ -40}, New Double() {0, 0, 0, 0, 0, 1}}
        For index = 0 To samples.Length - 1
            Dim groups = Enumerable.Range(0, samples(index).Length).Select(Function(row) If(row Mod 2 = 0, "first α", "second β")).ToArray()
            Dim data = CategoricalHistogramCore.Compute(samples(index), groups, New CategoricalHistogramOptions With {
                .PrettyBreaks = False, .BinningRule = CategoricalHistogramBinningRule.FreedmanDiaconis})
            Dim restored = AssertExactCategoricalRoundTrip("categorical-histogram-raw-edge-" & index, data)
            Assert.AreEqual(samples(index).Length, restored.UsableObservationCount)
            Assert.AreEqual(0, restored.ExcludedObservationCount)
        Next
    End Sub

    <TestMethod>
    Public Sub CategoricalOwningProducerKeepsExistingEmptyMissingNonfiniteAndInvalidOptionContracts()
        Assert.ThrowsException(Of ArgumentException)(Sub() CategoricalHistogramCore.Compute(New Double() {}, New String() {}))
        Assert.ThrowsException(Of ArgumentException)(Sub() CategoricalHistogramCore.Compute({Double.NaN, Double.NaN}, New String() {"A", "B"}))
        Assert.ThrowsException(Of ArgumentException)(Sub() CategoricalHistogramCore.Compute({1, 2}, New String() {"", Nothing}))
        Assert.ThrowsException(Of ArgumentException)(Sub() CategoricalHistogramCore.Compute({1, 2}, New String() {"A"}))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() CategoricalHistogramCore.Compute({1, Double.PositiveInfinity}, New String() {"A", "B"}))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() CategoricalHistogramCore.Compute({1, 2}, New String() {"A", "B"},
            New CategoricalHistogramOptions With {.BinningRule = CType(99, CategoricalHistogramBinningRule)}))
        Assert.ThrowsException(Of ArgumentException)(Sub() CategoricalHistogramCore.Compute({1, 2}, New String() {"A", "A"},
            New CategoricalHistogramOptions With {.PlotType = CategoricalHistogramPlotType.Comparative}))
    End Sub

    <TestMethod>
    Public Sub HistogramProfilesBoundActualProducerGroupCollectionsAndInputSize()
        Dim count = PortableOutputCodec.MaximumArtifacts + 1
        Dim values = Enumerable.Range(0, count).Select(Function(index) CDbl(index)).ToArray()
        Dim groups = Enumerable.Range(0, count).Select(Function(index) "synthetic-group-" & index).ToArray()
        Dim actual = CategoricalHistogramCore.Compute(values, groups, New CategoricalHistogramOptions With {.PrettyBreaks = False})
        Assert.AreEqual(count, actual.GroupCount, "The existing producer succeeds; the opt-in transport independently enforces its collection budget.")
        Assert.ThrowsException(Of ArgumentException)(Sub() PortableOutputCodec.WriteCategoricalHistogram(actual))
        Dim oversized = New String(" "c, PortableOutputCodec.MaximumCharacters + 1)
        Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadHistogram(oversized))
        Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadCategoricalHistogram(oversized))
    End Sub

    <TestMethod>
    Public Sub HistogramProfilesRejectMalformedShapeCountsTokensAndEnvelope()
        Dim histogram = PortableOutputCodec.WriteHistogram(HistogramBinningCore.ComputeWithEdges({1, 2, 3, 4, 5, 6}, "(Sturges)", False))
        For Each invalid In {histogram.Replace("""columns"":2", """columns"":3"), histogram.Replace("""isResultTable"":false", """isResultTable"":true"),
            histogram.Replace("""version"":1", """version"":2"), histogram & "{}", histogram.Replace("""version"":1", """version"":1,""version"":1"),
            histogram.Replace("""schema"":", """__type"":""bad"",""schema"":")}
            Assert.AreNotEqual(histogram, invalid)
            Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadHistogram(invalid))
        Next
        Dim categorical = PortableOutputCodec.WriteCategoricalHistogram(CategoricalHistogramCore.Compute({1, 2, 3, 4}, New String() {"A", "B", "A", "B"}, New CategoricalHistogramOptions With {.PrettyBreaks = False}))
        For Each invalid In {categorical.Replace("bars-with-legend", "unknown"), categorical.Replace("sturges", "unknown"), categorical.Replace("vertical", "unknown"),
            categorical.Replace("""sourceCount"":4", """sourceCount"":5"), categorical.Replace("""sampleSize"":2", """sampleSize"":0"),
            categorical.Replace("""series"":", """series"":null,""ignored"":"), categorical & "NaN"}
            Assert.AreNotEqual(categorical, invalid)
            Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadCategoricalHistogram(invalid))
        Next
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.WriteHistogram(Nothing))
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.ReadHistogram(Nothing))
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.WriteCategoricalHistogram(Nothing))
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.ReadCategoricalHistogram(Nothing))
    End Sub
End Class
