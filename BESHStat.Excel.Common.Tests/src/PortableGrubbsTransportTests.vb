Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass> <DoNotParallelize>
Public Class PortableGrubbsTransportTests
    Private Shared Function OwningSpec(kind As String) As GrubbsPlotSpec
        Dim label = "same " & Convert.ToChar(&H3B1) & Char.ConvertFromUtf32(&H1F9EA)
        If kind = "missing-result" Then Return GrubbsPlotSpec.Build(Nothing, "group-1", label)
        Dim values = If(kind.StartsWith("constant", StringComparison.Ordinal), New Double() {7, 7, 7, 7},
            If(kind = "tied", Enumerable.Repeat(0.0R, 18).Concat(New Double() {10, 10}).ToArray(),
                If(kind = "no-reject", New Double() {4, 0, 1, 1, 2}, New Double() {50, 10, 12, 11, 13})))
        Dim sources = Enumerable.Range(0, values.Length).Reverse().Select(Function(index)
            Return New UnivariateObservationSource(0, index, index + 2, 1,
                If(kind = "unknown-coordinates", 0, 101 + 3 * index), If(kind = "unknown-coordinates", 0, 4),
                "synthetic-book " & label, "synthetic-sheet " & label, label, "D101:D158")
        End Function).ToArray()
        Dim report = AssumptionReportPolicy.Build(New AssumptionReportInput({values}, {label}, sources),
            New AssumptionReportOptions(AssumptionReportKind.Outliers, outlierMethod:=AssumptionOutlierMethod.Grubbs, descriptive:=True))
        Assert.IsTrue(report.Success)
        Dim actual = report.GrubbsResults(0)
        Select Case kind
            Case "partial-source"
                Return GrubbsPlotSpec.Build(actual.Result, actual.GroupId, actual.GroupLabel, actual.Sources.Take(1))
            Case "duplicate-source"
                Return GrubbsPlotSpec.Build(actual.Result, actual.GroupId, actual.GroupLabel, {sources(0), sources(0)})
            Case "mixed-source"
                Dim other As New UnivariateObservationSource(1, 0, 2, 2, 202, 5, label, label, label, "E202")
                Return GrubbsPlotSpec.Build(actual.Result, actual.GroupId, actual.GroupLabel, {sources(0), other})
            Case "constant-null-source"
                Return GrubbsPlotSpec.Build(actual.Result, actual.GroupId, actual.GroupLabel, New UnivariateObservationSource() {Nothing})
            Case Else
                Return actual.PreparePlot()
        End Select
    End Function

    Private Shared Sub SameBits(expected As Double, actual As Double)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(expected), BitConverter.DoubleToInt64Bits(actual))
    End Sub

    Private Shared Sub SameDoubles(expected As Double(), actual As Double())
        CollectionAssert.AreEqual(expected.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray(),
                                  actual.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray())
    End Sub

    Private Shared Sub SameResult(expected As GrubbsResult, actual As GrubbsResult)
        If expected Is Nothing Then
            Assert.IsNull(actual)
            Return
        End If
        Assert.IsNotNull(actual)
        Assert.AreEqual(expected.N, actual.N)
        SameDoubles(expected.Values, actual.Values)
        CollectionAssert.AreEqual(expected.ConsideredIndices, actual.ConsideredIndices)
        CollectionAssert.AreEqual(expected.MaximumCandidateIndices, actual.MaximumCandidateIndices)
        SameBits(expected.Mean, actual.Mean)
        SameBits(expected.StandardDeviation, actual.StandardDeviation)
        SameBits(expected.ObservedStatistic, actual.ObservedStatistic)
        SameBits(expected.CriticalStatistic, actual.CriticalStatistic)
        SameBits(expected.Alpha, actual.Alpha)
        Assert.AreEqual(expected.StatisticAvailable, actual.StatisticAvailable)
        Assert.AreEqual(expected.Rejected, actual.Rejected)
        Assert.AreEqual(expected.SelectedIndex, actual.SelectedIndex)
        Assert.AreEqual(expected.LegacyConclusion, actual.LegacyConclusion)
        Assert.AreEqual(expected.SelectedExtreme, actual.SelectedExtreme)
        Assert.AreEqual(expected.IdentityDiagnostic, actual.IdentityDiagnostic)
        Assert.AreEqual(expected.Status, actual.Status)
    End Sub

    Private Shared Sub SameSource(expected As UnivariateObservationSource, actual As UnivariateObservationSource)
        If expected Is Nothing Then
            Assert.IsNull(actual)
            Return
        End If
        Assert.IsNotNull(actual)
        Assert.AreEqual(expected.GroupIndex, actual.GroupIndex)
        Assert.AreEqual(expected.ObservationIndex, actual.ObservationIndex)
        Assert.AreEqual(expected.SelectedRow, actual.SelectedRow)
        Assert.AreEqual(expected.SelectedColumn, actual.SelectedColumn)
        Assert.AreEqual(expected.WorksheetRow, actual.WorksheetRow)
        Assert.AreEqual(expected.WorksheetColumn, actual.WorksheetColumn)
        Assert.AreEqual(expected.WorkbookId, actual.WorkbookId)
        Assert.AreEqual(expected.WorksheetId, actual.WorksheetId)
        Assert.AreEqual(expected.WorksheetName, actual.WorksheetName)
        Assert.AreEqual(expected.Address, actual.Address)
    End Sub

    Private Shared Sub SamePlot(expected As StatisticalPlotSpec, actual As StatisticalPlotSpec)
        Assert.AreEqual(expected.Key, actual.Key)
        Assert.AreEqual(expected.Title, actual.Title)
        Assert.AreEqual(expected.XAxisTitle, actual.XAxisTitle)
        Assert.AreEqual(expected.YAxisTitle, actual.YAxisTitle)
        Assert.AreEqual(expected.Available, actual.Available)
        Assert.AreEqual(expected.Diagnostic, actual.Diagnostic)
        Assert.AreEqual(expected.Logarithmic, actual.Logarithmic)
        SameBits(expected.XMinimum, actual.XMinimum)
        SameBits(expected.XMaximum, actual.XMaximum)
        SameBits(expected.XMajorUnit, actual.XMajorUnit)
        SameBits(expected.YMinimum, actual.YMinimum)
        SameBits(expected.YMaximum, actual.YMaximum)
        SameBits(expected.YMajorUnit, actual.YMajorUnit)
        Assert.AreEqual(expected.Series.Count, actual.Series.Count)
        For index = 0 To expected.Series.Count - 1
            Dim left = expected.Series(index), right = actual.Series(index)
            Assert.AreEqual(left.Name, right.Name)
            Assert.AreEqual(left.Markers, right.Markers)
            Assert.AreEqual(left.Connect, right.Connect)
            Assert.AreEqual(left.Color, right.Color)
            Assert.AreEqual(left.Dashed, right.Dashed)
            Assert.AreEqual(left.Emphasis, right.Emphasis)
            CollectionAssert.AreEqual(left.Labels, right.Labels)
            SameDoubles(left.XValues, right.XValues)
            SameDoubles(left.YValues, right.YValues)
        Next
    End Sub

    Public Shared Function AssertExactGrubbsRoundTrip(key As String, original As GrubbsPlotSpec) As GrubbsPlotSpec
        Dim json = PortableOutputCodec.WriteGrubbs(original), restored = PortableOutputCodec.ReadGrubbs(json)
        SameResult(original.Result, restored.Result)
        Assert.AreEqual(original.Sources.Count, restored.Sources.Count)
        For index = 0 To original.Sources.Count - 1
            SameSource(original.Sources(index), restored.Sources(index))
        Next
        SamePlot(original.Plot, restored.Plot)
        Assert.AreEqual(original.Available, restored.Available)
        Assert.AreEqual(original.Diagnostic, restored.Diagnostic)
        Assert.AreEqual(json, PortableOutputCodec.WriteGrubbs(restored))
        Dim selected = Environment.GetEnvironmentVariable("BESH_TYPED_CAPTURE")
        If Not String.IsNullOrEmpty(selected) Then
            Dim directory = Path.Combine(selected, If(Environment.Version.Major < 5, "net48", "net10"))
            System.IO.Directory.CreateDirectory(directory)
            File.WriteAllText(Path.Combine(directory, key & ".json"), json, New UTF8Encoding(False))
        End If
        Return restored
    End Function

    <DataTestMethod>
    <DataRow("unique")> <DataRow("tied")> <DataRow("no-reject")> <DataRow("constant")>
    <DataRow("partial-source")> <DataRow("unknown-coordinates")> <DataRow("duplicate-source")>
    <DataRow("mixed-source")> <DataRow("constant-null-source")> <DataRow("missing-result")>
    Public Sub ActualGrubbsProducerRestoresFullResultGeometryAndOriginalSourceOrder(kind As String)
        Dim original = OwningSpec(kind), restored = AssertExactGrubbsRoundTrip("grubbs-full-" & kind, original)
        If kind = "unique" Then
            Assert.IsTrue(restored.Result.SelectedIndex.HasValue)
            Assert.AreEqual(0, restored.Result.SelectedIndex.Value, "The first admitted observation stays the flagged observation.")
            Assert.AreEqual(4, restored.Sources(0).ObservationIndex, "The reversed source sidecar is not sorted during transport.")
            Assert.AreEqual(0, restored.Sources.Last().ObservationIndex)
        ElseIf kind = "tied" Then
            Assert.IsTrue(restored.Result.Rejected)
            Assert.IsFalse(restored.Result.SelectedIndex.HasValue)
            CollectionAssert.AreEqual(New Integer() {18, 19}, restored.Result.MaximumCandidateIndices)
        ElseIf kind = "no-reject" Then
            Assert.IsFalse(restored.Result.Rejected)
            Assert.IsFalse(restored.Result.SelectedIndex.HasValue)
        End If
        If {"constant", "duplicate-source", "mixed-source", "constant-null-source", "missing-result"}.Contains(kind) Then
            Assert.IsFalse(restored.Available)
            Assert.AreEqual(0, restored.Plot.Series.Count)
            Assert.IsFalse(String.IsNullOrEmpty(restored.Diagnostic))
        End If
    End Sub

    <TestMethod>
    Public Sub GrubbsFullProfileRejectsChangedFlagsIndicesAndSourceBindings()
        Dim json = PortableOutputCodec.WriteGrubbs(OwningSpec("unique"))
        Dim changed = {
            json.Replace("""n"":5", """n"":4"),
            json.Replace("""candidates"":[0]", """candidates"":[0,0]"),
            json.Replace("""considered"":[0,1,2,3,4]", """considered"":[1,0,2,3,4]"),
            json.Replace("""selectedIndex"":0", """selectedIndex"":1"),
            json.Replace("""statisticAvailable"":true", """statisticAvailable"":false"),
            json.Replace("""rejected"":true", """rejected"":false"),
            json.Replace("""observationIndex"":4", """observationIndex"":99"),
            json.Replace("""result"":{", """result"":null,""ignoredResult"":{")}
        For Each malformed In changed
            Assert.AreNotEqual(json, malformed)
            Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadGrubbs(malformed))
        Next
        Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadGrubbs(json.Insert(1, """version"":1,")))
        Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadGrubbs(json.Insert(1, """__type"":""System.Object:#System"",")))
        Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadGrubbs(json.Replace("""version"":1", """version"":2")))
        Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadGrubbs(json & "{}"))
    End Sub

    <TestMethod>
    Public Sub GrubbsAvailableGeometryRequiresOwningDomainButUnavailableFactsRemainLossless()
        For Each kind In {"empty-candidates", "zero-critical", "negative-observed"}
            Dim original = OwningSpec(If(kind = "empty-candidates", "tied", If(kind = "negative-observed", "no-reject", "unique")))
            Assert.IsTrue(original.Available)
            Dim unavailable = GrubbsPlotSpec.Build(original.Result, "synthetic-unavailable", "synthetic unavailable",
                {original.Sources(0), original.Sources(0)})
            Assert.IsFalse(unavailable.Available)
            Dim before As String, after As String
            Select Case kind
                Case "empty-candidates"
                    before = """candidates"":[18,19]" : after = """candidates"":[]"
                Case "zero-critical"
                    before = """critical"":""" & BitConverter.DoubleToInt64Bits(original.Result.CriticalStatistic).ToString("X16", CultureInfo.InvariantCulture) & """"
                    after = """critical"":""0000000000000000"""
                Case Else
                    before = """observed"":""" & BitConverter.DoubleToInt64Bits(original.Result.ObservedStatistic).ToString("X16", CultureInfo.InvariantCulture) & """"
                    after = """observed"":""BFF0000000000000"""
            End Select
            Dim availableJson = PortableOutputCodec.WriteGrubbs(original), unavailableJson = PortableOutputCodec.WriteGrubbs(unavailable)
            Assert.IsTrue(availableJson.Contains(before)) : Assert.IsTrue(unavailableJson.Contains(before))
            Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadGrubbs(availableJson.Replace(before, after)))
            'These fields cannot support drawable geometry. An already unavailable
            'snapshot retains them and its original diagnostic without recomputation.
            Dim retainedJson = unavailableJson.Replace(before, after), retained = PortableOutputCodec.ReadGrubbs(retainedJson)
            Assert.IsFalse(retained.Available)
            Assert.AreEqual(unavailable.Diagnostic, retained.Diagnostic)
            Assert.AreEqual(retainedJson, PortableOutputCodec.WriteGrubbs(retained))
            Select Case kind
                Case "empty-candidates" : Assert.AreEqual(0, retained.Result.MaximumCandidateIndices.Length)
                Case "zero-critical" : SameBits(0.0R, retained.Result.CriticalStatistic)
                Case Else : SameBits(-1.0R, retained.Result.ObservedStatistic)
            End Select
        Next
    End Sub

    <TestMethod>
    Public Sub GrubbsFullProfileBoundsSourceCollectionsAndKeepsNullApisDistinct()
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.WriteGrubbs(Nothing))
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.ReadGrubbs(Nothing))
        Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadGrubbs(New String(" "c, PortableOutputCodec.MaximumCharacters + 1)))
        Dim original = OwningSpec("unique")
        Dim excessive = GrubbsPlotSpec.Build(original.Result, "bounded", "synthetic",
            Enumerable.Repeat(original.Sources(0), PortableOutputCodec.MaximumValues + 1))
        Assert.IsFalse(excessive.Available)
        Assert.ThrowsException(Of ArgumentException)(Sub() PortableOutputCodec.WriteGrubbs(excessive))
    End Sub
End Class
