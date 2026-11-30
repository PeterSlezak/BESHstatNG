Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Reflection
Imports System.Runtime.Serialization.Json
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.TestSupport
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class FriedmanPlotsTests
    Private Shared Function Model(key As String, Optional alpha As Double = 0.05) As FriedmanPreparation
        Dim x = FriedmanInputMatrix(key)
        Return FriedmanReportPolicy.Prepare(x, CreateTreatmentNames(x.GetLength(1)), alpha, New FriedmanPlotOptions(True, True))
    End Function
    Private Shared Function Groups(spec As FriedmanPlotSpec) As String()
        Return spec.Groups.Select(Function(g) String.Join(",", g.Members)).ToArray()
    End Function

    <DataTestMethod> <DataRow(0.05)> <DataRow(0.01)>
    Public Sub FourTreatmentTableAndOverlappingGroupsHaveOneSource(alpha As Double)
        Dim p = Model("four", alpha), s = p.Plots
        Assert.IsTrue(s.IsAvailable)
        Assert.AreEqual(p.Inference.CriticalDifference, s.CD)
        Assert.AreEqual(alpha, s.Alpha)
        Assert.AreEqual(s.CD.Value, CDbl(p.Tables(4).returnSelf()(11, 1)))
        CollectionAssert.AreEqual(New String() {"1,2", "2,3", "3,4"}, Groups(s))
        CollectionAssert.AreEqual(New Integer() {1, 2, 3, 4}, s.Points.Select(Function(t) t.Ordinal).ToArray())
        For Each mode In New Boolean() {False, True}
            Dim scene = FriedmanPlotScene.Build(s, mode), ruler = scene.Primitives.Single(Function(v) v.Id = "cd-ruler")
            Dim axis = scene.Primitives.Single(Function(v) v.Id = "rank-axis")
            Assert.AreEqual(s.CD.Value, (ruler.X2 - ruler.X) / ((axis.X2 - axis.X) / 3), 1.0E-14)
            Assert.AreEqual(4, scene.Primitives.Count(Function(v) v.Role = "treatment-marker"))
            Assert.AreEqual(If(mode, 0, 3), scene.Primitives.Count(Function(v) v.Role = "non-rejected-group"))
            Assert.IsTrue(scene.Primitives.Where(Function(v) v.Kind = "text").All(Function(v) v.Y + v.Y2 <= scene.Height))
        Next
    End Sub

    <TestMethod>
    Public Sub FiveRanksRetainThreeMaximalOverlappingCliques()
        Dim x(7, 4) As Double
        For r = 0 To 7
            For c = 0 To 4 : x(r, c) = c + 1 : Next
        Next
        Dim p = FriedmanReportPolicy.Prepare(x, CreateTreatmentNames(5), 0.05, New FriedmanPlotOptions(True))
        CollectionAssert.AreEqual(New String() {"1,2,3", "2,3,4", "3,4,5"}, Groups(p.Plots))
        CollectionAssert.AreEqual(New Integer() {0, 1, 2}, p.Plots.Groups.Select(Function(g) g.Lane).ToArray())
        For Each pair In p.Inference.Comparisons
            Assert.AreEqual(Not pair.Reject, p.Plots.Groups.Any(Function(g) g.Members.Contains(pair.FirstTreatment.Ordinal) AndAlso g.Members.Contains(pair.SecondTreatment.Ordinal)))
        Next
    End Sub

    <DataTestMethod> <DataRow("worked")> <DataRow("missing")> <DataRow("identical")> <DataRow("equal")> <DataRow("mixed")>
    Public Sub AdmissionAndDiagnosticsRemainExact(key As String)
        For Each alpha In New Double() {0.05, 0.01}
            Dim p = Model(key, alpha), s = p.Plots
            Assert.IsTrue(s.IsAvailable)
            Assert.AreEqual(p.Inference.BlockCount, s.BlockCount)
            Assert.AreEqual(p.Inference.NoWithinBlockDiscrimination, s.NoWithinBlockDiscrimination)
            For Each point In s.Points
                Dim t = p.Inference.Treatments.Single(Function(v) v.Ordinal = point.Ordinal)
                Assert.AreEqual(t.MeanRank, point.MeanRank) : Assert.AreEqual(t.SumRank, point.SumRank)
            Next
            If key = "identical" OrElse key = "equal" Then
                Assert.AreEqual(1, s.Groups.Length)
                Assert.AreEqual(s.Groups(0).LeftRank, s.Groups(0).RightRank)
                Assert.AreEqual("diamond", FriedmanPlotScene.Build(s, False).Primitives.Single(Function(v) v.Role = "non-rejected-group").Kind)
                Assert.AreEqual(key = "identical", s.NoWithinBlockDiscrimination.Value)
            End If
        Next
    End Sub

    <DataTestMethod> <DataRow("one")> <DataRow("empty")> <DataRow("nan")>
    Public Sub UnavailableSuppressesChartsAndKeepsOldTables(key As String)
        Dim p = Model(key)
        Assert.IsFalse(p.Plots.IsAvailable) : Assert.IsFalse(p.Plots.NativeAvailable)
        Assert.IsTrue(p.Plots.Diagnostic.Contains("unavailable"))
        Assert.ThrowsException(Of ArgumentException)(Sub() FriedmanPlotScene.Build(p.Plots, False))
        Dim old = FriedmanReportPolicy.CreateWithNemenyi(FriedmanInputMatrix(key), CreateTreatmentNames(3), 0.05)
        For i = 0 To old.Count - 1
            CollectionAssert.AreEqual(Tokens(old(i).returnSelf()), Tokens(p.Tables(i).returnSelf()))
        Next
    End Sub

    <DataTestMethod> <DataRow("")> <DataRow("sk-SK")>
    Public Sub CultureCopySerializationAndUnicodeLabelsStayDeterministic(culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim p = FriedmanReportPolicy.Prepare(FriedmanInputMatrix("four"), {"same", "same", "", "Ž α <& " & New String("x"c, 90)}, 0.05, New FriedmanPlotOptions(True, True))
            Dim s = p.Plots, copy = s.Points : copy(0) = Nothing
            Assert.IsNotNull(s.Points(0))
            Dim ids = s.Groups(0).Members : ids(0) = 100
            Assert.AreEqual(1, s.Groups(0).Members(0))
            Dim serializer As New DataContractJsonSerializer(GetType(FriedmanPlotSpec))
            Using stream As New MemoryStream
                serializer.WriteObject(stream, s) : stream.Position = 0
                Dim restored = CType(serializer.ReadObject(stream), FriedmanPlotSpec)
                Assert.AreEqual(FriedmanPlotScene.Build(s, False).ToSvg(), FriedmanPlotScene.Build(restored, False).ToSvg())
            End Using
            Dim svg = FriedmanPlotScene.Build(s, False).ToSvg()
            Assert.IsTrue(svg.Contains("&lt;&amp;")) : Assert.IsTrue(svg.Contains("same [1]")) : Assert.IsTrue(svg.Contains("same [2]"))
            Assert.AreEqual(s.SourceIdentity, FriedmanReportPolicy.Prepare(FriedmanInputMatrix("four"), {"same", "same", "", "Ž α <& " & New String("x"c, 90)}, 0.05, New FriedmanPlotOptions(True)).Plots.SourceIdentity)
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    ' Friend Core constructors are used reflectively only to supply exact boundary/graph
    ' snapshots. No production inference API or arithmetic is changed for these tests.
    Public Shared Function Synthetic(ranks As Double(), cd As Double, Optional forceLongEdge As Boolean = False) As FriedmanNemenyiResult
        Dim make As Func(Of Type, Object(), Object) = Function(t, args) Activator.CreateInstance(t, BindingFlags.Instance Or BindingFlags.NonPublic, Nothing, args, CultureInfo.InvariantCulture)
        Dim ts = ranks.Select(Function(r, i) CType(make(GetType(FriedmanNemenyiTreatment), {i + 1, "T" & i, r * 2, 2}), FriedmanNemenyiTreatment)).ToArray()
        Dim pairs As New System.Collections.Generic.List(Of FriedmanNemenyiComparison)
        For i = 0 To ts.Length - 2
            For j = i + 1 To ts.Length - 1
                Dim difference = ranks(i) - ranks(j), threshold = If(forceLongEdge AndAlso i = 0 AndAlso j = 2, 10.0, cd)
                pairs.Add(CType(make(GetType(FriedmanNemenyiComparison), {ts(i), ts(j), difference, Math.Abs(difference), 0.001, threshold, 0.05}), FriedmanNemenyiComparison))
            Next
        Next
        Return CType(make(GetType(FriedmanNemenyiResult), {FriedmanNemenyiStatus.Available, "Synthetic stored-decision fixture", 2, ranks.Length, 0.05, ts, pairs, False, False, True, 1.0, cd, cd, 0.0}), FriedmanNemenyiResult)
    End Function

    <TestMethod>
    Public Sub StoredStrictBoundaryAndPDisagreementAreAuthoritative()
        Dim atBoundary = FriedmanPlotSpec.Create(Synthetic({1, 2, 3}, 1))
        CollectionAssert.AreEqual(New String() {"1,2", "2,3"}, Groups(atBoundary))
        Assert.IsTrue(atBoundary.PValueDecisionDisagreement)
        Dim below = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(1.0) - 1)
        Assert.AreEqual(0, FriedmanPlotSpec.Create(Synthetic({1, 2, 3}, below)).Groups.Length)
        Dim above = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(1.0) + 1)
        CollectionAssert.AreEqual(Groups(atBoundary), Groups(FriedmanPlotSpec.Create(Synthetic({1, 2, 3}, above))))
        Assert.IsFalse(FriedmanPlotSpec.Create(Synthetic({1, 2, 3}, 0.5, True)).IsAvailable)
    End Sub

    <TestMethod>
    Public Sub FullNoneIsolatedAndExtendedRulerPreserveTrueRanks()
        Dim full = FriedmanPlotSpec.Create(Synthetic({1, 2, 3}, 8))
        Assert.AreEqual(9.0, full.DomainMaximum) : Assert.AreEqual(1, full.Groups.Length)
        Dim scene = FriedmanPlotScene.Build(full, False)
        Assert.AreEqual(3, scene.Primitives.Count(Function(p) p.Role = "rank-tick"))
        Assert.IsTrue(scene.Primitives.Single(Function(p) p.Id = "cd-ruler").X2 > scene.Primitives.Single(Function(p) p.Id = "rank-axis").X2)
        CollectionAssert.AreEqual(New String() {"1,2"}, Groups(FriedmanPlotSpec.Create(Synthetic({1, 1.25, 3}, 0.5))))
        Assert.AreEqual(0, FriedmanPlotSpec.Create(Synthetic({1, 2, 3}, 0.1)).Groups.Length)
    End Sub

    <TestMethod>
    Public Sub PortableTwoHundredHasNoTruncationAndClearExcelLimit()
        Dim s = FriedmanPlotSpec.Create(Synthetic(Enumerable.Range(1, 200).Select(Function(i) CDbl(i)).ToArray(), 2.5))
        Assert.IsTrue(s.IsAvailable) : Assert.IsFalse(s.NativeAvailable)
        Assert.IsTrue(s.NativeDiagnostic.Contains("60 treatments"))
        Assert.AreEqual(200, s.Points.Length) : Assert.AreEqual(198, s.Groups.Length)
        Dim scene = FriedmanPlotScene.Build(s, False)
        Assert.AreEqual(200, scene.Primitives.Count(Function(p) p.Role = "treatment-marker"))
        Assert.IsTrue(scene.Primitives.All(Function(p) Not Double.IsNaN(p.X) AndAlso Not Double.IsInfinity(p.X)))
        Assert.IsTrue(scene.Primitives.Where(Function(p) p.Role = "rank-tick-label").All(Function(p) p.X2 >= 7 * p.Text.Length AndAlso p.X + p.X2 <= scene.Width))
    End Sub

    <TestMethod>
    Public Sub BothOffRetainsEveryExistingTableAndUdfContract()
        Dim x = FriedmanInputMatrix("four"), names = CreateTreatmentNames(4), old = FriedmanReportPolicy.CreateWithNemenyi(x, names, 0.05)
        Dim p = FriedmanReportPolicy.Prepare(x, names, 0.05)
        Assert.IsNull(p.Plots)
        For i = 0 To old.Count - 1
            CollectionAssert.AreEqual(Tokens(old(i).returnSelf()), Tokens(p.Tables(i).returnSelf()))
        Next
        Assert.AreEqual(4, UdfInferencePreparation.BuildFriedmanMcpTables(x, names, 0.05).Count)
    End Sub

    <TestMethod>
    Public Sub ProductionSvgMatchesVersionedGeometryFixtures()
        Dim four = Model("four"), x(7, 4) As Double
        For r = 0 To 7
            For c = 0 To 4 : x(r, c) = c + 1 : Next
        Next
        Dim five = FriedmanReportPolicy.Prepare(x, {"A", "B", "C", "D", "E"}, 0.05, New FriedmanPlotOptions(True))
        Dim path = IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "Friedman52")
        Assert.AreEqual(IO.File.ReadAllText(IO.Path.Combine(path, "friedman-mean-four.svg")), FriedmanPlotScene.Build(four.Plots, True).ToSvg())
        Assert.AreEqual(IO.File.ReadAllText(IO.Path.Combine(path, "friedman-cd-five.svg")), FriedmanPlotScene.Build(five.Plots, False).ToSvg())
    End Sub

    <TestMethod>
    Public Sub ReorderedIdentitiesNarrowRanksAndInvalidSnapshotsAreExplicit()
        Dim original = FriedmanInputMatrix("four"), shuffled = CType(original.Clone(), Double(,)), perm = {3, 1, 0, 2}
        For r = 0 To 11
            For c = 0 To 3 : shuffled(r, c) = original(r, perm(c)) : Next
        Next
        Dim p = FriedmanReportPolicy.Prepare(shuffled, {"same", "", "same", "Ω"}, 0.05, New FriedmanPlotOptions(True))
        CollectionAssert.AreEqual(New Integer() {3, 2, 4, 1}, p.Plots.Points.Select(Function(t) t.Ordinal).ToArray())
        CollectionAssert.AreEqual(New String() {"3,2", "2,4", "4,1"}, Groups(p.Plots))
        Dim narrow = FriedmanPlotSpec.Create(Synthetic({1.5, 1.5000000000000002, 3}, 0.25))
        Assert.AreNotEqual(narrow.Points(0).MeanRank, narrow.Points(1).MeanRank)
        Assert.AreEqual(1.5, narrow.Points(0).MeanRank)
        Assert.AreEqual(1.5000000000000002, narrow.Points(1).MeanRank)
        Assert.IsFalse(FriedmanPlotSpec.Create(Synthetic({1, Double.NaN, 3}, 0.5)).IsAvailable)
        Assert.IsFalse(FriedmanPlotSpec.Create(Synthetic({1, 2, 3}, Double.PositiveInfinity)).IsAvailable)
        Assert.IsFalse(FriedmanPlotSpec.Create(Synthetic(Enumerable.Range(1, 201).Select(Function(i) CDbl(i)).ToArray(), 2)).IsAvailable)
        Dim invalidLabel = FriedmanReportPolicy.Prepare(FriedmanInputMatrix("four"), {"A", "B", "C", "bad" & Convert.ToChar(1)}, 0.05, New FriedmanPlotOptions(True))
        Assert.IsFalse(invalidLabel.Plots.IsAvailable)
        Dim enormousLabel = FriedmanReportPolicy.Prepare(FriedmanInputMatrix("four"), {New String("x"c, 2000), "B", "C", "D"}, 0.05, New FriedmanPlotOptions(True))
        Assert.IsFalse(enormousLabel.Plots.IsAvailable)
        Assert.IsTrue(enormousLabel.Plots.Diagnostic.Contains("no labels/groups are truncated"))
    End Sub

    <DataTestMethod> <DataRow("")> <DataRow("sk-SK")>
    Public Sub PublicationStyleRetainsTrueCdSpansAndLeftLabels(culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            For Each spec In New FriedmanPlotSpec() {Model("four").Plots, Model("identical").Plots, FriedmanPlotSpec.Create(Synthetic({1, 2, 3}, 8))}
                For Each mean In New Boolean() {False, True}
                    Dim scene = FriedmanPlotScene.Build(spec, mean), ps = scene.Primitives
                    Dim axis = ps.Single(Function(p) p.Id = "rank-axis"), scale = (axis.X2 - axis.X) / (spec.TreatmentCount - 1)
                    Assert.IsTrue(ps.Single(Function(p) p.Id = "cd-label").Text.StartsWith("Critical Difference = ", StringComparison.Ordinal))
                    Assert.AreEqual(If(mean, spec.TreatmentCount, 0), ps.Count(Function(p) p.Role = "visual-cd-span"))
                    Assert.AreEqual(0, ps.Count(Function(p) p.Role = "rank-leader" OrElse p.Role = "label-leader"))
                    For Each point In spec.Points
                        Dim marker = ps.Single(Function(p) p.Id = "marker-" & point.Ordinal)
                        Dim label = ps.Single(Function(p) p.Id = "label-" & point.Ordinal)
                        Assert.IsTrue(label.X + label.X2 < axis.X)
                        Assert.AreEqual(axis.X + (point.MeanRank - 1) * scale, marker.X, 1.0E-12)
                        Assert.AreEqual(5.0, FriedmanPublicationStyle.Radius(marker.Kind))
                        If mean Then
                            Dim span = ps.Single(Function(p) p.Id = "span-" & point.Ordinal)
                            Assert.AreEqual(spec.CD.Value, (span.X2 - span.X) / scale, 1.0E-13)
                            Assert.AreEqual(marker.X, (span.X + span.X2) / 2, 1.0E-12)
                            Assert.AreEqual(marker.Y, span.Y)
                            Assert.IsTrue(span.X >= label.X + label.X2 AndAlso span.X2 <= scene.Width - 39)
                            Assert.IsTrue(span.Text.Contains("not a confidence interval"))
                        End If
                    Next
                    Assert.IsTrue(ps.Where(Function(p) p.Kind = "text").All(Function(p) p.Y >= 0 AndAlso p.Y + p.Y2 <= scene.Height))
                    Dim svg = scene.ToSvg()
                    Assert.IsTrue(svg.Contains("data-style=""04A52-publication-refresh"""))
                    Assert.IsTrue(svg.Contains("font-family=""Arial"""))
                    Assert.IsTrue(svg.Contains("r=""5"" fill=""#242424"""))
                Next
            Next
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub
End Class
