Option Explicit On
Option Strict On
Imports System
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text.Json
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PortableOutputCodecTests
    <TestMethod>
    Public Sub CompiledRuntimeRegistrationRemainsFourHandlersForTwoExistingIds()
        Dim handlers = AnalysisHandlerRegistry.All
        Assert.AreEqual(132, handlers.Count)
        Dim original = handlers.Where(Function(h) h.AnalysisId = "anova.oneway" OrElse h.AnalysisId = "nonparametric.kruskal-wallis").ToArray()
        Assert.AreEqual(4, original.Length)
        CollectionAssert.AreEqual(New String() {"anova.oneway", "nonparametric.kruskal-wallis"}, original.Select(Function(h) h.AnalysisId).Distinct(StringComparer.Ordinal).OrderBy(Function(id) id, StringComparer.Ordinal).ToArray())
        CollectionAssert.AreEqual(New String() {"agreement.bland-altman", "agreement.deming", "agreement.icc", "agreement.kappa", "agreement.lin-concordance", "agreement.passing-bablok", "anova.ancova", "anova.oneway", "anova.oneway-repeated-measures", "assumptions.homogeneity-of-variance", "assumptions.normality-tests", "assumptions.symmetry", "assumptions.univariate-outliers", "causal.propensity-score-matching", "contingency.mantel-haenszel", "contingency.proportions", "contingency.rxc", "contingency.two-by-two", "descriptive.statistics", "graphics.box-and-whiskers", "graphics.categorical-histogram", "graphics.cdf-plot", "graphics.histogram", "graphics.normal-plot", "graphics.roc-curve", "graphics.violin-plot", "multivariate.ca", "multivariate.discriminant", "multivariate.factor", "multivariate.hierarchical", "multivariate.hotelling-t-squared", "multivariate.kmeans", "multivariate.mca", "multivariate.pca", "nonparametric.cochrans-q", "nonparametric.friedman", "nonparametric.kendall-rank-correlation", "nonparametric.kruskal-wallis", "nonparametric.mann-whitney", "nonparametric.skillings-mack", "nonparametric.spearman-rank-correlation", "nonparametric.theil-sen-simple-regression", "nonparametric.wilcoxon-signed-rank", "parametric.paired-t-test", "parametric.unpaired-t-test", "regression.binomial-glm", "regression.gamma-glm", "regression.gaussian-identity", "regression.gee", "regression.linear-model", "regression.lmm", "regression.mmrm", "regression.multinomial-logit", "regression.negative-binomial-2", "regression.ordinal-logit", "regression.poisson-log", "regression.zero-inflated-poisson", "sample-size.bland-altman", "sample-size.cox-regression", "sample-size.icc", "sample-size.independent-proportions", "sample-size.log-rank", "sample-size.paired-t-test", "sample-size.single-proportion", "sample-size.unpaired-t-test", "spc.control-charts", "spc.multivariate-control-charts", "survival.aalen-johansen", "survival.cox-ph", "survival.fine-gray", "survival.kaplan-meier", "survival.logrank"}, handlers.Select(Function(h) h.AnalysisId).Distinct(StringComparer.Ordinal).OrderBy(Function(id) id, StringComparer.Ordinal).ToArray())
        Dim descriptive = handlers.Where(Function(h) h.AnalysisId = "descriptive.statistics").ToArray()
        Assert.AreEqual(2, descriptive.Length)
        CollectionAssert.AreEqual(New Type() {GetType(GroupedNumericData), GetType(SpreadsheetRangeData)}, descriptive.Select(Function(h) h.InputType).OrderBy(Function(t) t.Name, StringComparer.Ordinal).ToArray())
        For Each handler In descriptive
            Assert.AreEqual(GetType(DescriptiveStatisticsAnalysisOptions), handler.OptionsType)
        Next
        Dim independent = handlers.Where(Function(h) h.AnalysisId = "parametric.unpaired-t-test").ToArray()
        Assert.AreEqual(2, independent.Length)
        CollectionAssert.AreEqual(New Type() {GetType(GroupedNumericData), GetType(SpreadsheetRangeData)}, independent.Select(Function(h) h.InputType).OrderBy(Function(t) t.Name, StringComparer.Ordinal).ToArray())
        For Each handler In independent
            Assert.AreEqual(GetType(UnpairedTTestAnalysisOptions), handler.OptionsType)
        Next
        For Each handler In handlers
            StringAssert.StartsWith(handler.GetType().Namespace, "BESHStatNG.Excel.Common")
            Console.WriteLine("COMPILED_HANDLER {0} {1} {2} {3}", handler.AnalysisId, handler.GetType().FullName, handler.InputType.FullName, handler.OptionsType.FullName)
        Next
    End Sub
    Private Shared Function Scalars() As Object()
        Return {Nothing, "", "Žluťoučký 雪 " & ChrW(34) & "\" & vbLf & ChrW(0), True, False,
            CSByte(-128), CByte(255), Short.MinValue, UShort.MaxValue, Integer.MinValue, UInteger.MaxValue,
            Long.MinValue, ULong.MaxValue, BitConverter.Int32BitsToSingle(Integer.MinValue), Single.Epsilon,
            Single.MaxValue, Single.NaN, Single.NegativeInfinity, BitConverter.Int64BitsToDouble(Long.MinValue),
            Double.Epsilon, Double.MaxValue, Double.NaN, Double.PositiveInfinity, Double.NegativeInfinity,
            9.640677063823476E-37R, New Decimal(New Integer() {12300, 0, 0, &H40000}), Decimal.MaxValue,
            New String({ChrW(&HD800), "x"c, ChrW(&HDC00)}), BitConverter.Int64BitsToDouble(&H7FF8000000000031L),
            BitConverter.Int32BitsToSingle(&H7FC00031), New Decimal(New Integer() {0, 0, 0, Integer.MinValue Or &H1C0000})}
    End Function

    <DataTestMethod> <DataRow("en-US")> <DataRow("sk-SK")> <DataRow("de-DE")>
    Public Sub ScalarTypesBitsAnnotationsAndCultureAreLossless(culture As String)
        Dim prior = CultureInfo.CurrentCulture, priorUi = CultureInfo.CurrentUICulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo(culture)
            Dim expected = Scalars(), matrix(expected.Length - 1, 0) As Object
            For i = 0 To expected.Length - 1 : matrix(i, 0) = expected(i) : Next
            Dim model As New ResultTableOutputModel(matrix, pvalueColumns:={0, 0, 99},
                pvalueCells:={New ResultTableCellAddress(0, 0), New ResultTableCellAddress(0, 0), New ResultTableCellAddress(99, 99)})
            Dim source = OutputDocument.FromModel(model)
            Dim json = PortableOutputCodec.WriteDocument(source)
            Using parsed = JsonDocument.Parse(json)
                Assert.AreEqual(JsonValueKind.Object, parsed.RootElement.ValueKind)
            End Using
            Assert.IsFalse(json.Contains("BESHStatNG.Excel.Common"))
            Dim restored = DirectCast(PortableOutputCodec.ReadDocument(json).Artifacts(0), OutputTableArtifact).Model
            For i = 0 To expected.Length - 1 : SameScalar(expected(i), restored.Values(i, 0)) : Next
            CollectionAssert.AreEqual(model.PvalueColumns.ToArray(), restored.PvalueColumns.ToArray())
            Assert.AreEqual(3, restored.PvalueCells.Count)
            Assert.AreEqual(99, restored.PvalueCells(2).BodyRow)
            Assert.AreEqual(json, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(json)))
            CultureInfo.CurrentCulture = CultureInfo.InvariantCulture
            Assert.AreEqual(json, PortableOutputCodec.WriteDocument(source))
            Dim capture = Environment.GetEnvironmentVariable("BESH_TYPED_CAPTURE")
            If Not String.IsNullOrEmpty(capture) Then
                Directory.CreateDirectory(capture)
                File.WriteAllText(Path.Combine(capture, "scalar-types-" & culture & ".json"), json)
            End If
        Finally
            CultureInfo.CurrentCulture = prior : CultureInfo.CurrentUICulture = priorUi
        End Try
    End Sub

    Friend Shared Sub SameScalar(expected As Object, actual As Object)
        If expected Is Nothing Then : Assert.IsNull(actual) : Return : End If
        Assert.IsNotNull(actual)
        Assert.AreEqual(expected.GetType(), actual.GetType())
        If TypeOf expected Is Double Then
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(expected)), BitConverter.DoubleToInt64Bits(CDbl(actual)))
        ElseIf TypeOf expected Is Single Then
            Assert.AreEqual(BitConverter.SingleToInt32Bits(CSng(expected)), BitConverter.SingleToInt32Bits(CSng(actual)))
        ElseIf TypeOf expected Is Decimal Then
            CollectionAssert.AreEqual(Decimal.GetBits(CDec(expected)), Decimal.GetBits(CDec(actual)))
        Else
            Assert.AreEqual(expected, actual)
        End If
    End Sub

    <TestMethod>
    Public Sub UnavailableScatterRestoresWithoutInventedSeries()
        Dim original = StatisticalPlotSpec.Unavailable("constant", "Undefined geometry", "normality.sw.unavailable")
        Dim json = PortableOutputCodec.WritePlot(original), restored = PortableOutputCodec.ReadPlot(json)
        Assert.IsFalse(restored.Available)
        Assert.AreEqual(0, restored.Series.Count)
        Assert.AreEqual(original.Diagnostic, restored.Diagnostic)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(original.XMinimum), BitConverter.DoubleToInt64Bits(restored.XMinimum))
        Assert.AreEqual(json, PortableOutputCodec.WritePlot(restored))
        Dim unusual As New StatisticalPlotSpec("raw unavailable", "", "x", "y", -0.0R, Double.Epsilon, Double.PositiveInfinity,
            Double.NegativeInfinity, 7.0R, BitConverter.Int64BitsToDouble(&H7FF8000000000031L), True,
            Array.Empty(Of StatisticalPlotSeries)(), "unavailable", False)
        Dim raw = PortableOutputCodec.ReadPlot(PortableOutputCodec.WritePlot(unusual))
        Assert.IsTrue(raw.Logarithmic)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(unusual.XMinimum), BitConverter.DoubleToInt64Bits(raw.XMinimum))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(unusual.YMajorUnit), BitConverter.DoubleToInt64Bits(raw.YMajorUnit))
    End Sub

    <TestMethod>
    Public Sub ZeroLengthTableDimensionsAreDistinct()
        For Each shape As Integer() In New Integer()() {New Integer() {0, 0}, New Integer() {0, 3}, New Integer() {2, 0}}
            Dim values = DirectCast(Array.CreateInstance(GetType(Object), shape), Object(,))
            Dim model As New ResultTableOutputModel(values, isResultTable:=False)
            Dim restored = DirectCast(PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(OutputDocument.FromModel(model))).Artifacts(0), OutputTableArtifact)
            Assert.AreEqual(shape(0), restored.RowCount) : Assert.AreEqual(shape(1), restored.ColumnCount)
            Assert.IsFalse(restored.Model.IsResultTable)
        Next
    End Sub

    <DataTestMethod> <DataRow(0.05R)> <DataRow(0.03R)> <DataRow(0.999999999999R)>
    Public Sub CornfieldSelectedAlphaTravelsAsStoredGeometry(alpha As Double)
        Dim input = ContingencyInputPolicy.FromDialog(12, 8, 5, 15).Data
        Dim report = ContingencyReportPolicy.TwoByTwo(input, New TwoByTwoReportOptions With {.Alpha = alpha, .OddsRatio = True})
        Assert.IsTrue(report.Success)
        Dim interval = report.Intervals.Single(Function(i) i.Id = "or.cornfield")
        Assert.AreEqual(4.5R, interval.Estimate)
        If alpha = 0.05R Then
            Assert.AreEqual(1.132554665354169R, interval.LowerLimit, 0.00000000000001R)
            Assert.AreEqual(18.284424322570073R, interval.UpperLimit, 0.0000000000001R)
        ElseIf alpha = 0.03R Then
            'Owner's rounded 97% native observation is distinct from the 95% case.
            Assert.AreEqual(0.9870856R, interval.LowerLimit, 0.0000001R)
            Assert.AreEqual(21.61831R, interval.UpperLimit, 0.00001R)
        End If
        Dim original = ContingencyForestPlot.BuildOddsRatio(report.Intervals)
        Dim json = PortableOutputCodec.WritePlot(original), restored = PortableOutputCodec.ReadPlot(json)
        Dim endpoints = restored.Series.Single(Function(s) s.Name.Contains("Cornfield") AndAlso s.Name.EndsWith("interval", StringComparison.Ordinal)).XValues
        SameScalar(interval.LowerLimit, endpoints(0)) : SameScalar(interval.UpperLimit, endpoints(3))
        Dim selected = Environment.GetEnvironmentVariable("BESH_TYPED_CAPTURE")
        If Not String.IsNullOrEmpty(selected) Then File.WriteAllText(Path.Combine(selected, "cornfield-alpha-" & alpha.ToString("R", CultureInfo.InvariantCulture) & ".json"), json)
    End Sub

    <TestMethod>
    Public Sub CornfieldOverSupportDoesNotAcquireAnIntervalThroughTransport()
        Dim input = ContingencyInputPolicy.FromDialog(50000, 100000, 150000, 200000).Data
        Dim report = ContingencyReportPolicy.TwoByTwo(input, New TwoByTwoReportOptions With {.OddsRatio = True})
        Assert.IsTrue(report.Success)
        Assert.IsFalse(report.Intervals.Single(Function(i) i.Id = "or.cornfield").Available)
        Dim original = ContingencyForestPlot.BuildOddsRatio(report.Intervals)
        Dim restored = PortableOutputCodec.ReadPlot(PortableOutputCodec.WritePlot(original))
        Assert.AreEqual(original.Available, restored.Available)
        Assert.IsFalse(restored.Series.Any(Function(s) s.Name.Contains("Cornfield") AndAlso s.Name.EndsWith("interval", StringComparison.Ordinal)))
        Assert.AreEqual(original.Diagnostic, restored.Diagnostic)
    End Sub
End Class
