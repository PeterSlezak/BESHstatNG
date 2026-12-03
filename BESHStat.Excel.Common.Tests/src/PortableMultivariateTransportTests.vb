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
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass> <DoNotParallelize>
Public Class PortableMultivariateTransportTests
    Private Shared Sub Number(b As StringBuilder, value As Double)
        b.Append(BitConverter.DoubleToInt64Bits(value).ToString("X16", CultureInfo.InvariantCulture)).Append(";")
    End Sub
    Private Shared Sub Numbers(b As StringBuilder, value As Array)
        If value Is Nothing Then
            b.Append("NULL;") : Return
        End If
        b.Append(value.Rank).Append(":")
        For axis = 0 To value.Rank - 1 : b.Append(value.GetLength(axis)).Append(",") : Next
        For Each numberValue As Double In value : Number(b, numberValue) : Next
    End Sub
    Private Shared Sub Text(b As StringBuilder, value As String)
        If value Is Nothing Then
            b.Append("NULL;") : Return
        End If
        b.Append(value.Length).Append(":").Append(value).Append(";")
    End Sub
    Private Shared Sub Texts(b As StringBuilder, values As String())
        If values Is Nothing Then
            b.Append("NULL;") : Return
        End If
        b.Append(values.Length).Append("[")
        For Each value In values : Text(b, value) : Next
    End Sub
    Private Shared Sub Integers(b As StringBuilder, values As Integer())
        b.Append(If(values Is Nothing, "NULL", String.Join(",", values))).Append(";")
    End Sub
    Private Shared Sub Axes(b As StringBuilder, values As IEnumerable(Of MultivariateAxisMap))
        For Each axis In values
            b.Append("AXIS:").Append(CInt(axis.Kind)).Append(":").Append(axis.Items.Count)
            For Each item In axis.Items
                b.Append(item.ResultIndex).Append(":").Append(CInt(item.State)).Append(":").Append(If(item.SourcePosition.HasValue, item.SourcePosition.Value.ToString(CultureInfo.InvariantCulture), "NULL"))
                b.Append(":").Append(If(item.SourceRowId.HasValue, item.SourceRowId.Value.ToString(CultureInfo.InvariantCulture), "NULL"))
                Text(b, item.Name) : Text(b, item.SourceKey) : Text(b, item.DisplayLabel)
            Next
        Next
    End Sub
    Private Shared Sub Shape(b As StringBuilder, value As MultivariateArrayShape)
        If value Is Nothing Then
            b.Append("NULL;") : Return
        End If
        b.Append(value.Rows).Append(":").Append(value.Columns).Append(":").Append(value.Available).Append(";")
    End Sub
    Private Shared Sub Views(b As StringBuilder, values As IEnumerable(Of MultivariatePlotViewSnapshot))
        For Each view In values
            Dim binding = view.Binding, request = binding.Request
            b.Append(CInt(request.Kind)).Append(":").Append(CInt(request.DataRole)).Append(":").Append(request.Axis).Append(":").Append(request.RowContribution).Append(":").Append(request.MinimumDimensions)
            Number(b, request.Scaling) : b.Append(CInt(binding.RowAxis)).Append(":").Append(CInt(binding.ColumnAxis)).Append(":").Append(binding.DisplayRows)
            Shape(b, binding.RowPointShape) : Shape(b, binding.ColumnPointShape)
            Text(b, view.Diagnostic) : b.Append(view.Available).Append(":").Append(view.Series.Count)
            Numbers(b, view.Values) : Texts(b, view.Labels)
            If view.Axes Is Nothing Then
                b.Append("NOAXES;")
            Else
                For Each axis In {view.Axes.X, view.Axes.Y}
                    Number(b, axis.Min) : Number(b, axis.Max) : Number(b, axis.Scale)
                Next
            End If
            If view.Biplot Is Nothing Then
                b.Append("NOBIPLOT;")
            Else
                Numbers(b, view.Biplot.ScoreX) : Numbers(b, view.Biplot.ScoreY) : Numbers(b, view.Biplot.LoadingX) : Numbers(b, view.Biplot.LoadingY)
            End If
            For Each series In view.Series
                Text(b, series.Name) : b.Append(CInt(series.Role)).Append(":").Append(CInt(series.OrdinalKind))
                Numbers(b, series.XValues) : Numbers(b, series.YValues) : Texts(b, series.Labels) : Integers(b, series.SourceOrdinals)
                If series.ModelRowIds Is Nothing Then
                    b.Append("NOIDS;")
                Else
                    For Each id In series.ModelRowIds : b.Append(If(id.HasValue, id.Value.ToString(CultureInfo.InvariantCulture), "NULL")).Append(",") : Next
                End If
                If series.SourceAxis Is Nothing Then b.Append("NOSOURCE;") Else Axes(b, {series.SourceAxis})
            Next
        Next
    End Sub
    Private Shared Function Snapshot(value As CorrespondencePlotSnapshot) As String
        Dim b As New StringBuilder()
        b.Append(value.IsMultiple).Append(":").Append(value.FactorCount)
        Numbers(b, value.Eigenvalues) : Numbers(b, value.Percents) : Numbers(b, value.RowFactors) : Numbers(b, value.ColumnFactors)
        Texts(b, value.RowLabels) : Texts(b, value.ColumnLabels) : Axes(b, value.Axes) : Views(b, value.Views)
        Return b.ToString()
    End Function
    Private Shared Function Snapshot(value As ComponentPlotSnapshot) As String
        Dim b As New StringBuilder()
        b.Append(value.ObservationCount).Append(":").Append(value.VariableCount).Append(":").Append(value.RetainedComponents)
        Numbers(b, value.Eigenvalues) : Numbers(b, value.IndividualPercent) : Numbers(b, value.CumulativePercent)
        Numbers(b, value.Scores) : Numbers(b, value.Loadings) : Integers(b, value.ModelRowIds)
        Texts(b, value.VariableNames) : Texts(b, value.ObservationLabels) : Texts(b, value.Groups) : Axes(b, value.Axes) : Views(b, value.Views)
        Return b.ToString()
    End Function
    Private Shared Sub Capture(key As String, json As String)
        Dim selected = Environment.GetEnvironmentVariable("BESH_TYPED_CAPTURE")
        If String.IsNullOrEmpty(selected) Then Return
        Dim directory = Path.Combine(selected, If(Environment.Version.Major < 5, "net48", "net10"))
        System.IO.Directory.CreateDirectory(directory)
        File.WriteAllText(Path.Combine(directory, key & ".json"), json, New UTF8Encoding(False))
    End Sub
    Public Shared Function AssertExactCorrespondenceRoundTrip(key As String, original As CorrespondencePlotSnapshot) As CorrespondencePlotSnapshot
        Dim json = PortableOutputCodec.WriteCorrespondence(original), restored = PortableOutputCodec.ReadCorrespondence(json)
        Assert.AreEqual(Snapshot(original), Snapshot(restored), "All stored display facts, percent roles, provenance and ordered views remain exact.")
        Assert.AreEqual(json, PortableOutputCodec.WriteCorrespondence(restored)) : Capture(key, json)
        Return restored
    End Function
    Public Shared Function AssertExactComponentsRoundTrip(key As String, original As ComponentPlotSnapshot) As ComponentPlotSnapshot
        Dim json = PortableOutputCodec.WriteComponents(original), restored = PortableOutputCodec.ReadComponents(json)
        Assert.AreEqual(Snapshot(original), Snapshot(restored), "Every matrix/vector/series/axis/view leaf is compared independently of JSON serialization.")
        Assert.AreEqual(json, PortableOutputCodec.WriteComponents(restored)) : Capture(key, json)
        Return restored
    End Function
    Private Shared Function OwnerCa(labelled As Boolean, oneAxis As Boolean) As CorrespondencePlotSnapshot
        'Exact accepted numerical table from CorrespondenceInputRouteTests.Counts(0),
        'the authenticated owner B2:E6 reproduction: five rows, four count columns, N=193.
        Dim counts = If(oneAxis, New Integer(,) {{0, 3, 7}, {4, 8, 2}}, New Integer(,) {{4, 2, 3, 2}, {4, 3, 7, 4}, {25, 10, 12, 4}, {18, 24, 33, 13}, {10, 6, 7, 2}})
        Dim n = counts.GetLength(0), p = counts.GetLength(1), ids = Enumerable.Range(2, n).ToArray()
        Dim rowLabels = Enumerable.Range(0, n).Select(Function(index) "duplicate α 🧪").ToArray(), names = Enumerable.Range(0, p).Select(Function(index) "column " & index).ToArray()
        Dim input = If(labelled, MultivariateCorrespondenceInputPolicy.Labelled(n, p + 1, (New String() {"row label"}).Concat(names).ToArray(), ids, rowLabels),
            MultivariateCorrespondenceInputPolicy.Unlabelled(n, p, names, ids))
        Dim model As New CA
        model.data(counts, If(labelled, rowLabels, Nothing), If(labelled, names, Nothing)) : model.Calculate()
        Dim projection = MultivariateComponentProjectionPolicy.SimpleCa(input, model, counts)
        Return CorrespondencePlotSnapshot.Capture(model, projection)
    End Function
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualOwner193CountTableAndLabelledEquivalentRetainIndividualAxisPercents(labelled As Boolean)
        Dim original = OwnerCa(labelled, False), restored = AssertExactCorrespondenceRoundTrip("correspondence-owner193-" & If(labelled, "labelled", "numerical"), original)
        Assert.AreEqual(3, restored.FactorCount) : Assert.AreEqual(5, restored.Views.Count)
        Assert.IsTrue(restored.Views.All(Function(view) view.Available))
        Assert.AreEqual(87.76R, restored.Percents(0, 0), 0.01R) : Assert.AreEqual(11.76R, restored.Percents(1, 0), 0.01R)
        Assert.AreNotEqual(BitConverter.DoubleToInt64Bits(restored.Percents(1, 0)), BitConverter.DoubleToInt64Bits(restored.Percents(1, 1)))
        Dim columns = restored.Axes.Single(Function(axis) axis.Kind = MultivariateSemanticAxis.ContingencyColumns)
        Assert.AreEqual(If(labelled, 1, 0), columns.Items(0).SourcePosition.Value)
    End Sub
    <TestMethod>
    Public Sub ActualOneAxisCaPreservesUnavailableViewsWithoutInventingGeometry()
        Dim restored = AssertExactCorrespondenceRoundTrip("correspondence-one-axis", OwnerCa(False, True))
        Assert.AreEqual(1, restored.FactorCount) : Assert.AreEqual(2, restored.Views.Where(Function(view) view.Available).Count())
        Assert.IsTrue(restored.Views.Where(Function(view) Not view.Available).All(Function(view) view.Series.Count = 0 AndAlso view.Axes Is Nothing))
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(5)> <DataRow(16)>
    Public Sub ActualMcaRetainsCategoryOwnershipAmbiguityAndHiddenRows(caseNumber As Integer)
        Dim data = MultivariateOutputFixture.McaData(caseNumber), input = MultivariateOutputFixture.Input(MultivariateAnalysisKind.MCA, data), model As New CA
        model.DataMultiple(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2strArray(data.FinalData), input.VariableNames) : model.Calculate()
        Dim projection = MultivariateComponentProjectionPolicy.Mca(New MultivariateMcaTransformIntent(input, caseNumber Mod 2 = 1), model, data.FinalData)
        Dim restored = AssertExactCorrespondenceRoundTrip("correspondence-mca-" & caseNumber, CorrespondencePlotSnapshot.Capture(model, projection))
        Assert.IsTrue(restored.IsMultiple)
        Dim map = restored.Views.Single(Function(view) view.Binding.Request.Kind = MultivariatePlotKind.Correspondence)
        Assert.IsFalse(map.Binding.DisplayRows)
        If map.Available Then Assert.AreEqual(2, map.Series.Count, "Hidden MCA rows remain carried because the native axis owner includes them.")
        If caseNumber = 16 Then Assert.IsTrue(restored.Axes.Single(Function(axis) axis.Kind = MultivariateSemanticAxis.Categories).Items.Any(Function(item) item.State = MultivariateMappingState.Ambiguous))
    End Sub
    <DataTestMethod> <DataRow(11)> <DataRow(27)> <DataRow(59)>
    Public Sub ActualPcaRetainsEveryComponentBiplotAndNonconsecutiveAdmittedRowIdentity(caseNumber As Integer)
        Dim data = MultivariateOutputFixture.PcaData(caseNumber), options = MultivariateOutputFixture.PcaOptions(caseNumber)
        Dim labels = MultivariateOutputFixture.RowLabels(data, caseNumber), groups = MultivariateOutputFixture.Groups(data, caseNumber)
        Dim input = MultivariateOutputFixture.Input(MultivariateAnalysisKind.PCA, data, labels, groups), model As New PCA
        model.dataInputs(data.DataDbl, input.SourceRowIds, input.VariableNames, options.Label) : options.Configure(model, 1000, 0.000000000001R) : model.Calculate(options.CoreRetention, options.Value)
        Dim projection = MultivariateComponentProjectionPolicy.Pca(input, model, options, data.FinalData)
        Dim restored = AssertExactComponentsRoundTrip("components-pca-" & caseNumber, ComponentPlotSnapshot.Capture(model, projection))
        CollectionAssert.AreEqual(data.RowIds, restored.ModelRowIds) : Assert.AreEqual(8, restored.Views.Count)
        CollectionAssert.AreEqual(New Double() {0, 0.5, 1}, restored.Views.Where(Function(view) view.Binding.Request.Kind = MultivariatePlotKind.Biplot).Select(Function(view) view.Binding.Request.Scaling).ToArray())
        Assert.IsTrue(restored.Views.All(Function(view) view.Available = (restored.RetainedComponents >= view.Binding.Request.MinimumDimensions)))
        If caseNumber = 27 Then Assert.AreEqual(6, restored.ObservationCount, "The existing acquisition subset, including omitted source rows, is retained.")
    End Sub
    <TestMethod>
    Public Sub LeafOrdinalTransportRequiresTheExistingObservationsAxisWithoutNormalizingKnownFields()
        'Wire-domain positive/negative controls, not claims that the CA producer
        'uses leaf ordinals. Its actual ModelPositionZeroBased route is tested above.
        Dim original = PortableOutputCodec.WriteCorrespondence(OwnerCa(False, False))
        Dim leaf = original.Replace("""ordinalKind"":""ModelPositionZeroBased""", """ordinalKind"":""InputOrdinalOneBased""").
            Replace("""axisKind"":""ContingencyColumns""", """axisKind"":""Observations""").
            Replace("""axisKind"":""ContingencyRows""", """axisKind"":""Observations""").
            Replace("""ordinals"":[0,1,2,3]", """ordinals"":[1,2,3,4]").
            Replace("""ordinals"":[0,1,2,3,4]", """ordinals"":[1,2,3,4,5]")
        Assert.AreNotEqual(original, leaf)
        Dim restored = PortableOutputCodec.ReadCorrespondence(leaf)
        Assert.AreEqual(leaf, PortableOutputCodec.WriteCorrespondence(restored), "Accepted known fields must not change when re-encoded.")
        Dim contradictory = leaf.Replace("""axisKind"":""Observations""", """axisKind"":""LoadingVariables""")
        Assert.AreNotEqual(leaf, contradictory)
        Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadCorrespondence(contradictory))
    End Sub
    <TestMethod>
    Public Sub MultivariateProfilesRejectWrongShapesKnownEnumsFlagsUnionAndEnvelope()
        Dim json = PortableOutputCodec.WriteCorrespondence(OwnerCa(False, False))
        For Each bad In {json.Replace("""factors"":3", """factors"":2"), json.Replace("ContingencyRows", "UnknownAxis"),
            json.Replace("""available"":true", """available"":false"), json.Replace("""minimumDimensions"":1", """minimumDimensions"":2"),
            json.Replace("""columns"":2", """columns"":2147483647"), json.Replace("""axis"":0", """axis"":2147483647"),
            json.Replace("""version"":1", """version"":2"), json.Insert(1, """version"":1,"), json.Insert(1, """__type"":""bad"","), json & "{}"}
            Assert.AreNotEqual(json, bad) : Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadCorrespondence(bad))
        Next
        Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadComponents(json))
        Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadCorrespondence(New String(" "c, PortableOutputCodec.MaximumCharacters + 1)))
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.WriteCorrespondence(Nothing))
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.ReadCorrespondence(Nothing))
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.WriteComponents(Nothing))
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.ReadComponents(Nothing))
    End Sub
End Class
