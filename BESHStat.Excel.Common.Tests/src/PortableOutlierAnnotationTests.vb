Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Runtime.Serialization.Json
Imports System.Text
Imports System.Xml
Imports System.Xml.Linq
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class PortableOutlierAnnotationTests
    Private Const Width As Integer = 19
    Private Const FirstCandidate As Integer = Width * 3

    <TestMethod>
    Public Sub ReviewedGrubbsAnnotationBindsToTheStoredDecisionAndOriginalPhysicalCell()
        Dim source = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "TestData", "TypedOutput", "outliers-grubbs-wide.json"))
        Dim restored = PortableOutputCodec.ReadDocument(source)
        Assert.AreEqual(source, PortableOutputCodec.WriteDocument(restored))
        Dim rows = restored.Artifacts.OfType(Of OutputTableArtifact)().Last().Model.Values
        Assert.AreEqual("A9", CStr(rows(3, 15)))
        Assert.AreEqual(100.0R, CDbl(rows(3, 8)))
        For Each name In {"cell-only", "coherent-cell", "wrong-group", "wrong-ordinal", "duplicate-row", "status",
                          "counts", "missing-row", "extra-row", "value-bits", "statistic", "critical", "wrong-method", "workbook"}
            RejectChange(source, "grubbs-" & name,
                Sub(root)
                    Dim table = AnnotationTable(root)
                    Dim values = table.Element("values")
                    Select Case name
                        Case "cell-only" : SetCell(values, FirstCandidate + 15, TextCell("A12"))
                        Case "coherent-cell"
                            SetCell(values, FirstCandidate + 13, Cell("int32", "12"))
                            SetCell(values, FirstCandidate + 15, TextCell("A12"))
                        Case "wrong-group" : SetCell(values, FirstCandidate, TextCell("group-2"))
                        Case "wrong-ordinal" : SetCell(values, FirstCandidate + 7, Cell("int32", "99"))
                        Case "duplicate-row" : AddRow(table, FirstCandidate)
                        Case "status" : SetCell(values, FirstCandidate + 9, TextCell("Candidate, not flagged"))
                        Case "counts" : SetCell(values, Width * 2 + 5, Cell("int32", "0"))
                        Case "missing-row"
                            values.Elements().Skip(FirstCandidate).ToArray().Remove()
                            table.Element("rows").Value = "3"
                        Case "extra-row"
                            AddRow(table, FirstCandidate)
                            SetCell(values, Width * 4 + 7, Cell("int32", "2"))
                        Case "value-bits" : SetCell(values, FirstCandidate + 8, Cell("double", "4059000000000001"))
                        Case "statistic" : SetCell(values, FirstCandidate + 17, Cell("double", "4000539DDEA4223E"))
                        Case "critical" : SetCell(values, FirstCandidate + 18, Cell("double", "3FFE31BF143B024C"))
                        Case "wrong-method" : SetCell(values, FirstCandidate + 2, TextCell("Rosner"))
                        Case "workbook" : SetCell(values, FirstCandidate + 10, TextCell("different workbook"))
                    End Select
                End Sub)
        Next
        Dim partialDocument = Parse(source)
        Dim chart = Artifact(partialDocument, "plot-grubbs-group-1")
        Dim payload = chart.Element("reference").Element("data").Element("payload")
        Dim nested = Parse(Encoding.Unicode.GetString(Convert.FromBase64String(payload.Value)))
        nested.Element("sources").Elements().Skip(1).ToArray().Remove()
        payload.Value = Base64(WriteJson(nested))
        Assert.AreEqual("A9", CStr(PortableOutputCodec.ReadDocument(WriteJson(partialDocument)).Artifacts.
            OfType(Of OutputTableArtifact)().Last().Model.Values(3, 15)))
        Dim target As New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.CurrentWorksheet, .StartRow = 2,
            .StartColumn = 2, .WorksheetName = "Output"}
        Dim plan = OfficeOutputPlanAdapter.Prepare(restored, OutputSemanticPlanner.Create(restored, Nothing, 0.05R),
            OutputLayoutPlanner.Create(restored, target))
        Dim annotation = plan.Tables.Last()
        Assert.AreEqual(4 * Width, annotation.Cells.Count)
        Assert.AreEqual("A9", annotation.Cells(FirstCandidate + 15).Value.TextValue)
        Assert.AreEqual(100.0R, annotation.Cells(FirstCandidate + 8).Value.NumberValue.Value)
    End Sub

    <DataTestMethod>
    <DataRow("masking", 8.0R, -8.1R)> <DataRow("threshold", 7.3R, -8.3R)>
    Public Sub RosnerDocumentBindsFinalMembershipBeyondTheFirstStepDecision(fixture As String, a As Double, b As Double)
        Dim values = {a, b}.Concat(Enumerable.Range(0, 28).Select(Function(i) CDbl(i Mod 7 - 3))).ToArray()
        Dim input As New SourcedGroupedNumericData({"1", "1", "too small"}, {values, values, New Double() {0, 0}},
            {New UnivariateObservationSource(0, 0, 1, 1, 9, 1, "book", "sheet", "Data", "A9:A39"),
             New UnivariateObservationSource(0, 1, 3, 1, 11, 1, "book", "sheet", "Data", "A9:A39"),
             New UnivariateObservationSource(1, 0, 1, 1, 9, 2, "book", "sheet", "Data", "B9:B39"),
             New UnivariateObservationSource(1, 1, 3, 1, 11, 2, "book", "sheet", "Data", "B9:B39")})
        Dim report = SharedAnalysisApplicationService.Run(AnalysisIds.UnivariateOutliers, input,
            New UnivariateOutliersOptions(AssumptionOutlierMethod.Rosner, includeDescriptive:=False, includeBoxPlot:=False))
        Dim original = OutputDocument.FromPreparedAnalysis(report.Document)
        Dim source = PortableOutputCodec.WriteDocument(original)
        Dim raw = Parse(source)
        Assert.AreEqual("3", raw.Element("version").Value)
        Dim witness = raw.Element("outlierAnnotations")
        Dim stepOne = Entry(Entry(witness.Element("groups"), 0).Element("steps"), 0)
        Dim decoded = PortableOutputCodec.ReadDocument(source)
        Assert.AreEqual(source, PortableOutputCodec.WriteDocument(decoded))
        Assert.AreEqual(0, decoded.Artifacts.OfType(Of OutputPlotArtifact)().Count())
        Dim candidate = decoded.Artifacts.OfType(Of OutputTableArtifact)().Last().Model.Values
        Assert.AreEqual("A9", CStr(candidate(3, 15)))
        Assert.AreEqual("A11", CStr(candidate(4, 15)))
        Assert.AreEqual(2, CInt(candidate(3, 16)))
        Assert.AreEqual(1, CInt(candidate(4, 16)))
        Assert.AreEqual("Confirmed outlier", CStr(candidate(4, 9)))
        If fixture = "masking" Then Assert.IsTrue(CDbl(candidate(4, 17)) < CDbl(candidate(4, 18)))
        Assert.AreEqual("Candidate, not flagged", CStr(candidate(5, 9)))
        Assert.AreEqual("Inference unavailable", CStr(candidate(candidate.GetLength(0) - 1, 3)))
        Assert.AreEqual("1", stepOne.Element("chosen").Value)
        Assert.IsNull(candidate(5, 15))

        For Each name In {"swap-coherent-source", "source-group", "same-value-group", "source-observation",
                          "source-duplicate", "missing-witness", "wrong-step", "orphan-step", "late-flag", "remaining"}
            RejectChange(source, "rosner-" & fixture & "-" & name,
                Sub(root)
                    Dim table = AnnotationTable(root)
                    Dim cells = table.Element("values")
                    Dim extension = root.Element("outlierAnnotations")
                    Dim group = Entry(extension.Element("groups"), 0)
                    Dim steps = group.Element("steps")
                    Dim firstSource = Entry(group.Element("candidates"), 0).Element("source")
                    Select Case name
                        Case "swap-coherent-source"
                            SetCell(cells, FirstCandidate + 14, Cell("int32", "2"))
                            SetCell(cells, FirstCandidate + 15, TextCell("B9"))
                        Case "source-group"
                            firstSource.Element("group").Value = "1"
                        Case "same-value-group"
                            Dim other = Entry(extension.Element("groups"), 1)
                            Dim secondSource = Entry(other.Element("candidates"), 0).Element("source")
                            Dim swap As New XElement(firstSource)
                            firstSource.ReplaceWith(New XElement(secondSource))
                            secondSource.ReplaceWith(swap)
                        Case "source-observation" : firstSource.Element("observation").Value = "99"
                        Case "source-duplicate"
                            firstSource.Element("worksheetRow").Value = "11"
                            SetCell(cells, FirstCandidate + 13, Cell("int32", "11"))
                            SetCell(cells, FirstCandidate + 15, TextCell("A11"))
                        Case "missing-witness"
                            extension.Remove()
                            root.Element("version").Value = "1"
                        Case "wrong-step" : SetCell(cells, FirstCandidate + 16, Cell("int32", "1"))
                        Case "orphan-step" : Entry(steps, 0).Element("chosen").Value = "99"
                        Case "late-flag" : SetCell(cells, Width * 5 + 9, TextCell("Confirmed outlier"))
                        Case "remaining" : Entry(steps, 1).Element("remaining").Value = "30"
                    End Select
                End Sub)
        Next

        Dim target As New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.NewWorksheet, .StartRow = 6,
            .StartColumn = 3, .WorksheetName = "Outliers"}
        Dim planBefore = OfficeOutputPlanAdapter.Prepare(original, OutputSemanticPlanner.Create(original, Nothing, 0.05R),
            OutputLayoutPlanner.Create(original, target))
        Dim planAfter = OfficeOutputPlanAdapter.Prepare(decoded, OutputSemanticPlanner.Create(decoded, Nothing, 0.05R),
            OutputLayoutPlanner.Create(decoded, target))
        CollectionAssert.AreEqual(planBefore.Tables.Select(Function(table) table.ArtifactId).ToArray(),
                                  planAfter.Tables.Select(Function(table) table.ArtifactId).ToArray())
        CollectionAssert.AreEqual(planBefore.Tables.SelectMany(Function(table) table.Cells).Select(AddressOf PlanCell).ToArray(),
                                  planAfter.Tables.SelectMany(Function(table) table.Cells).Select(AddressOf PlanCell).ToArray())
        Capture("outliers-rosner-" & fixture & "-partial", source)
    End Sub

    <TestMethod>
    Public Sub OmittedGeometryAndSignedZeroRetainAnIndependentCandidateWitness()
        Dim zero = BitConverter.Int64BitsToDouble(Long.MinValue)
        Dim groups = {New Double() {zero, 100, 100, 100, 100, 100}}.
            Concat(Enumerable.Repeat(New Double() {0, 0, 0, 0, 0, 0}, 20)).ToArray()
        Dim report = SharedAnalysisApplicationService.Run(AnalysisIds.UnivariateOutliers,
            New GroupedNumericData(Enumerable.Repeat("A", groups.Length).ToArray(), groups),
            New UnivariateOutliersOptions(includeDescriptive:=False, includeBoxPlot:=False))
        Dim document = OutputDocument.FromPreparedAnalysis(report.Document)
        Assert.AreEqual(0, document.Artifacts.OfType(Of OutputPlotArtifact)().Count())
        Dim source = PortableOutputCodec.WriteDocument(document)
        Dim raw = Parse(source)
        Dim group = Entry(raw.Element("outlierAnnotations").Element("groups"), 0)
        Assert.AreEqual("8000000000000000", Entry(group.Element("candidates"), 0).Element("value").Value)
        Assert.AreEqual(source, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(source)))
        RejectChange(source, "grubbs-signed-zero", Sub(root) SetCell(AnnotationTable(root).Element("values"), FirstCandidate + 8, Cell("double", "0000000000000000")))
        Capture("outliers-grubbs-omitted-signed-zero", source)
    End Sub

    <TestMethod>
    Public Sub RosnerCutoffTieRemainsAmbiguousAndRetainsPartialSources()
        Dim values = Enumerable.Repeat(100.0R, 11).Concat(Enumerable.Repeat(0.0R, 150)).ToArray()
        Dim data As New SourcedGroupedNumericData({"Tie"}, {values},
            {New UnivariateObservationSource(0, 0, 0, 0, 15, 0, "", "", "", "")})
        Dim result = SharedAnalysisApplicationService.Run(AnalysisIds.UnivariateOutliers, data,
            New UnivariateOutliersOptions(AssumptionOutlierMethod.Rosner, includeDescriptive:=False, includeBoxPlot:=False))
        Dim source = PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(result.Document))
        Dim decoded = PortableOutputCodec.ReadDocument(source)
        Assert.AreEqual(source, PortableOutputCodec.WriteDocument(decoded))
        Dim annotation = decoded.Artifacts.OfType(Of OutputTableArtifact)().Last().Model.Values
        Assert.AreEqual(10, CInt(annotation(2, 4)))
        Assert.AreEqual(0, CInt(annotation(2, 5)))
        Assert.AreEqual(11, CInt(annotation(2, 6)))
        Assert.AreEqual("Ambiguous candidate", CStr(annotation(3, 9)))
        Assert.AreEqual(15, CInt(annotation(3, 13)))
        Assert.IsNull(annotation(3, 14))
        Assert.IsNull(annotation(3, 15))
        Assert.IsNull(annotation(4, 13))
        RejectChange(source, "rosner-cutoff-coherent-forged-count",
            Sub(root)
                Dim cells = AnnotationTable(root).Element("values")
                Dim rowCount = cells.Elements().Count() \ Width
                For r = 2 To rowCount - 1
                    SetCell(cells, r * Width + 5, Cell("int32", "1"))
                Next
                SetCell(cells, FirstCandidate + 9, TextCell("Confirmed outlier"))
            End Sub)
        Capture("outliers-rosner-cutoff-tie", source)

        Dim none = SharedAnalysisApplicationService.Run(AnalysisIds.UnivariateOutliers, data,
            New UnivariateOutliersOptions(AssumptionOutlierMethod.None, includeDescriptive:=False, includeBoxPlot:=False))
        Dim noneJson = PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(none.Document))
        Assert.AreEqual(noneJson, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(noneJson)))
        RejectChange(noneJson, "none-unsupported-witness",
            Sub(root)
                Dim witness As New XElement(Parse(source).Element("outlierAnnotations"))
                witness.Element("tableId").Value = "table-0"
                witness.Element("method").Value = "None"
                Dim group = Entry(witness.Element("groups"), 0)
                group.Element("decision").Value = "NotTested"
                group.Element("rejected").Value = "0"
                group.Element("termination").Value = ""
                group.Element("candidates").RemoveNodes()
                group.Element("steps").RemoveNodes()
                root.Element("version").Value = "3"
                root.Add(witness)
            End Sub)
    End Sub

    Private Shared Sub RejectChange(original As String, name As String, mutate As Action(Of XElement))
        Dim root = Parse(original)
        mutate(root)
        Dim changed = WriteJson(root)
        Capture("rejected-" & name, changed)
        Dim failure = Assert.ThrowsException(Of FormatException)(
            Sub() PortableOutputCodec.ReadDocument(changed), name)
        Console.WriteLine("Outlier annotation rejection {0}: {1}", name, If(failure.InnerException?.Message, failure.Message))
    End Sub

    Private Shared Sub Capture(name As String, json As String)
        Dim directoryPath = Environment.GetEnvironmentVariable("BESH_OUTLIER_CAPTURE")
        If String.IsNullOrEmpty(directoryPath) Then Return
        Directory.CreateDirectory(directoryPath)
        File.WriteAllText(Path.Combine(directoryPath, name & ".json"), json, New UTF8Encoding(False, True))
    End Sub

    Private Shared Sub AddRow(table As XElement, index As Integer)
        Dim values = table.Element("values")
        For c = 0 To Width - 1
            values.Add(New XElement(Entry(values, index + c)))
        Next
        table.Element("rows").Value = (values.Elements().Count() \ Width).ToString(CultureInfo.InvariantCulture)
    End Sub

    Private Shared Function AnnotationTable(root As XElement) As XElement
        Dim encoded = Base64("Outlier row annotations")
        Return root.Element("artifacts").Elements().Single(Function(a) a.Element("kind").Value = "table" AndAlso
            Entry(a.Element("table").Element("values"), 0).Element("data").Value = encoded).Element("table")
    End Function

    Private Shared Function Artifact(root As XElement, id As String) As XElement
        Return root.Element("artifacts").Elements().Single(Function(a) a.Element("id").Value = Base64(id))
    End Function

    Private Shared Function TextCell(value As String) As XElement
        Return Cell("string", Base64(value))
    End Function

    Private Shared Function Cell(kind As String, value As String) As XElement
        Return New XElement("item", New XAttribute("type", "object"), New XElement("kind", New XAttribute("type", "string"), kind),
            New XElement("data", New XAttribute("type", "string"), value))
    End Function

    Private Shared Function Entry(array As XElement, index As Integer) As XElement
        Return array.Elements("item").ElementAt(index)
    End Function

    Private Shared Sub SetCell(array As XElement, index As Integer, cellValue As XElement)
        Entry(array, index).ReplaceWith(cellValue)
    End Sub

    Private Shared Function Parse(json As String) As XElement
        Using reader = JsonReaderWriterFactory.CreateJsonReader(Encoding.UTF8.GetBytes(json), XmlDictionaryReaderQuotas.Max)
            Return XElement.Load(reader)
        End Using
    End Function

    Private Shared Function WriteJson(root As XElement) As String
        Using stream As New MemoryStream()
            Using writer = JsonReaderWriterFactory.CreateJsonWriter(stream, Encoding.UTF8, False)
                WriteMember(writer, root)
            End Using
            Return Encoding.UTF8.GetString(stream.ToArray())
        End Using
    End Function

    Private Shared Sub WriteMember(writer As XmlWriter, node As XElement)
        Dim type = node.Attribute("type").Value
        writer.WriteStartElement(node.Name.LocalName)
        writer.WriteAttributeString("type", type)
        Select Case type
            Case "array", "object"
                For Each child In node.Elements()
                    WriteMember(writer, child)
                Next
            Case "string", "number", "boolean"
                writer.WriteString(node.Value)
        End Select
        writer.WriteEndElement()
    End Sub

    Private Shared Function PlanCell(cellValue As OfficeOutputCell) As Object
        Return (cellValue.Row, cellValue.Column, cellValue.Role, cellValue.IsPValue, cellValue.NumberFormat,
            cellValue.IsSignificant, cellValue.StrongEmphasis, cellValue.Value.Kind, cellValue.Value.NumberValue,
            cellValue.Value.TextValue, cellValue.Value.BooleanValue)
    End Function

    Private Shared Function Base64(value As String) As String
        Return Convert.ToBase64String(Encoding.Unicode.GetBytes(value))
    End Function
End Class
