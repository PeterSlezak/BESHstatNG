using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

[TestClass]
public sealed class PortableTransportConsumerTests
{
    [TestMethod]
    public void TypedReaderRejectsInvalidContractsBeforeConsumerMapping()
    {
        var source = OutputDocument.FromModel(new BESHStatNG.Core.ResultTableOutputModel(new object[,] { { -0.0, "雪", 1 } }));
        var json = PortableOutputCodec.WriteDocument(source);
        string Change(Action<JsonObject> change)
        {
            var root = JsonNode.Parse(json)!.AsObject(); change(root); return root.ToJsonString();
        }
        var invalid = new[] {
            "{}", "null", "{", json + "{}",
            json.Replace("\"version\":1", "\"version\":1,\"version\":1"),
            Change(r => r["version"] = 2), Change(r => r.Remove("schema")),
            Change(r => r["schema"] = "System.Object, System.Private.CoreLib"),
            Change(r => r["artifacts"] = null),
            Change(r => r["artifacts"]![0]!["table"]!["rows"] = int.MaxValue),
            Change(r => r["artifacts"]![0]!["table"]!["values"]![0]!["kind"] = "clr-type"),
            Change(r => r["artifacts"]![0]!["table"]!["values"]![0]!["data"] = "800000000000000"),
            Change(r => r["artifacts"]![0]!["diagnostic"] = new JsonObject()),
            Change(r => r["version"] = "1"),
            Change(r => r["artifacts"]![0]!["table"]!["isResultTable"] = "true"),
            Change(r => r["artifacts"]![0]!["table"]!["values"]![0]!["data"] = null),
            Change(r => r["__type"] = "Object:#System"),
            Change(r => r["artifacts"]![0]!.AsObject().Remove("caption")),
            json.Insert(1, "\"ignored\":NaN,"), json.Insert(1, "\"ignored\":Infinity,"),
            new string(' ', 8388609)
        };
        for (var index = 0; index < invalid.Length; index++)
        {
            var value = invalid[index];
            Assert.ThrowsException<FormatException>(() => PortableOutputCodec.ReadDocument(value), $"invalid[{index}] " + value[..Math.Min(value.Length, 200)]);
        }
        var extended = Change(r => r["futureMetadata"] = new JsonObject { ["note"] = "ignored" });
        Assert.AreEqual(json, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(extended)));
        Assert.ThrowsException<ArgumentNullException>(() => PortableOutputCodec.ReadDocument(null!));
        Assert.ThrowsException<ArgumentNullException>(() => PortableOutputCodec.ReadPlot(null!));
        Assert.ThrowsException<ArgumentException>(() => PortableOutputCodec.WriteDocument(OutputDocument.FromModel(
            new BESHStatNG.Core.ResultTableOutputModel(new object[100001, 1]))));
    }

    [TestMethod]
    public void LinearModelWeightedOutputTransportPreservesTheWorksheetRowAndNumericCell()
    {
        var values = new object[,] { { "Source row", "Selected row", "Fit position", "Fitted response" }, { 9, 2, 1, 4.0 } };
        var rows = new OutputTableArtifact("table-regression-diagnostic-rows",
            new BESHStatNG.Core.ResultTableOutputModel(values, headerTopRows: 1));
        var document = new OutputDocument(new[] { rows });
        var decoded = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(document));
        var table = (OutputTableArtifact)decoded.Artifacts.Single();
        Assert.AreEqual(9, table.Model.Values[1, 0]);
        Assert.AreEqual(4.0, table.Model.Values[1, 3]);
    }

    [DataTestMethod]
    [DataRow("anova.oneway")]
    [DataRow("nonparametric.kruskal-wallis")]
    public void ActualSharedProducerTransportFeedsExistingSemanticAndOfficePlanConsumer(string id)
    {
        var groups = new GroupedNumericData(new[] { "A 雪", "B", "A 雪" }, new[] { new double[] { 1, 2, 4, 5 }, new double[] { 3, 4, 5, 7 }, new double[] { 6, 7, 8, 10 } });
        var actual = SharedAnalysisApplicationService.Run(id, groups);
        var original = OutputDocument.FromResult(actual);
        var json = PortableOutputCodec.WriteDocument(original);
        var decoded = PortableOutputCodec.ReadDocument(json);
        OfficeOutputPlan Plan(OutputDocument document)
        {
            var semantics = OutputSemanticPlanner.Create(document, null, .05);
            var target = new SpreadsheetOutputTarget { Destination = SpreadsheetOutputDestination.CurrentWorksheet, StartRow = 6, StartColumn = 3 };
            var layout = OutputLayoutPlanner.Create(document, target, semanticPlan: semantics);
            return OfficeOutputPlanAdapter.Prepare(document, semantics, layout);
        }
        // Existing consumer performs typing/p-value styling/layout; the codec does not recalculate.
        var settings = new JsonSerializerOptions { PropertyNamingPolicy = JsonNamingPolicy.CamelCase };
        Assert.AreEqual(JsonSerializer.Serialize(Plan(original), settings), JsonSerializer.Serialize(Plan(decoded), settings));
        Assert.AreEqual(json, PortableOutputCodec.WriteDocument(decoded));
        Assert.IsTrue(original.Artifacts.Count > 0);
        var output = Environment.GetEnvironmentVariable("BESH_TYPED_CAPTURE");
        if (!string.IsNullOrEmpty(output))
        {
            Directory.CreateDirectory(output);
            File.WriteAllText(Path.Combine(output, id.Replace('.', '-') + ".json"), json);
        }
    }
}
