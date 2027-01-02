using System.Globalization;
using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common.Nca;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class PkFormulaDispatcherTests
{
    private const string WorkbookA = "00000000000000000000000000000001";
    private const string WorkbookB = "00000000000000000000000000000002";
    private const string Producer = "Sheet1!E2";
    private static readonly object[] Bolus =
        [Column(0, 1, 2, 3, 4), Column(16, 8, 4, 2, 1)];

    public TestContext TestContext { get; set; } = null!;

    [TestMethod]
    public void OfficePkRejectsMeasuredZeroOriginAndInvalidatesPreviousHandle()
    {
        var dispatcher = new PkFormulaDispatcher();
        string previous = Handle(Invoke(dispatcher, "PKNCA", [.. Bolus, 160, "BOLUS"]));
        object[] invalid = [Bolus[0], Column(0, 8, 4, 2, 1)];
        var handle = Invoke(dispatcher, "PKNCA", [.. invalid, 160, "BOLUS"]);
        AssertError("#NUM!", handle);
        AssertError("#N/A", Invoke(dispatcher, "PKPARAMS", [previous]));
        var expectedIndependent = new Dictionary<string, double>
        {
            ["PKCMAX"] = 8, ["PKTMAX"] = 1, ["PKCLAST"] = 1, ["PKTLAST"] = 4,
            ["PKLAMBDAZ"] = Math.Log(2), ["PKTHALF"] = 1, ["PKCLAST_PRE"] = 1
        };
        var results = NcaFormulaCatalog.Scalars.ToDictionary(
            item => item.Id, item => Invoke(dispatcher, item.Id, item.RequiresDose
                ? [.. invalid, 160, "BOLUS"] : [.. invalid, "BOLUS"]));
        foreach (var result in results)
            TestContext.WriteLine($"NCF1 {result.Key} {result.Value.GetRawText()}");
        foreach (var result in results)
        {
            if (expectedIndependent.TryGetValue(result.Key, out double expected))
                AssertClose(expected, Numeric(result.Value), result.Key);
            else
                AssertError("#NUM!", result.Value);
        }

        AssertClose(22.5, Numeric(Invoke(dispatcher, "PKAUCT", [.. Bolus, "BOLUS"])), "restored default-linear AUCt");
        AssertClose(24, Numeric(Invoke(dispatcher, "PKAUMCT", [.. Bolus, "BOLUS"])), "restored default-linear AUMCt");
        string recovered = Handle(Invoke(dispatcher, "PKNCA", [.. Bolus, 160, "BOLUS", null, null, null, "LOG-LINEAR"]));
        var spill = Spill(dispatcher, recovered);
        AssertClose(15 / Math.Log(2), Find(spill, "AUCt")[1].GetDouble(), "restored log-linear AUCt");
        AssertClose(10, Find(spill, "Vd")[1].GetDouble(), "restored Vz");
        AssertClose(10, Find(spill, "vss-observed")[1].GetDouble(), "restored Vss");
    }

    [TestMethod]
    public void OfficePkParamsSpillCarriesStoredVariantAndMatchesNodeFixture()
    {
        var dispatcher = new PkFormulaDispatcher();
        var cases = new (string Name, string Route, bool Partial, bool Cutoff, object?[] Arguments)[]
        {
            ("ev", "EV", true, true, [Column(0, .1, .2, .3, .4), Column(0, 8, 1, 3, 1), 40, "EV",
                null, null, null, "LINEAR", Column(0, 0, 1, 1, 1), null, null, null, null, .4, .1, .2]),
            ("bolus", "BOLUS", false, false, [.. Bolus, 160, "BOLUS", null, null, null, "LOG-LINEAR"]),
            ("infusion", "INFUSION", false, true, [Column(0, 1, 2, 3, 4, 5), Column(0, 8, 4, 2, 1, .5), 80,
                "INFUSION", null, null, null, "LINEAR-UP/LOG-DOWN", null, 1, null, null, null, 5])
        };
        var replies = cases.Select(item =>
        {
            string token = Handle(Invoke(dispatcher, "PKNCA", item.Arguments, producer: item.Name));
            var reply = Invoke(dispatcher, "PKPARAMS", [token]);
            TestContext.WriteLine($"NCF3 {item.Name} {reply.GetRawText()}");
            return reply;
        }).ToArray();

        for (int i = 0; i < cases.Length; ++i)
        {
            var item = cases[i];
            var reply = replies[i];
            Assert.AreEqual("matrix", reply.GetProperty("kind").GetString());
            Assert.IsTrue(reply.TryGetProperty("spillSchema", out var schema), $"Missing spill schema for {item.Name}.");
            Assert.AreEqual(1, schema.GetInt32());
            var profile = reply.GetProperty("profile");
            Assert.AreEqual(item.Route, profile.GetProperty("route").GetString());
            Assert.AreEqual(item.Partial, profile.GetProperty("partial").GetBoolean());
            Assert.AreEqual(item.Cutoff, profile.GetProperty("cutoff").GetBoolean());
        }

        using var fixture = JsonDocument.Parse(File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "fixtures", "pk-params-spills.json")));
        for (int i = 0; i < cases.Length; ++i)
        {
            var expected = fixture.RootElement.GetProperty(cases[i].Name);
            foreach (string field in new[] { "version", "kind", "spillSchema", "profile" })
                Assert.IsTrue(JsonElement.DeepEquals(expected.GetProperty(field), replies[i].GetProperty(field)), field);
            var expectedRows = expected.GetProperty("value");
            var actualRows = replies[i].GetProperty("value");
            Assert.AreEqual(expectedRows.GetArrayLength(), actualRows.GetArrayLength(), cases[i].Name);
            for (int row = 0; row < expectedRows.GetArrayLength(); ++row)
            {
                Assert.AreEqual(5, actualRows[row].GetArrayLength());
                for (int column = 0; column < 5; ++column)
                {
                    var expectedCell = expectedRows[row][column];
                    var actualCell = actualRows[row][column];
                    string identity = $"{cases[i].Name} row {row} column {column}";
                    Assert.AreEqual(expectedCell.ValueKind, actualCell.ValueKind, identity);
                    if (expectedCell.ValueKind == JsonValueKind.Number && expectedCell.GetDouble() != 0)
                        AssertClose(expectedCell.GetDouble(), actualCell.GetDouble(), identity);
                    else
                        Assert.IsTrue(JsonElement.DeepEquals(expectedCell, actualCell), identity);
                }
            }
        }
    }

    [TestMethod]
    public void OfficePkAllScalarsMatchIndependentBolusAndSpill()
    {
        var dispatcher = new PkFormulaDispatcher();
        double k = Math.Log(2);
        double auc = 15 / k, aumc = 15 / (k * k) - 4 / k;
        double aucInf = 16 / k, aumcInf = 16 / (k * k);
        double[] expectations =
        [
            16, 0, 1, 4, auc, aumc, aumc / auc, k, 1, aucInf, aumcInf, 1 / k, 10 * k, 10,
            1, aucInf, aumcInf, 1 / k, 10 * k, 10
        ];
        string token = Handle(Invoke(dispatcher, "PKNCA",
            [.. Bolus, 160, "BOLUS", null, null, null, "LOG-LINEAR", new[] { new[] { "AUTO" } }]));
        var rows = Spill(dispatcher, token);
        CollectionAssert.AreEqual(new[] { "Endpoint", "Value", "Unit", "Status", "Tail" },
            rows[0].EnumerateArray().Select(cell => cell.GetString()).ToArray());
        var descriptors = NcaFormulaCatalog.Scalars;
        Assert.AreEqual(expectations.Length, descriptors.Count);
        for (int i = 0; i < expectations.Length; i++)
        {
            var descriptor = descriptors[i];
            object?[] args = descriptor.RequiresDose
                ? [.. Bolus, 160, "BOLUS", "LOG-LINEAR"]
                : [.. Bolus, "BOLUS", "LOG-LINEAR"];
            double actual = Numeric(Invoke(dispatcher, descriptor.Id, args));
            AssertClose(expectations[i], actual, descriptor.Id);
            var row = rows[i + 1];
            Assert.AreEqual(descriptor.Suffix, row[0].GetString());
            Assert.AreEqual(actual, row[1].GetDouble());
            Assert.AreEqual("available", row[3].GetString());
            Assert.AreEqual(descriptor.Tail, row[4].GetString());
        }
        AssertClose(10, Find(rows, "vss-observed")[1].GetDouble(), "Vss");
        AssertClose(22.5, Numeric(Invoke(dispatcher, "PKAUCT", [.. Bolus, "BOLUS"])), "default linear AUCt");
        AssertClose(24, Numeric(Invoke(dispatcher, "PKAUMCT", [.. Bolus, "BOLUS"])), "default linear AUMCt");
        AssertError("#VALUE!", Invoke(dispatcher, "PKCL", Bolus));
        string equivalent = Handle(Invoke(dispatcher, "PKNCA",
            [Column(0, 60, 120, 180, 240), Column(16000, 8000, 4000, 2000, 1000), .16, "BOLUS", "min", "ng/mL", "g",
                "LOG-LINEAR"], producer: "Sheet1!E3"));
        var equivalentRows = Spill(dispatcher, equivalent);
        AssertClose(aucInf, Find(equivalentRows, "AUCi")[1].GetDouble(), "normalized AUCi");
        Assert.AreEqual("mg*h/L", Find(equivalentRows, "AUCi")[2].GetString());
    }

    [TestMethod]
    public void OfficePkPreservesOptionalValuesNativeErrorsAndFiniteCells()
    {
        var dispatcher = new PkFormulaDispatcher();
        object?[] args = [Column(4, 0, 2, 1, 3), Column(1, 16, 4, 8, 2), "BOLUS", null,
            new object[][] { [true], [false], [1], [false], [1] }];
        AssertClose(Math.Log(2), Numeric(Invoke(dispatcher, "PKLAMBDAZ", args)), "unsorted Boolean/number mask");
        args[4] = new object[][] { [true], [false], [2], [false], [1] };
        AssertError("#VALUE!", Invoke(dispatcher, "PKLAMBDAZ", args));
        var error = Invoke(dispatcher, "PKCMAX", [
            new object[][] { [new { kind = "nonfinite" }], [new { kind = "error", raw = "#REF!", native = "office-ref" }] },
            new object[][] { [new { kind = "error", raw = "#N/A", native = "later" }], [0] }
        ]);
        AssertError("#REF!", error);
        Assert.AreEqual("office-ref", error.GetProperty("native").GetString());
        AssertError("#NUM!", Invoke(dispatcher, "PKCMAX", [
            new object[][] { [0], [1], [new { kind = "nonfinite" }] }, Column(0, 1, 2)
        ]));
        AssertError("#VALUE!", Invoke(dispatcher, "PKCMAX", [
            Column(0, 1, 2), new object[][] { [0], ["0"], [2] }
        ]));
        AssertError("#N/A", Invoke(dispatcher, "PKAUCT", [
            Column(0, 1, 2, 3), new object?[][] { [0], [4], [null], [1] }
        ]));
        AssertClose(4.5, Numeric(Invoke(dispatcher, "PKAUCT", [Column(0, 1, 2, 3), Column(0, 4, 0, 1)])),
            "zero is numeric");
        AssertError("#NUM!", Invoke(dispatcher, "PKAUCT", [Column(0, 1, 1), Column(0, 4, 2)]));
        AssertClose(1, Numeric(Invoke(dispatcher, "PKTMAX", [Column(0, 2, 1, 3), Column(0, 4, 4, 1)])),
            "earliest tied peak");
    }

    [TestMethod]
    public void OfficePkSpillsUnresolvedTailAndRetainsObservedResults()
    {
        var dispatcher = new PkFormulaDispatcher();
        object[] profile = [Column(0, .1, .2, .3, .4), Column(0, 8, 1, 3, 1)];
        object?[] manual = [.. profile, 40, "EV", null, null, null, null, Column(0, 0, 1, 1, 1)];
        foreach (var args in new object?[][] { [.. profile, 40, "EV"], manual })
        {
            var rows = Spill(dispatcher, Handle(Invoke(dispatcher, "PKNCA", args)));
            AssertClose(1.25, Find(rows, "AUCt")[1].GetDouble(), "observed AUCt");
            AssertClose(.21, Find(rows, "AUMCt")[1].GetDouble(), "observed AUMCt");
            foreach (string label in new[] { "Lambdaz", "AUCi", "AUCi_pre" })
            {
                var cell = Find(rows, label);
                Assert.AreEqual(JsonValueKind.Null, cell[1].ValueKind);
                Assert.AreEqual("unresolved-terminal-decline", cell[3].GetString());
            }
            Assert.AreEqual("route-not-applicable", Find(rows, "vss-observed")[3].GetString());
        }
        AssertError("#N/A", Invoke(dispatcher, "PKAUCI", [.. profile, "EV", "LINEAR", Column(0, 0, 1, 1, 1)]));
    }

    [TestMethod]
    public void OfficePkInvalidateEditedProducersAndFenceWorkbookAndWorker()
    {
        var dispatcher = new PkFormulaDispatcher();
        object[] regimen = [.. Bolus, 160, "BOLUS"];
        string first = Handle(Invoke(dispatcher, "PKNCA", regimen));
        Assert.AreEqual(first, Handle(Invoke(dispatcher, "PKNCA", regimen)));
        string independent = Handle(Invoke(dispatcher, "PKNCA", regimen, producer: "Sheet1!E3"));
        string otherBook = Handle(Invoke(dispatcher, "PKNCA", regimen, WorkbookB));
        Assert.AreNotEqual(first, independent);
        Assert.AreNotEqual(first, otherBook);
        AssertError("#N/A", Invoke(dispatcher, "PKPARAMS", [first], WorkbookB));
        AssertError("#N/A", Invoke(dispatcher, "PKPARAMS", [otherBook]));
        AssertError("#N/A", Invoke(dispatcher, "PKPARAMS", [first], null));
        AssertError("#VALUE!", Invoke(dispatcher, "PKPARAMS", ["LM:00000000000000000000000000000001"]));
        object[] edited = [Bolus[0], Column(18, 8, 4, 2, 1), 160, "BOLUS"];
        string second = Handle(Invoke(dispatcher, "PKNCA", edited));
        Assert.AreNotEqual(first, second);
        AssertClose(18, Find(Spill(dispatcher, second), "Cmax")[1].GetDouble(), "edited concentration");
        AssertError("#N/A", Invoke(dispatcher, "PKPARAMS", [first]));
        double clearance = Find(Spill(dispatcher, second), "CL")[1].GetDouble();
        string doseOnly = Handle(Invoke(dispatcher, "PKNCA", [edited[0], edited[1], 320, "BOLUS"]));
        AssertClose(2 * clearance, Find(Spill(dispatcher, doseOnly), "CL")[1].GetDouble(), "dose-only edit");
        AssertError("#N/A", Invoke(dispatcher, "PKPARAMS", [second]));
        string maskOnly = Handle(Invoke(dispatcher, "PKNCA", [edited[0], edited[1], 320, "BOLUS", null, null, null,
            null, Column(0, 0, 1, 1, 1)]));
        Assert.AreNotEqual(doseOnly, maskOnly);
        AssertError("#N/A", Invoke(dispatcher, "PKPARAMS", [doseOnly]));
        AssertError("#NUM!", Invoke(dispatcher, "PKNCA", [.. Bolus, 0, "BOLUS"]));
        AssertError("#N/A", Invoke(dispatcher, "PKPARAMS", [maskOnly]));
        AssertClose(16, Find(Spill(dispatcher, independent), "Cmax")[1].GetDouble(), "independent producer");
        var recovered = Handle(Invoke(dispatcher, "PKNCA", regimen));
        AssertError("#N/A", Invoke(dispatcher, "PKNCA", [], rejected: "#N/A"));
        AssertError("#N/A", Invoke(dispatcher, "PKPARAMS", [recovered]));
        var restarted = new PkFormulaDispatcher();
        AssertError("#N/A", Invoke(restarted, "PKPARAMS", [otherBook], WorkbookB));
        Assert.AreNotEqual(first, Handle(Invoke(restarted, "PKNCA", regimen)));
    }

    [TestMethod]
    public void OfficePkChecksInfusionOriginsBoundsAndResourceCaps()
    {
        var dispatcher = new PkFormulaDispatcher();
        object[] infusion = [Column(0, 1, 2, 3, 4, 5), Column(0, 8, 4, 2, 1, .5)];
        double k = Math.Log(2);
        AssertError("#NUM!", Invoke(dispatcher, "PKAUCT", [.. infusion, "INFUSION"]));
        AssertError("#VALUE!", Invoke(dispatcher, "PKAUCT", [.. infusion, "IV"]));
        AssertClose(4 + 7.5 / k, Numeric(Invoke(dispatcher, "PKAUCT",
            [.. infusion, "INFUSION", "LINEAR-UP/LOG-DOWN", null, 1])), "infusion analytic AUCt");
        string token = Handle(Invoke(dispatcher, "PKNCA", [.. infusion, 80, "INFUSION", null, null, null,
            "LINEAR-UP/LOG-DOWN", null, 1, null, null, null, 4, 1, 3]));
        var rows = Spill(dispatcher, token);
        AssertClose(4 + 7 / k, Find(rows, "cutoff-auc")[1].GetDouble(), "infusion cutoff");
        AssertClose(6 / k, Find(rows, "partial-auc")[1].GetDouble(), "infusion partial exposure");
        AssertError("#NUM!", Invoke(dispatcher, "PKPARAMS", [token], outputCells: "5"));
        AssertError("#NUM!", Invoke(dispatcher, "PKCMAX", infusion, inputCells: "10"));
        AssertError("#VALUE!", Invoke(dispatcher, "PKNCA", [.. Bolus, 160, "BOLUS", "weeks"]));
        AssertError("#VALUE!", Invoke(dispatcher, "PKNCA", [.. Bolus, 160, "BOLUS", null, null, null,
            null, null, null, "INVENTED"]));
        AssertError("#NUM!", Invoke(dispatcher, "PKNCA", [.. Bolus, 160, "BOLUS", null, null, null,
            null, null, null, null, null, null, null, 3, 1]));
        AssertError("#VALUE!", Invoke(dispatcher, "PKNCA", [Column(1, 2, 3), Column(8, 4, 2), 160, "BOLUS"]));
        Assert.AreEqual("", dispatcher.Dispatch("""{"version":2,"operation":"PKCMAX","args":[]}"""));
    }

#if BESH_NCA_PRIVATE_CHECKS
    [TestMethod]
    public void OfficePkPrivateFigure5MatchesAllScalarAndSpillValues()
    {
        var dispatcher = new PkFormulaDispatcher();
        var data = PrivateRows("figure5-profile.csv");
        var expected = PrivateRows("figure5-expected.csv");
        Assert.AreEqual(14, data.Length);
        Assert.AreEqual(20, expected.Length);
        var time = Column(data.Select(row => Parse(row[1])).ToArray());
        var conc = Column(data.Select(row => Parse(row[2])).ToArray());
        var mask = Column(data.Select(row => Parse(row[3])).ToArray());
        CollectionAssert.AreEqual(new[] { 8d, 12d, 16d, 24d },
            data.Where(row => Parse(row[3]) == 1d).Select(row => Parse(row[1])).ToArray());
        const int dose = 825;
        string token = Handle(Invoke(dispatcher, "PKNCA", [time, conc, dose, "EV", "h", "mg/L", "mg", "LINEAR", mask]));
        var rows = Spill(dispatcher, token);
        for (int i = 0; i < expected.Length; i++)
        {
            var descriptor = NcaFormulaCatalog.Scalars[i];
            Assert.AreEqual(descriptor.Id, expected[i][0]);
            double reference = Parse(expected[i][1]);
            object[] args = descriptor.RequiresDose ? [time, conc, dose, "EV", "LINEAR", mask] : [time, conc, "EV", "LINEAR", mask];
            double actual = Numeric(Invoke(dispatcher, descriptor.Id, args));
            TestContext.WriteLine(FormattableString.Invariant($"{descriptor.Id},{reference:R},{actual:R},{actual - reference:R}"));
            AssertClose(reference, actual, descriptor.Id);
            Assert.AreEqual(actual, rows[i + 1][1].GetDouble());
            Assert.AreEqual("available", rows[i + 1][3].GetString());
            Assert.AreEqual(descriptor.Tail, rows[i + 1][4].GetString());
        }
        Assert.AreEqual("CL/F", rows[13][0].GetString());
        Assert.AreEqual("Vz/F", rows[14][0].GetString());
        Assert.AreEqual("route-not-applicable", Find(rows, "vss-observed")[3].GetString());
    }

    [TestMethod]
    public void OfficePkPrivateComparatorsMatchEvAndInfusionTailIdentities()
    {
        var dispatcher = new PkFormulaDispatcher();
        using var ledger = JsonDocument.Parse(File.ReadAllText(PrivatePath("independent-results.json")));
        foreach (var (caseId, route, integration, duration) in new (int, string, string, double?)[]
        {
            (1, "EV", "LINEAR", null), (7, "INFUSION", "LINEAR-UP/LOG-DOWN", 1.5)
        })
        {
            var profile = PrivateRows($"private-case-{caseId}.csv");
            var reference = ledger.RootElement.GetProperty("cases").GetProperty(caseId.ToString(CultureInfo.InvariantCulture));
            var selected = reference.GetProperty("manualRows").EnumerateArray().Select(value => value.GetDouble()).ToArray();
            CollectionAssert.AreEqual(caseId == 1 ? new[] { 10d, 11d, 12d, 13d, 14d } : new[] { 16d, 17d, 18d }, selected);
            var time = Column(profile.Select(row => Parse(row[1])).ToArray());
            var conc = Column(profile.Select(row => Parse(row[2])).ToArray());
            var mask = Column(profile.Select(row => selected.Contains(Parse(row[0])) ? 1d : 0d).ToArray());
            var token = Handle(Invoke(dispatcher, "PKNCA",
                [time, conc, 825, route, "h", "mg/L", "mg", integration, mask, duration]));
            var rows = Spill(dispatcher, token);
            foreach (var (label, field, unit) in new[] { ("AUCt", "AUCt", "mg*h/L"), ("AUMCt", "AUMCt", "mg*h^2/L"),
                ("Lambdaz", "lambda", "1/h") })
            {
                double expected = Parse(reference.GetProperty(field).GetString()!);
                Verify(label, expected, unit);
                string id = "PK" + label.ToUpperInvariant();
                double scalar = Numeric(Invoke(dispatcher, id, [time, conc, route, integration, mask, duration]));
                Assert.AreEqual(Find(rows, label)[1].GetDouble(), scalar);
            }

            foreach (var (tail, suffix) in new[] { ("observed", ""), ("fitted", "_pre") })
            {
                var branch = reference.GetProperty(tail);
                Verify("AUCi" + suffix, Parse(branch.GetProperty("AUCinf").GetString()!), "mg*h/L");
                Verify("MRTi" + suffix, Parse(branch.GetProperty("MRTinf").GetString()!), "h");
                if (duration.HasValue)
                    Verify("vss-" + tail, Parse(branch.GetProperty("Vss").GetString()!), "L");
                else
                    Assert.AreEqual("route-not-applicable", Find(rows, "vss-" + tail)[3].GetString());
            }
            Assert.AreNotEqual(Find(rows, "AUCi")[1].GetDouble(), Find(rows, "AUCi_pre")[1].GetDouble());

            void Verify(string label, double expected, string unit)
            {
                var row = Find(rows, label);
                double actual = row[1].GetDouble();
                TestContext.WriteLine(FormattableString.Invariant($"Data {caseId},{label},{expected:R},{actual:R},{actual - expected:R}"));
                Assert.AreEqual(expected, actual, Math.Max(2e-12, 2e-12 * Math.Abs(expected)), label);
                Assert.AreEqual(unit, row[2].GetString());
                Assert.AreEqual("available", row[3].GetString());
            }
        }
    }

    private static string PrivatePath(string file)
    {
        string? path = Environment.GetEnvironmentVariable("BESH_NCA_PRIVATE_REFERENCE_DIR");
        Assert.IsFalse(string.IsNullOrEmpty(path), "Private reference directory is required for this focused unit.");
        return Path.Combine(path!, file);
    }

    private static string[][] PrivateRows(string file)
    {
        using var reader = File.OpenText(PrivatePath(file));
        var rows = new List<string[]>();
        while (reader.ReadLine() is { } line)
            rows.Add(line.Split(','));
        return rows.ToArray();
    }
#endif

    private static double Parse(string value) => double.Parse(value, CultureInfo.InvariantCulture);
    private static double[][] Column(params double[] values) => values.Select(v => new[] { v }).ToArray();

    private static JsonElement Invoke(PkFormulaDispatcher dispatcher, string operation, object?[] args,
        string? workbook = WorkbookA, string producer = Producer, string? rejected = null,
        string? inputCells = null, string? outputCells = null)
    {
        string request = JsonSerializer.Serialize(new { version = 1, operation, args, workbook, producer, rejected, inputCells, outputCells });
        using var result = JsonDocument.Parse(dispatcher.Dispatch(request));
        Assert.AreEqual(1, result.RootElement.GetProperty("version").GetInt32());
        return result.RootElement.Clone();
    }

    private static double Numeric(JsonElement result)
    {
        Assert.AreEqual("number", result.GetProperty("kind").GetString(), result.GetRawText());
        return result.GetProperty("value").GetDouble();
    }
    private static string Handle(JsonElement result)
    {
        Assert.AreEqual("handle", result.GetProperty("kind").GetString(), result.GetRawText());
        return result.GetProperty("value").GetString()!;
    }
    private static JsonElement[] Spill(PkFormulaDispatcher dispatcher, string token)
    {
        var result = Invoke(dispatcher, "PKPARAMS", [token]);
        Assert.AreEqual("matrix", result.GetProperty("kind").GetString(), result.GetRawText());
        var rows = result.GetProperty("value").EnumerateArray().ToArray();
        Assert.IsTrue(rows.All(row => row.GetArrayLength() == 5));
        return rows;
    }
    private static JsonElement Find(JsonElement[] rows, string endpoint) => rows.Single(row => row[0].GetString() == endpoint);

    private static void AssertError(string expected, JsonElement result)
    {
        Assert.AreEqual("error", result.GetProperty("kind").GetString(), result.GetRawText());
        Assert.AreEqual(expected, result.GetProperty("code").GetString(), result.GetRawText());
    }
    private static void AssertClose(double expected, double actual, string name) =>
        Assert.IsTrue(Math.Abs(expected - actual) <= 1e-12 + 1e-11 * Math.Abs(expected),
            FormattableString.Invariant($"{name}: expected {expected:R}, received {actual:R}"));
}
