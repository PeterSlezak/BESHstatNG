using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class NormalityWorkerTests
{
    [TestMethod]
    [DataRow(KolmogorovSmirnovNormalityMode.FixedNormal)]
    [DataRow(KolmogorovSmirnovNormalityMode.FittedNormalMonteCarlo)]
    public void WorkerReturnsNumericPrimaryCellsAndQualifiedLimit(KolmogorovSmirnovNormalityMode mode)
    {
        var ordinary = Enumerable.Range(1, 10).Select(i => (double)i).ToArray();
        var extreme = Enumerable.Range(1, 19).Select(i => (double)i).Append(1000d).ToArray();
        var options = new NormalityAnalysisOptions(.05, false, false,
            new KolmogorovSmirnovNormalityOptions(mode, 0, 1, 1999, 319));
        var input = new GroupedNumericData(["Ordinary", "Extreme"], [ordinary, extreme]);
        var document = NormalityWorkerContract.Compute(NormalityWorkerContract.Decode(NormalityWorkerContract.Capture(input, options)));
        var primary = document.Artifacts.OfType<OutputTableArtifact>().First().Model;
        Assert.AreEqual(16, primary.RowCount);
        Assert.AreEqual(3, primary.ColumnCount);
        Assert.AreEqual(0.9865768494104318, (double)primary.Values[11, 1], 1e-12);
        Assert.AreEqual(0.9952832028920645, (double)primary.Values[12, 1], 1e-10);
        Assert.AreEqual(0.01820044015852066, (double)primary.Values[14, 1], 1e-12);
        Assert.AreEqual(0.9756084917711185, (double)primary.Values[15, 1], 1e-10);
        Assert.AreEqual(1.407818993946013, (double)primary.Values[14, 2], 1e-12);
        Assert.AreEqual("p < 7.37 × 10⁻¹⁰ (approximation limit)", primary.Values[15, 2]);
    }


    [TestMethod]
    [DataRow(KolmogorovSmirnovNormalityMode.FixedNormal, 1999, false)]
    [DataRow(KolmogorovSmirnovNormalityMode.FixedNormal, 9999, true)]
    [DataRow(KolmogorovSmirnovNormalityMode.FittedNormalMonteCarlo, 1999, true)]
    [DataRow(KolmogorovSmirnovNormalityMode.FittedNormalMonteCarlo, 9999, false)]
    public void WorkerUsesTheSameDeterministicResultAndPhysicalObservationSources(
        KolmogorovSmirnovNormalityMode mode, int replicates, bool includeSupplements)
    {
        double[][] groups = [[-0.0, -0.5, 0.25, 1, 1.5, 2, 2.5, 3], [0, 0.25, 0.5, 1.5, 2.25, 3, 5, 7]];
        var sources = groups.SelectMany((group, g) => group.Select((_, index) =>
            new UnivariateObservationSource(g, index, 2 + index * 2 + g, 4, 20 + index * 2 + g, 8,
                "book", "sheet", "Merania ľ", "H19:H37")));
        var input = new SourcedGroupedNumericData(["A", "B"], groups, sources);
        var options = new NormalityAnalysisOptions(.07, includeSupplements, includeSupplements,
            new KolmogorovSmirnovNormalityOptions(mode, 1.7, 2.1, replicates, seed: 319),
            SpreadsheetHeaderMode.Required, SpreadsheetGroupedOrientation.LongFormat);

        var packet = NormalityWorkerContract.Decode(NormalityWorkerContract.Capture(input, options));
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(-0.0), BitConverter.DoubleToInt64Bits(packet.Groups[0][0]));
        Assert.AreEqual(22, packet.Sources[1].WorksheetRow);
        Assert.AreEqual("Merania ľ", packet.Sources[1].WorksheetName);
        Assert.AreEqual(options.KolmogorovSmirnov.Seed, packet.Seed);
        Assert.AreEqual(options.KolmogorovSmirnov.Replicates, packet.Replicates);

        var direct = OutputDocument.FromPreparedAnalysis(
            SharedAnalysisApplicationService.RunDocument(AnalysisIds.NormalityTests, input, options));
        var background = NormalityWorkerContract.Compute(packet);
        Assert.AreEqual(PortableOutputCodec.WriteDocument(direct), PortableOutputCodec.WriteDocument(background));
        Assert.IsTrue(background.Artifacts.OfType<OutputPlotArtifact>().Any(plot => plot.Id == "plot-ks-group-1"));
    }

    [TestMethod]
    public void FixedNormalWorkerKeeps10001Observations()
    {
        var observations = Enumerable.Range(1, 10001).Select(index => Math.Sin(index * 0.73) + Math.Cos(index * 0.31)).ToArray();
        var input = new GroupedNumericData(["A"], [observations]);
        var options = new NormalityAnalysisOptions(.05, false, false,
            new KolmogorovSmirnovNormalityOptions(KolmogorovSmirnovNormalityMode.FixedNormal, 0, 1, 1999, 319));
        var packet = NormalityWorkerContract.Decode(NormalityWorkerContract.Capture(input, options));
        CollectionAssert.AreEqual(observations, packet.Groups[0]);
        var actual = NormalityWorkerContract.Compute(packet);
        Assert.IsTrue(actual.Artifacts.OfType<OutputTableArtifact>().Any());
        var expected = OutputDocument.FromPreparedAnalysis(
            SharedAnalysisApplicationService.RunDocument(AnalysisIds.NormalityTests, input, options));
        Assert.AreEqual(PortableOutputCodec.WriteDocument(expected), PortableOutputCodec.WriteDocument(actual));
    }

    [TestMethod]
    public void WorkerRejectsInvalidSnapshotBeforeComputing()
    {
        Assert.ThrowsException<JsonException>(() => NormalityWorkerContract.Decode(""));
        Assert.ThrowsException<JsonException>(() => NormalityWorkerContract.Decode("""{"Version":1,"Names":[],"Groups":[]}"""));
    }
}
