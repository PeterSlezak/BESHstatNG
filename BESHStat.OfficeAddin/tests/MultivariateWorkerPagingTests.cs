using System.Buffers;
using System.Text;
using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core;
using BESHStatNG.Core.Multivariate;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class MultivariateWorkerPagingTests
{
    [TestMethod]
    public async Task CompactCorrespondencePagesRoundTripAndRefuseCorruption()
    {
        const int rows = 630, columns = 140;
        var source = new SpreadsheetRangeData
        {
            WorkbookName = "Office correspondence",
            WorksheetName = "Data",
            Address = $"B12:{SpreadsheetRangeAddress.ColumnLetters(columns + 1)}{rows + 11}",
            RowCount = rows,
            ColumnCount = columns
        };
        for (int row = 0; row < rows; row++)
        {
            var values = new List<SpreadsheetCellValue>(columns);
            for (int column = 0; column < columns; column++)
                values.Add(SpreadsheetCellValue.NumberCell((row % 6 + column) % 13 == 0 ? 0 : (row % 6 + 1) * (column + 3) % 11 + 1));
            source.Rows.Add(values);
        }
        var options = new CorrespondenceAnalysisOptions { IncludePlots = false };
        var request = MultivariateWorkerContract.Prepare(source, options);
        var typed = MultivariateWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone())));
        var output = MultivariateWorkerContract.Compute(typed);
        Assert.IsTrue(output.Artifacts.OfType<OutputTableArtifact>().All(table => table.IsCompact));
        var operation = Guid.NewGuid().ToString("N");
        var receiptId = CompetingRiskResultPages.WorksheetReceiptId;
        var receipt = new OutputDiagnosticArtifact(receiptId, OutputDiagnosticSeverity.Warning, request.Workflow, operation, "execution");
        var withReceipt = new OutputDocument(output.Artifacts.Append(receipt));
        var pages = CompetingRiskResultPages.Encode(withReceipt, receiptId).Select(page => page.Document).ToArray();
        Assert.IsTrue(pages.Length > 250);
        Assert.IsTrue(pages.Length <= CompetingRiskResultPages.MaximumPages);
        var firstCount = Array.FindIndex(pages, page => CompetingRiskResultPages.ReadPage(page).Header.Id == "ca-counts");
        var (header, payload) = CompetingRiskResultPages.ReadPage(pages[firstCount]);
        Assert.AreEqual(CorrespondenceResultPages.Simple, header.Profile);
        Assert.AreEqual(rows + 2, header.Table!.Rows);
        Assert.AreEqual(columns + 1, header.Table.Columns);
        Assert.IsTrue(CompetingRiskResultPages.ReadPage(pages[firstCount + 1]).Header.Row > 0);
        var transferStarts = new List<int>();
        int verified = 0;
        var restored = await Read(null, request.ReportProfile, () => verified++, count =>
        {
            Assert.AreEqual(0, verified);
            transferStarts.Add(count);
        });
        CollectionAssert.AreEqual(new[] { pages.Length }, transferStarts);
        Assert.AreEqual(pages.Length, verified);
        var originalTables = output.Artifacts.OfType<OutputTableArtifact>().ToArray();
        var restoredTables = restored.Artifacts.OfType<OutputTableArtifact>().ToArray();
        CollectionAssert.AreEqual(originalTables.Select(table => table.Id).ToArray(), restoredTables.Select(table => table.Id).ToArray());
        for (int i = 0; i < originalTables.Length; i++)
        {
            var original = originalTables[i];
            var reconstructed = restoredTables[i];
            Assert.IsTrue(reconstructed.IsCompact);
            Assert.AreEqual(original.RowCount, reconstructed.RowCount);
            Assert.AreEqual(original.ColumnCount, reconstructed.ColumnCount);
            for (int row = 0; row < original.RowCount; row++)
                for (int column = 0; column < original.ColumnCount; column++)
                    Assert.AreEqual(original.ValueAt(row, column), reconstructed.ValueAt(row, column));
        }

        // A digest-valid payload still has to contain the exact finite typed position sequence.
        var body = Convert.FromBase64String(payload);
        body[0] = 255;
        await Assert.ThrowsExceptionAsync<FormatException>(() => Read(
            At(firstCount, header, Convert.ToBase64String(body)), request.ReportProfile));
        await Assert.ThrowsExceptionAsync<FormatException>(() => Read(
            At(firstCount, header with { Row = 1 }, payload), request.ReportProfile));
        await Assert.ThrowsExceptionAsync<FormatException>(() => Read(
            index => ValueTask.FromResult(index == firstCount + 1 ? pages[firstCount] : pages[index]), request.ReportProfile));
        await Assert.ThrowsExceptionAsync<FormatException>(() => Read(
            At(firstCount, header with { Run = Guid.NewGuid().ToString("N") }, payload), request.ReportProfile));
        var (firstHeader, firstPayload) = CompetingRiskResultPages.ReadPage(pages[0]);
        await Assert.ThrowsExceptionAsync<FormatException>(() => Read(
            At(0, firstHeader with { Id = "wrong-summary" }, firstPayload), request.ReportProfile,
            started: _ => Assert.Fail("Rejected first page must not start a transfer.")));
        await Assert.ThrowsExceptionAsync<FormatException>(() => Read(null, CorrespondenceResultPages.Indicator));
        await Assert.ThrowsExceptionAsync<TaskCanceledException>(() => Read(
            index => index == firstCount + 1 ? ValueTask.FromCanceled<string>(new CancellationToken(true)) : ValueTask.FromResult(pages[index]),
            request.ReportProfile));
        var recovered = await Read(null, request.ReportProfile);
        Assert.AreEqual(restoredTables[^1].ValueAt(2, 1),
            recovered.Artifacts.OfType<OutputTableArtifact>().Last().ValueAt(2, 1));

        Task<OutputDocument> Read(Func<int, ValueTask<string>>? fetch, string? profile, Action? progress = null, Action<int>? started = null) =>
            CompetingRiskResultPages.ReadAsync(pages.Length, fetch ?? (index => ValueTask.FromResult(pages[index])),
                receiptId, operation, verifiedProgress: progress, workflow: request.Workflow, reportProfile: profile,
                correspondenceTransferStarted: started);

        Func<int, ValueTask<string>> At(int changed, CompetingRiskPage replacement, string content) =>
            index => ValueTask.FromResult(index == changed
                ? CompetingRiskResultPages.WritePage(replacement with { Digest = CompetingRiskResultPages.PayloadDigest(content) }, content)
                : pages[index]);
    }

    [TestMethod]
    public void CompactCorrespondenceScalarWirePreservesExactTypesAndUnits()
    {
        const string text = "R\0\r\n\u2028\ud800";
        object?[] values = [null, 0, int.MinValue, long.MinValue, -0.0, false, true, text, ""];
        var original = new CorrespondenceCellBuffer(1, values.Length);
        foreach (var value in values) original.Append(value);
        original.Seal();

        // The literal is the v1 sequence: distinct tags, little-endian numeric
        // widths and UTF-16 code units, including a deliberately unpaired surrogate.
        var wire = Convert.FromHexString("00010000000001000000800200000000000000800300000000000000800405060600520000000D000A00282000D8060000");
        var encoded = CorrespondenceResultPages.EncodeCells(original, 0, values.Length, wire.Length);
        Assert.AreEqual(Convert.ToBase64String(wire), encoded);
        Assert.AreEqual(CompetingRiskResultPages.PayloadDigest(encoded), CompetingRiskResultPages.PayloadDigest(encoded.AsSpan()));

        var decoded = new CorrespondenceCellBuffer(1, values.Length);
        long remaining = CorrespondenceCellBuffer.MaximumBytes;
        CorrespondenceResultPages.DecodeCells(encoded, decoded, values.Length, ref remaining);
        decoded.Seal();
        for (int position = 0; position < values.Length; position++)
        {
            Assert.AreEqual(original.Tag(position), decoded.Tag(position));
            Assert.AreEqual(original.Read(position), decoded.Read(position));
        }
        Assert.AreEqual(long.MinValue, BitConverter.DoubleToInt64Bits((double)decoded.Read(4)));

        foreach (var malformed in new[] { wire[..^1], wire.Append((byte)0).ToArray() })
        {
            var sink = new CorrespondenceCellBuffer(1, values.Length);
            string payload = Convert.ToBase64String(malformed);
            Assert.ThrowsException<FormatException>(() => CorrespondenceResultPages.DecodeCells(payload, sink, values.Length, ref remaining));
        }
    }

    [TestMethod]
    public async Task CompactIndicatorPagesRetainFullCategoryAndIndicatorSections()
    {
        const int rows = 2500, levels = 200;
        var source = new SpreadsheetRangeData { Address = "B12:B2511", WorksheetName = "Data", RowCount = rows, ColumnCount = 1 };
        for (int row = 0; row < rows; row++)
            source.Rows.Add([SpreadsheetCellValue.TextCell("L" + (row % levels).ToString("000", System.Globalization.CultureInfo.InvariantCulture))]);
        var request = MultivariateWorkerContract.Prepare(source, new CorrespondenceAnalysisOptions { Multiple = true, IncludePlots = false });
        var input = MultivariateWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone())));
        var result = MultivariateWorkerContract.Compute(input);
        var operation = Guid.NewGuid().ToString("N");
        var receiptId = CompetingRiskResultPages.WorksheetReceiptId;
        var receipt = new OutputDiagnosticArtifact(receiptId, OutputDiagnosticSeverity.Warning, request.Workflow, operation, "execution");
        var pages = CompetingRiskResultPages.Encode(new OutputDocument(result.Artifacts.Append(receipt)), receiptId)
            .Select(page => page.Document).ToArray();
        var output = await CompetingRiskResultPages.ReadAsync(pages.Length, index => ValueTask.FromResult(pages[index]),
            receiptId, operation, workflow: request.Workflow, reportProfile: request.ReportProfile);
        var tables = output.Artifacts.OfType<OutputTableArtifact>().ToDictionary(table => table.Id, StringComparer.Ordinal);
        Assert.AreEqual(206, tables.Count);
        Assert.AreEqual(834967L, tables.Values.Sum(table => (long)table.RowCount * table.ColumnCount));
        var indicator = tables["mca-indicator"];
        Assert.AreEqual(2503, indicator.RowCount);
        Assert.AreEqual(203, indicator.ColumnCount);
        Assert.AreEqual(12, indicator.ValueAt(3, 1));
        Assert.AreEqual(2511, indicator.ValueAt(2502, 1));
        Assert.AreEqual("L099", indicator.ValueAt(2502, 2));
        Assert.AreEqual(1, indicator.ValueAt(2502, 102));
        Assert.AreEqual(0, indicator.ValueAt(2502, 202));
        Assert.AreEqual(200, tables.Keys.Count(id => id.StartsWith("mca-category-axis-", StringComparison.Ordinal)));
        var summary = tables["mca-summary"];
        var resolved = Enumerable.Range(0, summary.RowCount).Single(row => Equals(summary.ValueAt(row, 0), "Resolved axes"));
        Assert.AreEqual(199, summary.ValueAt(resolved, 1));
        Assert.AreEqual("Unavailable", tables["mca-category-axis-200"].ValueAt(2, 4));
    }

    [DataTestMethod]
    [DataRow(1999)]
    [DataRow(2000)]
    public async Task FullSizeSimpleCorrespondenceRetainsTransportAndChartDependencies(int rows)
    {
        const int columns = 250;
        var clock = System.Diagnostics.Stopwatch.StartNew();
        var source = new SpreadsheetRangeData
        {
            WorkbookName = "Office correspondence",
            WorksheetName = "Data",
            Address = $"B12:{SpreadsheetRangeAddress.ColumnLetters(columns + 1)}{rows + 11}",
            RowCount = rows, ColumnCount = columns
        };
        for (int row = 0; row < rows; row++)
        {
            var values = new List<SpreadsheetCellValue>(columns);
            for (int column = 0; column < columns; column++)
            {
                var cell = SpreadsheetCellValue.NumberCell((row % 6 + column) % 13 == 0 ? 0 : (row % 6 + 1) * (column + 3) % 11 + 1);
                cell.NumberFormat = CorrespondenceSnapshotBudget.General;
                values.Add(cell);
            }
            source.Rows.Add(values);
        }
        var request = MultivariateWorkerContract.Prepare(source, new CorrespondenceAnalysisOptions());
        var input = MultivariateWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone())));
        var result = MultivariateWorkerContract.Compute(input);
        var operation = Guid.NewGuid().ToString("N");
        var receiptId = CompetingRiskResultPages.WorksheetReceiptId;
        var receipt = new OutputDiagnosticArtifact(receiptId, OutputDiagnosticSeverity.Warning, request.Workflow, operation, "execution");
        var pages = CompetingRiskResultPages.Encode(new OutputDocument(result.Artifacts.Append(receipt)), receiptId)
            .Select(page => page.Document).ToArray();
        var output = await CompetingRiskResultPages.ReadAsync(pages.Length, index => ValueTask.FromResult(pages[index]),
            receiptId, operation, workflow: request.Workflow, reportProfile: request.ReportProfile);
        var tables = output.Artifacts.OfType<OutputTableArtifact>().ToDictionary(table => table.Id, StringComparer.Ordinal);
        Assert.IsTrue(tables["ca-counts"].IsCompact);
        Assert.AreEqual((rows + 2, 251), (tables["ca-counts"].RowCount, tables["ca-counts"].ColumnCount));
        var target = new SpreadsheetOutputTarget { WorksheetName = "Review", StartRow = 1, StartColumn = 1 };
        var bundle = WorksheetOutputPrefix.CreateCorrespondenceChartWindow(output, target, 100000, "ca-map");
        Assert.IsTrue(bundle.Document.Artifacts.OfType<OutputTableArtifact>().Count() == 4);
        var fullMap = output.Artifacts.OfType<OutputPlotArtifact>().Single(plot => plot.Id == "ca-map");
        Assert.IsTrue(fullMap.Data.Available);
        Assert.AreEqual(4, fullMap.Data.PreparedXY.Dependencies.Count);
        Assert.IsTrue(fullMap.Data.PreparedXY.Dependencies.All(bundle.Covers));
        using var process = System.Diagnostics.Process.GetCurrentProcess();
        Console.WriteLine($"Simple CA rows={rows}, columns={columns}, stored tables={tables.Count}, " +
            $"logical positions={tables.Values.Sum(table => (long)table.RowCount * table.ColumnCount)}, pages={pages.Length}, " +
            $"transport characters={pages.Sum(page => (long)page.Length)}, " +
            $"retained table bytes estimate={tables.Values.Sum(table => table.CompactCells.Bytes)}, " +
            $"test process peak working set={process.PeakWorkingSet64}, elapsed milliseconds={clock.ElapsedMilliseconds}.");
    }

    [DataTestMethod]
    [DataRow(255)]
    [DataRow(256)]
    public void LargeMultiVariableBurtKeepsOrdinaryPreparedReportGuard(int levels)
    {
        var source = new SpreadsheetRangeData { Address = "B12:D111", WorksheetName = "Data", RowCount = 100, ColumnCount = 3 };
        for (int row = 0; row < source.RowCount; row++)
            source.Rows.Add([SpreadsheetCellValue.TextCell("Alpha " + row), SpreadsheetCellValue.TextCell("Beta " + row),
                SpreadsheetCellValue.TextCell("Gamma " + row % (levels - 200))]);
        var request = MultivariateWorkerContract.Prepare(source, new CorrespondenceAnalysisOptions { Multiple = true, IncludePlots = false });
        Assert.IsNull(request.ReportProfile);
        var input = MultivariateWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone())));
        var result = MultivariateWorkerContract.Compute(input);
        Assert.AreEqual("multivariate.report-capacity", ((OutputDiagnosticArtifact)result.Artifacts.Single()).Code);
    }

    [DataTestMethod]
    [DataRow("en-US", false, "One retained factor. Rotation bypassed.")]
    [DataRow("sk-SK", true, "Jeden ponechaný faktor. Rotácia sa nevykonala.")]
    public async Task FactorDiagnosticsAndRotationAvailabilitySurviveWorkerAndWorksheetPlan(
        string locale, bool duplicate, string rotationText)
    {
        var source = MixedChartPublicationTests.Worksheet(12, 3,
            [
                ["Reading", "Reading", "Third"],
                [-1, -1, -1], [-1, -1, 1], [-1, 1, -1], [-1, 1, 1],
                [1, -1, -1], [1, -1, 1], [1, 1, -1], [1, 1, 1], [0, 0, 0]
            ]);
        if (duplicate)
            for (var row = 1; row < source.Rows.Count; row++)
                source.Rows[row][1] = SpreadsheetCellValue.NumberCell(source.Rows[row][0].NumberValue);
        var options = new FactorInputAnalysisOptions
        {
            Model = new() { Extraction = FactorAnalysisExtractionMethod.PrincipalComponents,
                RetentionValue = 1, Rotation = FactorAnalysisRotationMethod.Promax,
                Scores = FactorAnalysisScoreMethod.Regression }
        };
        var request = MultivariateWorkerContract.Prepare(source, options);
        var decoded = MultivariateWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(
            Encoding.UTF8.GetBytes(request.EncodeStandalone())));
        var document = MultivariateWorkerContract.Compute(decoded);
        const string operation = "33333333333333333333333333333333";
        const string receiptId = CompetingRiskResultPages.WorksheetReceiptId;
        var workflow = request.Workflow;
        using var pages = new WorksheetResultPageCursor(CompetingRiskResultPages.Encode(new OutputDocument(
            document.Artifacts.Append(new OutputDiagnosticArtifact(receiptId, OutputDiagnosticSeverity.Warning,
                workflow, operation, "execution"))), receiptId));
        var result = await CompetingRiskResultPages.ReadAsync(pages.Count, i => ValueTask.FromResult(pages.Take(i)),
            receiptId, operation, workflow: workflow);
        Assert.IsTrue(pages.IsClosed);
        var status = result.Artifacts.OfType<OutputTableArtifact>().Single(a => a.Id == FactorReport.StatusTableId).Model.Values;
        var rotation = Enumerable.Range(0, status.GetLength(0)).Single(row => Equals(status[row, 0], "Rotation termination"));
        Assert.AreEqual("ONE_FACTOR", status[rotation, 1]);
        var warningCode = duplicate ? "factor.diagnostics-correlation-singular" : "factor.diagnostics-kmo-msa-denominator";
        var warning = result.Artifacts.OfType<OutputDiagnosticArtifact>().Single(a => a.Code == warningCode);
        using var preferences = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage
        {
            Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false
        }));
        using var strings = new OfficeStrings(new OfficePreferenceTests.Browser(locale), preferences);
        await strings.InitializeAsync();
        Assert.AreEqual(rotationText, strings.FactorTermination((string)status[rotation, 1]));
        var diagnosticMessage = strings.InputIssueMessage(warning.Code, warning.Message);
        StringAssert.Contains(diagnosticMessage, duplicate ? "singulárna" : "denominators are zero");

        var (_, wire, prefix) = MixedChartPublicationTests.Output(result);
        Assert.IsNull(prefix.FirstOmittedTable);
        var diagnostics = wire.Tables.Single(t => t.ArtifactId == "factor-factorability");
        OfficeOutputValue Cell(string name)
        {
            var row = diagnostics.Cells.Single(c => c.Column == 0 && c.Value.TextValue == name).Row;
            return diagnostics.Cells.Single(c => c.Row == row && c.Column == 1).Value;
        }
        Assert.AreEqual(duplicate ? 0d : 1d, Cell("Determinant of correlation matrix").NumberValue!.Value, 1e-14);
        Assert.AreEqual("blank", Cell("Overall KMO").Kind);
        if (duplicate)
        {
            Assert.AreEqual("blank", Cell("Bartlett Chi-square").Kind);
            Assert.AreEqual("blank", Cell("Bartlett p-value").Kind);
        }
        else
        {
            Assert.AreEqual("number", Cell("Bartlett Chi-square").Kind);
            Assert.AreEqual(0d, Cell("Bartlett Chi-square").NumberValue);
            Assert.AreEqual(1d, Cell("Bartlett p-value").NumberValue);
        }
        Assert.AreEqual(3d, Cell("Bartlett df").NumberValue);
        var data = wire.Tables.Single(t => t.ArtifactId == FactorReport.DataTableId);
        Assert.AreEqual(21d, data.Cells.Single(c => c.Row == 10 && c.Column == 0).Value.NumberValue);
        var numericZero = data.Cells.Single(c => c.Row == 10 && c.Column == 1).Value;
        Assert.AreEqual("number", numericZero.Kind);
        Assert.AreEqual(0d, numericZero.NumberValue);
        if (duplicate)
        {
            double NumberAt(string id, int row, int column) =>
                wire.Tables.Single(t => t.ArtifactId == id).Cells.Single(c => c.Row == row && c.Column == column)
                    .Value.NumberValue!.Value;
            var coefficientTable = wire.Tables.Single(t => t.ArtifactId == FactorReport.CoefficientsTableId);
            Assert.AreEqual("Reading", coefficientTable.Cells.Single(c => c.Row == 2 && c.Column == 0).Value.TextValue);
            Assert.AreEqual("Reading", coefficientTable.Cells.Single(c => c.Row == 3 && c.Column == 0).Value.TextValue);
            var loading = NumberAt(FactorReport.PatternTableId, 2, 1);
            var sign = Math.Sign(loading);
            var weights = Enumerable.Range(2, 3).Select(row => NumberAt(FactorReport.CoefficientsTableId, row, 1)).ToArray();
            var scores = Enumerable.Range(2, 9).Select(row => NumberAt(FactorReport.ScoresTableId, row, 1)).ToArray();
            var rank = Enumerable.Range(0, status.GetLength(0))
                .Single(row => Equals(status[row, 0], "Effective rank of working matrix"));
            Console.WriteLine($"rank={status[rank, 1]}; loading={loading:R}; weights=[{string.Join(", ", weights)}]; scores=[{string.Join(", ", scores)}]");
            const double tolerance = 2e-12;
            Assert.AreEqual(1d, sign * loading, tolerance);
            Assert.AreEqual(loading, weights[0] + weights[1], tolerance, "Original equation residual");
            Assert.AreEqual(2, Convert.ToInt32(status[rank, 1]));
            Assert.AreEqual(weights[0], weights[1], tolerance, "Zero coefficient component in the duplicate-column null space");
            Assert.AreEqual(sign * .5, weights[0], tolerance);
            Assert.AreEqual(0d, weights[2], tolerance);
            for (int i = 0; i < scores.Length; i++)
            {
                Assert.AreEqual(13d + i, NumberAt(FactorReport.ScoresTableId, 2 + i, 0));
                Assert.AreEqual(sign * (i < 4 ? -1d : i < 8 ? 1d : 0d), scores[i], tolerance);
            }
            Assert.AreEqual(1d, scores.Sum(score => score * score) / 8d, tolerance);
            Assert.AreEqual(0d, scores[^1]);
        }
    }

    [TestMethod]
    public void FactorCovarianceRegressionPreservesMinimumNormWithPermutedDuplicateHeadings()
    {
        var source = MixedChartPublicationTests.Worksheet(12, 3,
            [
                ["Reading", "Reading", "Third"],
                [-1, -2, -1], [-1, -2, 1], [-1, -2, -1], [-1, -2, 1], [1, 0, 1],
                [1, 2, -1], [1, 2, 1], [1, 2, -1], [1, 2, 1], [0, 0, 0]
            ]);
        source.Rows[5][1] = SpreadsheetCellValue.BlankCell();
        var options = new FactorInputAnalysisOptions
        {
            Variables = [2, 1, 0],
            Model = new() { Extraction = FactorAnalysisExtractionMethod.PrincipalComponents,
                MatrixType = FactorAnalysisMatrixType.Covariance, RetentionValue = 1,
                Rotation = FactorAnalysisRotationMethod.None, Scores = FactorAnalysisScoreMethod.Regression,
                Missing = FactorAnalysisMissingValuePolicy.ListwiseDeletion }
        };
        var request = MultivariateWorkerContract.Prepare(source, options);
        var document = MultivariateWorkerContract.Compute(MultivariateWorkerContract.DecodeFragments(
            new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone()))));
        var (_, wire, prefix) = MixedChartPublicationTests.Output(document);
        Assert.IsNull(prefix.FirstOmittedTable);
        OfficeOutputValue Cell(string id, int row, int column) =>
            wire.Tables.Single(t => t.ArtifactId == id).Cells.Single(c => c.Row == row && c.Column == column).Value;
        var rankRow = wire.Tables.Single(t => t.ArtifactId == FactorReport.StatusTableId).Cells
            .Single(c => c.Column == 0 && c.Value.TextValue == "Effective rank of working matrix").Row;
        Assert.AreEqual(2d, Cell(FactorReport.StatusTableId, rankRow, 1).NumberValue);
        const double tolerance = 2e-12;
        var sign = Math.Sign(Cell(FactorReport.PatternTableId, 4, 1).NumberValue!.Value);
        Assert.AreEqual(1d, sign * Cell(FactorReport.PatternTableId, 4, 1).NumberValue!.Value, tolerance);
        string[] labels = ["Third", "Reading", "Reading"];
        double[] expectedWeights = [0, .4, .2];
        for (int i = 0; i < labels.Length; i++)
        {
            Assert.AreEqual(labels[i], Cell(FactorReport.CoefficientsTableId, 2 + i, 0).TextValue);
            Assert.AreEqual(expectedWeights[i], sign * Cell(FactorReport.CoefficientsTableId, 2 + i, 1).NumberValue!.Value, tolerance);
        }
        for (int i = 0; i < 9; i++)
        {
            Assert.AreEqual(13d + i + (i >= 4 ? 1 : 0), Cell(FactorReport.ScoresTableId, 2 + i, 0).NumberValue);
            var score = Cell(FactorReport.ScoresTableId, 2 + i, 1);
            Assert.AreEqual("number", score.Kind);
            Assert.AreEqual(i < 4 ? -1d : i < 8 ? 1d : 0d, sign * score.NumberValue!.Value, tolerance);
        }
        Assert.AreEqual(0d, Cell(FactorReport.ScoresTableId, 10, 1).NumberValue);
        Assert.AreEqual(17d, Cell(FactorReport.DataTableId, 6, 0).NumberValue);
        Assert.AreEqual("blank", Cell(FactorReport.DataTableId, 6, 2).Kind);
    }

    [DataTestMethod]
    [DataRow("en-US", FactorAnalysisScoreMethod.Regression, "outside the resolved range")]
    [DataRow("sk-SK", FactorAnalysisScoreMethod.Regression, "mimo numericky určiteľného obrazu")]
    [DataRow("en-US", FactorAnalysisScoreMethod.Bartlett, "")]
    [DataRow("sk-SK", FactorAnalysisScoreMethod.Bartlett, "")]
    [DataRow("en-US", FactorAnalysisScoreMethod.None, "")]
    [DataRow("sk-SK", FactorAnalysisScoreMethod.None, "")]
    public async Task FactorRegressionRefusalPreservesFitAndLocalizedWholeSectionAvailability(
        string locale, FactorAnalysisScoreMethod scoreMethod, string expectedMessage)
    {
        var source = FactorRankSource(independentFourth: false);
        var options = new FactorInputAnalysisOptions
        {
            Model = new() { Extraction = FactorAnalysisExtractionMethod.PrincipalAxis, RetentionValue = 1,
                Rotation = FactorAnalysisRotationMethod.None, Scores = scoreMethod,
                Communality = FactorAnalysisCommunalityInitialization.One }
        };
        var fit = FactorApplicationService.Run(source, options).Fit;
        var numericalRank = typeof(FactorAnalysis).GetProperty("NumericalRank",
            System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!;
        var request = MultivariateWorkerContract.Prepare(source, options);
        var document = MultivariateWorkerContract.Compute(MultivariateWorkerContract.DecodeFragments(
            new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone()))));
        const string operation = "55555555555555555555555555555555";
        const string receiptId = CompetingRiskResultPages.WorksheetReceiptId;
        using var pages = new WorksheetResultPageCursor(CompetingRiskResultPages.Encode(new OutputDocument(
            document.Artifacts.Append(new OutputDiagnosticArtifact(receiptId, OutputDiagnosticSeverity.Warning,
                request.Workflow, operation, "execution"))), receiptId));
        var result = await CompetingRiskResultPages.ReadAsync(pages.Count, i => ValueTask.FromResult(pages.Take(i)),
            receiptId, operation, workflow: request.Workflow);
        Assert.IsTrue(pages.IsClosed);
        var statusTable = result.Artifacts.OfType<OutputTableArtifact>().SingleOrDefault(a => a.Id == FactorReport.StatusTableId);
        Assert.IsNotNull(statusTable, string.Join("; ", result.Artifacts.OfType<OutputDiagnosticArtifact>()
            .Select(diagnostic => $"{diagnostic.Code}: {diagnostic.Message}")));
        var status = statusTable.Model.Values;
        var scoreStatus = Enumerable.Range(0, status.GetLength(0)).Single(row => Equals(status[row, 0], "Scores"));
        var rank = Enumerable.Range(0, status.GetLength(0)).Single(row => Equals(status[row, 0], "Effective rank of working matrix"));
        var diagnostics = result.Artifacts.OfType<OutputDiagnosticArtifact>().ToArray();
        Console.WriteLine($"score={scoreMethod}; initial spectrum=[{string.Join(", ", fit.InitialEigenvalues.Select(x => x.ToString("R")))}]; " +
            $"model rank={numericalRank.GetValue(fit)}; reported rank={status[rank, 1]}; factors={fit.NumberOfFactors}; " +
            $"converged={fit.ExtractionConverged}; score status={status[scoreStatus, 1]}; diagnostics=[{string.Join(", ", diagnostics.Select(a => a.Code))}]");
        using var preferences = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage
        {
            Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false
        }));
        using var strings = new OfficeStrings(new OfficePreferenceTests.Browser(locale), preferences);
        await strings.InitializeAsync();
        var rankWarning = diagnostics.Single(a => a.Code == "factor.initial-spectrum-rank");
        StringAssert.Contains(strings.InputIssueMessage(rankWarning.Code, rankWarning.Message),
            locale == "sk-SK" ? "hranicou zaokrúhľovania" : "roundoff floor");
        Assert.IsTrue(diagnostics.Any(a => a.Code == "factor.rank-deficient"));
        Assert.IsFalse(diagnostics.Any(a => a.Code == "factor.regression-score-rank"));
        var (_, wire, prefix) = MixedChartPublicationTests.Output(result);
        Assert.IsNull(prefix.FirstOmittedTable);
        var pattern = wire.Tables.Single(t => t.ArtifactId == FactorReport.PatternTableId);
        double Load(int row) => pattern.Cells.Single(c => c.Row == row && c.Column == 1).Value.NumberValue!.Value;
        var rangeResidual = Load(4) - (Load(2) + Load(3)) / Math.Sqrt(2);
        Console.WriteLine($"range residual={rangeResidual:R}; score sections={wire.Tables.Count(t =>
            t.ArtifactId is FactorReport.CoefficientsTableId or FactorReport.ScoresTableId)}");
        Assert.AreEqual(0.2188161994, Math.Abs(rangeResidual), 2e-8);
        Assert.AreEqual(1, fit.NumberOfFactors);
        Assert.AreEqual(scoreMethod switch
        {
            FactorAnalysisScoreMethod.None => "Not requested",
            FactorAnalysisScoreMethod.Bartlett => "Available",
            _ => "Unavailable"
        }, status[scoreStatus, 1]);
        if (scoreMethod == FactorAnalysisScoreMethod.Regression)
        {
            var warning = diagnostics.Single(a => a.Code == "factor.regression-scores-rhs");
            StringAssert.Contains(strings.InputIssueMessage(warning.Code, warning.Message), expectedMessage);
        }
        else
            Assert.IsFalse(diagnostics.Any(a => a.Code.StartsWith("factor.regression-scores-", StringComparison.Ordinal)));
        Assert.AreEqual(scoreMethod == FactorAnalysisScoreMethod.Bartlett ? 2 : 0,
            wire.Tables.Count(t => t.ArtifactId is FactorReport.CoefficientsTableId or FactorReport.ScoresTableId));
        Assert.IsTrue(wire.Tables.Any(t => t.ArtifactId == "factor-factorability"));
        var rankCells = wire.Tables.Single(t => t.ArtifactId == FactorReport.StatusTableId).Cells;
        var rankRow = rankCells.Single(c => c.Column == 0 && c.Value.TextValue == "Effective rank of working matrix").Row;
        Assert.AreEqual(3d, rankCells.Single(c => c.Row == rankRow && c.Column == 1).Value.NumberValue);
        var factorability = wire.Tables.Single(t => t.ArtifactId == "factor-factorability").Cells;
        var chiRow = factorability.Single(c => c.Column == 0 && c.Value.TextValue == "Bartlett Chi-square").Row;
        Assert.AreEqual("blank", factorability.Single(c => c.Row == chiRow && c.Column == 1).Value.Kind);
        Assert.AreEqual(3, Convert.ToInt32(status[rank, 1]), "Worksheet report must use the matrix rank for every score method.");
        Assert.AreEqual(3, Convert.ToInt32(numericalRank.GetValue(fit)), "Model rank must also be qualified.");
    }

    [TestMethod]
    public async Task FactorWorkerRefusesOverRankWithoutPublishingAndRecovers()
    {
        var deficient = FactorRankSource(independentFourth: false);
        var independent = FactorRankSource(independentFourth: true);
        using var preferences = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage
        {
            Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false
        }));
        using var en = new OfficeStrings(new OfficePreferenceTests.Browser("en-US"), preferences);
        using var sk = new OfficeStrings(new OfficePreferenceTests.Browser("sk-SK"), preferences);
        await en.InitializeAsync();
        await sk.InitializeAsync();
        foreach (var method in new[] { FactorAnalysisScoreMethod.Regression, FactorAnalysisScoreMethod.Bartlett, FactorAnalysisScoreMethod.None })
        {
            OutputDocument Run(SpreadsheetRangeData source, int count)
            {
                var request = MultivariateWorkerContract.Prepare(source, new FactorInputAnalysisOptions
                {
                    Model = new() { Extraction = FactorAnalysisExtractionMethod.PrincipalComponents,
                        RetentionValue = count, Rotation = FactorAnalysisRotationMethod.None, Scores = method }
                });
                return MultivariateWorkerContract.Compute(MultivariateWorkerContract.DecodeFragments(
                    new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone()))));
            }
            static int Measure(OutputDocument document, string name)
            {
                var status = document.Artifacts.OfType<OutputTableArtifact>().Single(a => a.Id == FactorReport.StatusTableId).Model.Values;
                var row = Enumerable.Range(0, status.GetLength(0)).Single(i => Equals(status[i, 0], name));
                return Convert.ToInt32(status[row, 1]);
            }
            var three = Run(deficient, 3);
            Assert.AreEqual(3, Measure(three, "Effective rank of working matrix"));
            Assert.AreEqual(3, Measure(three, "Factors fitted"));
            var refused = Run(deficient, 4);
            Assert.IsFalse(refused.Artifacts.OfType<OutputTableArtifact>().Any());
            var fault = refused.Artifacts.OfType<OutputDiagnosticArtifact>().Single();
            Assert.AreEqual(OutputDiagnosticSeverity.Fault, fault.Severity);
            Assert.AreEqual("FactorIssueRetentionRank", fault.Code);
            StringAssert.Contains(fault.Message, "Selected: 4. Rank: 3.");
            StringAssert.Contains(en.InputIssueMessage(fault.Code, fault.Message), "exceed the numerical rank");
            StringAssert.Contains(sk.InputIssueMessage(fault.Code, fault.Message), "presahuje numerickú hodnosť");
            var recovered = Run(independent, 4);
            Assert.AreEqual(4, Measure(recovered, "Effective rank of working matrix"));
            Assert.AreEqual(4, Measure(recovered, "Factors fitted"));
            Assert.AreEqual(3, Measure(three, "Factors fitted"));
        }
    }

    [TestMethod]
    public void FactorWorkerPublishesCumulativeEndpointInBothVariableOrders()
    {
        var source = FactorRankSource(independentFourth: false);
        foreach (var order in new[] { new[] { 0, 1, 2, 3 }, new[] { 1, 2, 0, 3 } })
        {
            var request = MultivariateWorkerContract.Prepare(source, new FactorInputAnalysisOptions
            {
                Variables = order,
                Model = new() { Extraction = FactorAnalysisExtractionMethod.PrincipalComponents,
                    Retention = FactorAnalysisRetentionMethod.Variance, RetentionValue = 100d,
                    Rotation = FactorAnalysisRotationMethod.None, Scores = FactorAnalysisScoreMethod.Regression }
            });
            var decoded = MultivariateWorkerContract.DecodeFragments(
                new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone())));
            var result = MultivariateWorkerContract.Compute(decoded);
            Assert.IsFalse(result.Artifacts.OfType<OutputDiagnosticArtifact>().Any(a => a.Severity == OutputDiagnosticSeverity.Fault));
            var (_, wire, prefix) = MixedChartPublicationTests.Output(result);
            Assert.IsNull(prefix.FirstOmittedTable);
            OfficeOutputValue Cell(string table, int row, int column) =>
                wire.Tables.Single(t => t.ArtifactId == table).Cells.Single(c => c.Row == row && c.Column == column).Value;
            double Measure(string name)
            {
                var row = wire.Tables.Single(t => t.ArtifactId == FactorReport.StatusTableId).Cells
                    .Single(c => c.Column == 0 && c.Value.TextValue == name).Row;
                return Cell(FactorReport.StatusTableId, row, 1).NumberValue!.Value;
            }
            Assert.AreEqual(100d, Measure("Requested count or cutoff"));
            Assert.AreEqual(3d, Measure("Count selected by rule"));
            Assert.AreEqual(3d, Measure("Factors fitted"));
            Assert.AreEqual(3d, Measure("Effective rank of working matrix"));
            for (int i = 0; i < order.Length; i++)
                Assert.AreEqual($"X{order[i] + 1}", Cell(FactorReport.PatternTableId, i + 2, 0).TextValue);
            double[] expected = [2.40680325, 1.26465829, .32853846, 0];
            for (int i = 0; i < expected.Length; i++)
                Assert.AreEqual(expected[i], Cell(FactorReport.VarianceTableId, i + 2, 1).NumberValue!.Value, 5e-7);
            Assert.AreEqual("blank", Cell(FactorReport.VarianceTableId, 5, 4).Kind);
            Assert.AreEqual(20d, Cell(FactorReport.ScoresTableId, 9, 0).NumberValue);
        }
    }

    private static SpreadsheetRangeData FactorRankSource(bool independentFourth)
    {
        var rows = new List<object[]> { new object[] { "X1", "X2", "X3", "X4" } };
        for (int i = 0; i < 8; i++)
        {
            double a = (i & 4) == 0 ? -1 : 1, b = (i & 2) == 0 ? -1 : 1, c = (i & 1) == 0 ? -1 : 1;
            rows.Add([a, b, a + b + (independentFourth ? a * b : 0), a + c]);
        }
        return MixedChartPublicationTests.Worksheet(12, 3, rows.ToArray());
    }

    [TestMethod]
    public async Task FactorWorkerRevalidatesTypedInputsAndRejectsCancelledAndStaleResultPages()
    {
        const string operation = "11111111111111111111111111111111";
        const string retry = "22222222222222222222222222222222";
        const string receiptId = CompetingRiskResultPages.WorksheetReceiptId;
        const string workflow = MultivariateWorkerContract.Workflow;
        var source = MixedChartPublicationTests.Worksheet(12, 3,
            [["Duplicate", "Duplicate"], [0, 8], [1, 7], [2, 0], [3, 5], [4, 4]]);
        source.WorkbookName = "Factor reference.xlsx";
        source.Rows[3][1] = SpreadsheetCellValue.BlankCell();
        var options = new FactorInputAnalysisOptions
        {
            Variables = [1, 0], RequestedRows = 10, RequestedColumns = 2,
            Model = new() { Extraction = FactorAnalysisExtractionMethod.PrincipalComponents,
                RetentionValue = 1, Rotation = FactorAnalysisRotationMethod.None,
                Missing = FactorAnalysisMissingValuePolicy.ListwiseDeletion }
        };
        var request = MultivariateWorkerContract.Prepare(source, options);
        options.Model.Extraction = FactorAnalysisExtractionMethod.Image;
        options.Variables[0] = 0;
        using var buffer = new MemoryStream();
        await request.SendAsync((page, _) =>
        {
            buffer.Write(Convert.FromBase64String(page));
            return Task.CompletedTask;
        }, default);
        var decoded = MultivariateWorkerContract.DecodeFragments(new(buffer.ToArray()));
        CollectionAssert.AreEqual(new[] { 1, 0 }, decoded.Factor!.Variables);
        Assert.AreEqual(FactorAnalysisExtractionMethod.PrincipalComponents, decoded.Factor.Model.Extraction);
        Assert.AreEqual(10, decoded.Factor.RequestedRows);
        Assert.ThrowsException<OperationCanceledException>(() => MultivariateWorkerContract.Compute(decoded, new(true)));
        var document = MultivariateWorkerContract.Compute(decoded);
        Assert.IsFalse(document.Artifacts.OfType<OutputDiagnosticArtifact>().Any(a => a.Severity == OutputDiagnosticSeverity.Fault));
        var bad = MultivariateWorkerContract.DecodeFragments(new(buffer.ToArray()));
        bad.First.Rows[3][1] = SpreadsheetCellValue.TextCell("invalid");
        var failed = MultivariateWorkerContract.Compute(bad);
        Assert.IsFalse(failed.Artifacts.OfType<OutputTableArtifact>().Any());
        Assert.AreEqual("FactorIssueNumeric", failed.Artifacts.OfType<OutputDiagnosticArtifact>().Single().Code);

        WorksheetResultPageCursor Start(string id) => new(CompetingRiskResultPages.Encode(new OutputDocument(
            document.Artifacts.Append(new OutputDiagnosticArtifact(receiptId, OutputDiagnosticSeverity.Warning,
                workflow, id, "execution"))), receiptId));
        using var abandoned = Start(operation);
        using var cancelled = new CancellationTokenSource();
        await Assert.ThrowsExceptionAsync<OperationCanceledException>(() => CompetingRiskResultPages.ReadAsync(
            abandoned.Count, index =>
            {
                cancelled.Token.ThrowIfCancellationRequested();
                var page = abandoned.Take(index);
                cancelled.Cancel();
                return ValueTask.FromResult(page);
            }, receiptId, operation, workflow: workflow));
        abandoned.Dispose();
        Assert.IsTrue(abandoned.IsClosed);
        using var stale = Start(operation);
        await Assert.ThrowsExceptionAsync<FormatException>(() => CompetingRiskResultPages.ReadAsync(stale.Count,
            index => ValueTask.FromResult(stale.Take(index)), receiptId, retry, workflow: workflow));
        using var fresh = Start(retry);
        var retained = await CompetingRiskResultPages.ReadAsync(fresh.Count, index => ValueTask.FromResult(fresh.Take(index)),
            receiptId, retry, workflow: workflow);
        Assert.IsTrue(fresh.IsClosed);
        var values = retained.Artifacts.OfType<OutputTableArtifact>().Single(a => a.Id == FactorReport.DataTableId).Model.Values;
        CollectionAssert.AreEqual(new[] { 13, 14, 15, 16, 17 },
            Enumerable.Range(2, 5).Select(i => Convert.ToInt32(values[i, 0])).ToArray());
        Assert.AreEqual("Duplicate", values[1, 1]);
        Assert.AreEqual("Duplicate", values[1, 2]);
        Assert.AreEqual(8d, values[2, 1]);
        Assert.AreEqual(0d, values[2, 2]);
        Assert.IsNull(values[4, 1]);
        Assert.IsTrue(retained.Artifacts.Any(a => a.Id == FactorReport.ScoresTableId));
    }

    [TestMethod]
    public void MultivariateNumericTokensPreserveBitsAcrossContiguousSplitAndEscapedWire()
    {
        var source = new SpreadsheetRangeData
        {
            RowCount = 1, ColumnCount = 3,
            Rows = [[SpreadsheetCellValue.NumberCell(-0d), SpreadsheetCellValue.NumberCell(double.Epsilon),
                SpreadsheetCellValue.NumberCell(-double.MaxValue)]]
        };
        var request = MultivariateWorkerContract.Prepare(source, new PcaAnalysisOptions { Header = SpreadsheetHeaderMode.None });
        var json = request.EncodeStandalone();
        const string negativeZero = "8000000000000000";
        int split = json.IndexOf(negativeZero, StringComparison.Ordinal) + 8;
        Assert.IsTrue(split >= 8);
        var bytes = Encoding.UTF8.GetBytes(json);
        var first = new WireSegment(bytes.AsMemory(0, split));
        var last = first.Append(bytes.AsMemory(split));
        var escaped = json.Replace(negativeZero, "\\u0038000000000000000", StringComparison.Ordinal);
        Assert.AreNotEqual(json, escaped);
        var views = new[]
        {
            new ReadOnlySequence<byte>(bytes),
            new ReadOnlySequence<byte>(first, 0, last, last.Memory.Length),
            new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(escaped))
        };
        foreach (var view in views)
        {
            var decoded = MultivariateWorkerContract.DecodeFragments(view);
            CollectionAssert.AreEqual(new[] { long.MinValue, 1L, unchecked((long)0xffefffffffffffffUL) },
                decoded.First.Rows[0].Select(cell => BitConverter.DoubleToInt64Bits(cell.NumberValue)).ToArray());
        }
        var broken = json.Replace(negativeZero, "800000000000000g", StringComparison.Ordinal);
        Assert.ThrowsException<JsonException>(() => MultivariateWorkerContract.DecodeFragments(
            new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(broken))));
    }

    [TestMethod]
    public void MultivariateFragmentStreamPreservesTypedRowsAndStrictJson()
    {
        var formatted = SpreadsheetCellValue.NumberCell(-0d);
        formatted.NumberFormat = "[$-sk-SK] #,##0.000";
        var source = new SpreadsheetRangeData
        {
            RowCount = 2, ColumnCount = 3, StartRow = 12, StartColumn = 2,
            WorksheetName = "M\u00e1ria's \u017e", Address = "B12:D13", WorkbookName = "Source.xlsx",
            Rows = [
                [formatted, SpreadsheetCellValue.TextCell("\u017d\ud800"), SpreadsheetCellValue.BlankCell()],
                [SpreadsheetCellValue.NumberCell(double.Epsilon), SpreadsheetCellValue.BooleanCell(true),
                    SpreadsheetCellValue.ErrorCell("#N/A", "NativeError")]
            ]
        };
        var json = MultivariateWorkerContract.Prepare(source, new PcaAnalysisOptions
            { Header = SpreadsheetHeaderMode.None }).EncodeStandalone();
        var withoutLegacyIdentity = json.Replace(",\"WorksheetId\":\"\"", "", StringComparison.Ordinal);
        Assert.AreNotEqual(json, withoutLegacyIdentity);

        foreach (var valid in new[] { json, withoutLegacyIdentity + "\r\n " })
        {
            var decoded = MultivariateWorkerContract.DecodeFragments(FragmentEveryByte(valid)).First;
            Assert.AreEqual(source.WorksheetName, decoded.WorksheetName);
            Assert.AreEqual(source.WorkbookName, decoded.WorkbookName);
            Assert.AreEqual(source.Address, decoded.Address);
            Assert.AreEqual(source.StartRow, decoded.StartRow);
            Assert.AreEqual(source.StartColumn, decoded.StartColumn);
            Assert.AreEqual(source.RowCount, decoded.RowCount);
            Assert.AreEqual(source.ColumnCount, decoded.ColumnCount);
            Assert.AreEqual(string.Empty, decoded.WorksheetId);
            for (int row = 0; row < source.RowCount; row++)
            for (int column = 0; column < source.ColumnCount; column++)
            {
                var expected = source.Rows[row][column];
                var actual = decoded.Rows[row][column];
                Assert.AreEqual(expected.Kind, actual.Kind);
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(expected.NumberValue), BitConverter.DoubleToInt64Bits(actual.NumberValue));
                Assert.AreEqual(expected.TextValue, actual.TextValue);
                Assert.AreEqual(expected.NumberFormat, actual.NumberFormat);
                Assert.AreEqual(expected.BooleanValue, actual.BooleanValue);
                Assert.AreEqual(expected.NativeErrorCode, actual.NativeErrorCode);
            }
        }

        var invalid = new[]
        {
            "\ufeff" + json,
            json + "{}",
            json[..^1] + ",\"Unexpected\":0}",
            json.Replace("\"RowCount\":2", "\"RowCount\":2,\"RowCount\":2", StringComparison.Ordinal),
            json.Replace("\"ColumnCount\":3", "\"ColumnCount\":2", StringComparison.Ordinal),
            json.Replace($"\"Version\":{GeeWorkerContract.Version},", "", StringComparison.Ordinal)
        };
        foreach (var malformed in invalid)
        {
            Assert.AreNotEqual(json, malformed);
            Reject(FragmentEveryByte(malformed));
            Reject(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(malformed)));
        }

        static void Reject(ReadOnlySequence<byte> input)
        {
            try { MultivariateWorkerContract.DecodeFragments(input); }
            catch (JsonException) { return; }
            Assert.Fail("Malformed typed worksheet input must be rejected by the worker's JSON error path.");
        }

        static ReadOnlySequence<byte> FragmentEveryByte(string input)
        {
            var bytes = Encoding.UTF8.GetBytes(input);
            var first = new WireSegment(bytes.AsMemory(0, 1));
            var last = first;
            for (int index = 1; index < bytes.Length; index++) last = last.Append(bytes.AsMemory(index, 1));
            return new ReadOnlySequence<byte>(first, 0, last, last.Memory.Length);
        }
    }

    private sealed class WireSegment : ReadOnlySequenceSegment<byte>
    {
        internal WireSegment(ReadOnlyMemory<byte> bytes) => Memory = bytes;

        internal WireSegment Append(ReadOnlyMemory<byte> bytes)
        {
            var segment = new WireSegment(bytes) { RunningIndex = RunningIndex + Memory.Length };
            Next = segment;
            return segment;
        }
    }

    [TestMethod]
    public void CursorSerializesOnlyTheRequestedPageAndClosesOnce()
    {
        int encoded = 0, closed = 0;
        IEnumerable<(int, int, string)> Pages()
        {
            try
            {
                for (int sequence = 0; sequence < 3; sequence++)
                {
                    encoded++;
                    yield return (sequence, 3, $"page-{sequence}");
                }
            }
            finally { closed++; }
        }

        using var cursor = new WorksheetResultPageCursor(Pages());
        Assert.AreEqual(3, cursor.Count);
        Assert.AreEqual(1, encoded);
        for (int sequence = 0; sequence < 3; sequence++)
        {
            Assert.AreEqual($"page-{sequence}", cursor.Take(sequence));
            Assert.AreEqual(sequence + 1, encoded);
        }
        Assert.IsTrue(cursor.IsClosed);
        Assert.AreEqual(string.Empty, cursor.Take(3));
        cursor.Dispose();
        Assert.AreEqual(1, closed);
    }

    [TestMethod]
    public void CursorRejectsBadOrderAndDisposesOnEncodingFailure()
    {
        int closed = 0;
        IEnumerable<(int, int, string)> Pages()
        {
            try
            {
                yield return (0, 2, "first");
                throw new InvalidOperationException("encode");
            }
            finally { closed++; }
        }

        using var badOrder = new WorksheetResultPageCursor(Pages());
        Assert.AreEqual(string.Empty, badOrder.Take(1));
        Assert.IsTrue(badOrder.IsClosed);
        Assert.AreEqual(string.Empty, badOrder.Take(0));
        using var badEncoding = new WorksheetResultPageCursor(Pages());
        Assert.AreEqual("first", badEncoding.Take(0));
        Assert.ThrowsException<InvalidOperationException>(() => badEncoding.Take(1));
        Assert.IsTrue(badEncoding.IsClosed);
        Assert.AreEqual(2, closed);
    }

    [TestMethod]
    public async Task IncompleteOrStaleMultivariatePagesNeverReturnAReportAndRetryStartsFresh()
    {
        const string run = "11111111111111111111111111111111";
        const string retry = "22222222222222222222222222222222";
        const string receiptId = CompetingRiskResultPages.WorksheetReceiptId;
        const string workflow = MultivariateWorkerContract.Workflow;

        var table = new OutputTableArtifact("scores", new ResultTableOutputModel(new object[,] { { "row-7", 0d } }));
        WorksheetResultPageCursor Start(string id) => new(CompetingRiskResultPages.Encode(new OutputDocument([
            table, new OutputDiagnosticArtifact(receiptId, OutputDiagnosticSeverity.Warning, workflow, id, "execution")]), receiptId));

        using var incomplete = Start(run);
        await Assert.ThrowsExceptionAsync<OperationCanceledException>(() => CompetingRiskResultPages.ReadAsync(
            incomplete.Count, sequence => sequence == 0 ? ValueTask.FromResult(incomplete.Take(0)) :
                ValueTask.FromException<string>(new OperationCanceledException()), receiptId, run, workflow: workflow));
        incomplete.Dispose();
        Assert.IsTrue(incomplete.IsClosed);

        using var stale = Start(run);
        await Assert.ThrowsExceptionAsync<FormatException>(() => CompetingRiskResultPages.ReadAsync(
            stale.Count, sequence => ValueTask.FromResult(stale.Take(sequence)), receiptId, retry, workflow: workflow));
        stale.Dispose();
        Assert.IsTrue(stale.IsClosed);

        using var fresh = Start(retry);
        var order = new List<int>();
        var result = await CompetingRiskResultPages.ReadAsync(fresh.Count, sequence =>
        {
            order.Add(sequence);
            return ValueTask.FromResult(fresh.Take(sequence));
        }, receiptId, retry, workflow: workflow);
        CollectionAssert.AreEqual(new[] { 0, 1 }, order.ToArray());
        Assert.IsTrue(fresh.IsClosed);
        var values = ((OutputTableArtifact)result.Artifacts.Single()).Model.Values;
        Assert.AreEqual("row-7", values[0, 0]);
        Assert.AreEqual(0d, values[0, 1]);
    }
}
