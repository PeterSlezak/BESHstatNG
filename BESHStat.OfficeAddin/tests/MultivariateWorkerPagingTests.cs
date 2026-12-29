using System.Buffers;
using System.Text;
using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class MultivariateWorkerPagingTests
{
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
