using System.Buffers;
using System.Buffers.Binary;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

/// <summary>Scoped CA and single-variable indicator MCA page representation.
/// Every logical position remains available with a bounded typed page and no resident boxed report.</summary>
internal static class CorrespondenceResultPages
{
    internal const string Simple = "ca-retained-v1";
    internal const string Indicator = "mca-retained-v1";
    private const int PagePositions = 16_384;
    private const int PageBytes = 512 * 1024;
    private const int MaximumArtifacts = 540;
    private static readonly string BrowserDigestSlot = new('0', 64);

    private sealed record Slice(int Ordinal, int Row, int Column, int Rows, int Columns, int MaximumBytes = 0);

    internal static IEnumerable<(int Sequence, int Total, string Document)> Encode(
        OutputDocument document, OutputDiagnosticArtifact receipt, CorrespondenceTransferTiming? timing, bool browserDigest)
    {
        long start = timing is null ? 0 : Stopwatch.GetTimestamp();
        var profile = document.Artifacts[0].Id == "ca-summary" ? Simple : Indicator;
        var tables = document.Artifacts.OfType<OutputTableArtifact>().ToArray();
        if (receipt.Code != MultivariateWorkerContract.Workflow ||
            tables.Any(table => !table.IsCompact) || !Complete(tables, profile)) throw Invalid();
        if (document.Artifacts.Count > MaximumArtifacts ||
            tables.Sum(table => (long)table.RowCount * table.ColumnCount) > CorrespondenceCellBuffer.MaximumCells)
            throw new CorrespondenceReportCapacityException();

        var slices = new List<Slice>();
        long remaining = CorrespondenceCellBuffer.MaximumBytes;
        for (int ordinal = 0; ordinal < document.Artifacts.Count; ordinal++)
        {
            if (document.Artifacts[ordinal] is not OutputTableArtifact { CompactCells: { } cells } table)
            {
                var payload = PortableOutputCodec.WriteDocument(new OutputDocument([document.Artifacts[ordinal]]));
                if ((remaining -= 4L * payload.Length) < 0) throw new CorrespondenceReportCapacityException();
                Add(new(ordinal, 0, 0, 0, 0));
                continue;
            }

            var count = checked(table.RowCount * table.ColumnCount);
            remaining -= cells.Bytes;
            if (remaining < 0) throw new CorrespondenceReportCapacityException();
            for (int offset = 0; offset < count;)
            {
                int row = offset / table.ColumnCount, column = offset % table.ColumnCount;
                int maximum = Math.Min(PagePositions, column == 0 ? count - offset : table.ColumnCount - column);
                int positions = 0, bytes = 0;
                for (; positions < maximum; positions++)
                {
                    var position = offset + positions;
                    bytes += cells.Tag(position) == CorrespondenceCellBuffer.TextValue
                        ? 3 + 2 * cells.Text(position).Length : CorrespondenceCellBuffer.CellBytes;
                    if (bytes > PageBytes) break;
                }
                int rows = Math.Max(1, positions / table.ColumnCount);
                int columns = positions >= table.ColumnCount ? table.ColumnCount : positions;
                if (columns == 0) throw Invalid();
                Add(new(ordinal, row, column, rows, columns, Math.Min(bytes, PageBytes)));
                offset += rows * columns;
            }
        }

        if (timing is not null) timing.PlanTicks += Stopwatch.GetTimestamp() - start;
        for (int sequence = 0; sequence < slices.Count; sequence++)
        {
            var slice = slices[sequence];
            var artifact = document.Artifacts[slice.Ordinal];
            string payload;
            TableSchema? schema = null;
            start = timing is null ? 0 : Stopwatch.GetTimestamp();
            if (artifact is OutputTableArtifact table)
            {
                schema = new(table.RowCount, table.ColumnCount, table.TitleRows, table.HeaderTopRows,
                    table.HeaderLeftColumns, table.FooterRows, table.IsResultTable, []);
                // Every slice is either a portion of one row or consecutive complete rows.
                payload = EncodeCells(table.CompactCells, slice.Row * table.ColumnCount + slice.Column,
                    slice.Rows * slice.Columns, slice.MaximumBytes);
            }
            else
            {
                payload = PortableOutputCodec.WriteDocument(new OutputDocument([artifact]));
            }
            if (timing is not null)
            {
                var now = Stopwatch.GetTimestamp();
                timing.EncodeTicks += now - start;
                start = now;
            }
            var digest = browserDigest ? BrowserDigestSlot : CompetingRiskResultPages.PayloadDigest(payload.AsSpan());
            if (timing is not null)
            {
                var now = Stopwatch.GetTimestamp();
                timing.DigestTicks += now - start;
                start = now;
            }
            var header = new CompetingRiskPage(receipt.Message, receipt.Code, sequence, slices.Count, slice.Ordinal,
                artifact.Id, slice.Row, slice.Column, schema, digest,
                profile, slice.Rows, slice.Columns, schema is null ? null : artifact.Caption);
            var wire = CompetingRiskResultPages.WritePage(header, payload);
            if (timing is not null)
            {
                timing.FrameTicks += Stopwatch.GetTimestamp() - start;
                timing.Pages++;
                timing.WireCharacters += wire.Length;
            }
            yield return (sequence, slices.Count, wire);
        }

        void Add(Slice slice)
        {
            if (slices.Count == CompetingRiskResultPages.MaximumPages) throw new CorrespondenceReportCapacityException();
            slices.Add(slice);
        }
    }

    internal static string EncodeCells(CorrespondenceCellBuffer cells, int start, int count, int maximumBytes)
    {
        var buffer = ArrayPool<byte>.Shared.Rent(maximumBytes);
        var destination = buffer.AsSpan(0, maximumBytes);
        int written = 0;
        try
        {
            for (int position = start, end = start + count; position < end; position++)
            {
                var tag = cells.Tag(position);
                destination[written] = tag;
                written++;
                switch (tag)
                {
                    case CorrespondenceCellBuffer.Int32Value:
                        BinaryPrimitives.WriteInt32LittleEndian(destination[written..], checked((int)cells.Bits(position)));
                        written += sizeof(int);
                        break;
                    case CorrespondenceCellBuffer.Int64Value:
                    case CorrespondenceCellBuffer.DoubleValue:
                        BinaryPrimitives.WriteInt64LittleEndian(destination[written..], cells.Bits(position));
                        written += sizeof(long);
                        break;
                    case CorrespondenceCellBuffer.TextValue:
                        var text = cells.Text(position);
                        BinaryPrimitives.WriteUInt16LittleEndian(destination[written..], checked((ushort)text.Length));
                        written += sizeof(ushort);
                        var units = destination.Slice(written, text.Length * sizeof(char));
                        if (BitConverter.IsLittleEndian) MemoryMarshal.AsBytes(text.AsSpan()).CopyTo(units);
                        else
                            for (int i = 0; i < text.Length; i++)
                                BinaryPrimitives.WriteUInt16LittleEndian(units[(i * sizeof(char))..], text[i]);
                        written += units.Length;
                        break;
                }
            }
            return Convert.ToBase64String(destination[..written]);
        }
        finally
        {
            destination[..written].Clear();
            ArrayPool<byte>.Shared.Return(buffer);
        }
    }

    internal static void DecodeCells(ReadOnlySpan<char> payload, CorrespondenceCellBuffer table, int positions, ref long remaining,
        CorrespondenceTransferTiming? timing = null)
    {
        if (payload.Length is < 4 or > (PageBytes + 2) / 3 * 4) throw Invalid();
        int capacity = Math.Min(PageBytes, payload.Length / 4 * 3);
        var rented = ArrayPool<byte>.Shared.Rent(capacity);
        var buffer = rented.AsSpan(0, capacity);
        try
        {
            long start = timing is null ? 0 : Stopwatch.GetTimestamp();
            if (!Convert.TryFromBase64Chars(payload, buffer, out int length)) throw Invalid();
            if (timing is not null)
            {
                var now = Stopwatch.GetTimestamp();
                timing.Base64Ticks += now - start;
                start = now;
            }
            ReadOnlySpan<byte> source = buffer[..length];
            int offset = 0;
            for (int i = 0; i < positions; i++)
            {
                if (offset >= source.Length) throw Invalid();
                var tag = source[offset++];
                long bits = 0;
                string? text = null;
                switch (tag)
                {
                    case CorrespondenceCellBuffer.Int32Value:
                        if (!BinaryPrimitives.TryReadInt32LittleEndian(source[offset..], out int integer)) throw Invalid();
                        offset += sizeof(int);
                        bits = integer;
                        break;
                    case CorrespondenceCellBuffer.Int64Value:
                    case CorrespondenceCellBuffer.DoubleValue:
                        if (!BinaryPrimitives.TryReadInt64LittleEndian(source[offset..], out bits)) throw Invalid();
                        offset += sizeof(long);
                        break;
                    case CorrespondenceCellBuffer.TextValue:
                        if (!BinaryPrimitives.TryReadUInt16LittleEndian(source[offset..], out ushort count) || count > 32767)
                            throw Invalid();
                        offset += sizeof(ushort);
                        int size = count * sizeof(char);
                        if (size > source.Length - offset) throw Invalid();
                        var units = source.Slice(offset, size);
                        text = BitConverter.IsLittleEndian
                            ? new(MemoryMarshal.Cast<byte, char>(units))
                            : DecodeBigEndianText(units);
                        offset += size;
                        break;
                }
                long previousBytes = text is null ? 0 : table.Bytes;
                bool sample = timing is not null && ((i - timing.Pages) & 255) == 0;
                long sampleStart = sample ? Stopwatch.GetTimestamp() : 0;
                table.Append(tag, bits, text);
                if (sample)
                {
                    timing!.AppendSampleTicks += Stopwatch.GetTimestamp() - sampleStart;
                    timing.AppendSamples++;
                }
                if (text is not null && (remaining -= table.Bytes - previousBytes) < 0) throw Invalid();
            }
            if (offset != source.Length) throw Invalid();
            if (timing is not null) timing.DecodeAppendTicks += Stopwatch.GetTimestamp() - start;
        }
        finally
        {
            buffer.Clear();
            ArrayPool<byte>.Shared.Return(rented);
        }
    }

    private static string DecodeBigEndianText(ReadOnlySpan<byte> source)
    {
        var units = new char[source.Length / sizeof(char)];
        for (int i = 0; i < units.Length; i++)
            units[i] = (char)BinaryPrimitives.ReadUInt16LittleEndian(source[(i * sizeof(char))..]);
        return new(units);
    }

    internal static async Task<OutputDocument> ReadAsync(int count, Func<int, ValueTask<string>> take, string operation,
        string expectedProfile, Action? verifiedProgress, Action<int>? correspondenceTransferStarted,
        CorrespondenceTransferTiming? timing, bool browserVerifiedDigest)
    {
        var artifacts = new List<OutputArtifact>();
        var ids = new HashSet<string>(StringComparer.Ordinal);
        long positions = 0, remaining = CorrespondenceCellBuffer.MaximumBytes;
        CompetingRiskPage? parent = null;
        CorrespondenceCellBuffer? cells = null;
        int offset = 0;
        for (int sequence = 0; sequence < count; sequence++)
        {
            var page = await take(sequence);
            long start = timing is null ? 0 : Stopwatch.GetTimestamp();
            var header = CompetingRiskResultPages.ReadPageHeader(page, out int payloadStart);
            var payload = page.AsSpan(payloadStart);
            var schema = header.Table;
            if (sequence == 0 && (expectedProfile == Simple
                ? (schema?.Rows, schema?.Columns, header.Id) != (12, 2, "ca-summary")
                : (schema?.Rows, schema?.Columns, header.Id) != (11, 2, "mca-summary")))
                throw Invalid();
            if (header.Profile != expectedProfile || header.Run != operation || header.Method != MultivariateWorkerContract.Workflow ||
                header.Sequence != sequence || header.Total != count || header.Ordinal != artifacts.Count ||
                header.Ordinal >= MaximumArtifacts)
                throw Invalid();
            if (timing is not null)
            {
                var now = Stopwatch.GetTimestamp();
                timing.FrameTicks += now - start;
                start = now;
            }
            if (!browserVerifiedDigest &&
                !string.Equals(header.Digest, CompetingRiskResultPages.PayloadDigest(payload), StringComparison.Ordinal))
                throw Invalid();
            if (timing is not null) timing.DigestTicks += Stopwatch.GetTimestamp() - start;
            if (schema is null)
            {
                if (parent is not null || !ids.Add(header.Id) || header.Rows != 0 || header.Columns != 0 ||
                    header.Row != 0 || header.Column != 0 || header.Caption is not null || (remaining -= 4L * payload.Length) < 0)
                    throw Invalid();
                var decoded = PortableOutputCodec.ReadDocument(payload.ToString());
                if (decoded.Artifacts.Count != 1 || decoded.Artifacts[0].Id != header.Id ||
                    decoded.Artifacts[0] is not (OutputDiagnosticArtifact or OutputPlotArtifact))
                    throw Invalid();
                if (header.Id == CompetingRiskResultPages.WorksheetReceiptId &&
                    (sequence != count - 1 || decoded.Artifacts[0] is not OutputDiagnosticArtifact receipt ||
                     receipt.Message != operation || receipt.Code != MultivariateWorkerContract.Workflow ||
                     receipt.FieldPath != "execution" || receipt.Severity != OutputDiagnosticSeverity.Warning))
                    throw Invalid();
                artifacts.Add(decoded.Artifacts[0]);
                Verified(page.Length);
                continue;
            }

            if (schema.Rows is < 1 or > 1048576 || schema.Columns is < 1 or > 16384 ||
                schema.Titles < 0 || schema.Headers < 0 || schema.Footers < 0 ||
                (long)schema.Titles + schema.Headers + schema.Footers > schema.Rows ||
                schema.Left < 0 || schema.Left > schema.Columns || schema.ProbabilityColumns is not { Length: 0 } ||
                header.Caption is not { Length: <= 256 })
                throw Invalid();
            if (parent is null)
            {
                long countHere = (long)schema.Rows * schema.Columns;
                positions += countHere;
                remaining -= countHere * CorrespondenceCellBuffer.CellBytes;
                if (positions > CorrespondenceCellBuffer.MaximumCells || remaining < 0 || !ids.Add(header.Id))
                    throw Invalid();
                cells = new(schema.Rows, schema.Columns);
                parent = header;
                offset = 0;
            }
            else if (parent.Id != header.Id || parent.Caption != header.Caption ||
                !CompetingRiskResultPages.SameSchema(parent.Table!, schema))
                throw Invalid();

            if (header.Row != offset / schema.Columns || header.Column != offset % schema.Columns ||
                header.Rows < 1 || header.Rows > schema.Rows - header.Row ||
                header.Columns < 1 || header.Columns > schema.Columns - header.Column ||
                header.Rows > 1 && (header.Column != 0 || header.Columns != schema.Columns) ||
                (long)header.Rows * header.Columns > PagePositions)
                throw Invalid();
            int length = header.Rows * header.Columns;
            DecodeCells(payload, cells!, length, ref remaining, timing);
            offset += length;
            if (offset == schema.Rows * schema.Columns)
            {
                cells!.Seal();
                var shape = new ResultTableOutputModel(null, schema.Headers, schema.Left, schema.Footers,
                    titleRows: schema.Titles, isResultTable: schema.Results);
                artifacts.Add(new OutputTableArtifact(header.Id, header.Caption, shape, cells));
                parent = null;
                cells = null;
            }
            if (sequence == 0) correspondenceTransferStarted?.Invoke(count);
            Verified(page.Length);
        }

        if (parent is not null || artifacts.LastOrDefault()?.Id != CompetingRiskResultPages.WorksheetReceiptId ||
            positions <= OfficeOutputPlanAdapter.MaximumPreparedCells ||
            !Complete(artifacts.OfType<OutputTableArtifact>().ToArray(), expectedProfile))
            throw Invalid();
        artifacts.RemoveAt(artifacts.Count - 1);
        return new OutputDocument(artifacts);

        void Verified(int wireCharacters)
        {
            long start = timing is null ? 0 : Stopwatch.GetTimestamp();
            verifiedProgress?.Invoke();
            if (timing is not null)
            {
                timing.ProgressTicks += Stopwatch.GetTimestamp() - start;
                timing.Pages++;
                timing.WireCharacters += wireCharacters;
            }
        }
    }

    private static bool Complete(OutputTableArtifact[] tables, string profile)
    {
        var prefix = profile == Simple ? "ca" : "mca";
        if (tables.Length < 7 || tables[0].Id != prefix + "-summary" ||
            tables[1].Id != (profile == Simple ? "ca-counts" : "mca-burt") || tables[2].Id != prefix + "-spectrum")
            return false;
        int axes = tables[2].RowCount - 2;
        if (axes is < 1 or > 255 || tables[2].ColumnCount != 4) return false;
        var names = tables.Select(table => table.Id).ToArray();
        var expected = new List<string> { names[0], names[1], names[2] };
        void AddAxes(string id)
        {
            expected.Add(id + "-profile");
            for (int axis = 1; axis <= axes; axis++)
                expected.Add(id + "-axis-" + axis.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }
        if (profile == Simple)
        {
            expected.AddRange(["ca-row-source", "ca-column-source"]);
            AddAxes("ca-row");
            AddAxes("ca-column");
        }
        else
        {
            expected.Add("mca-category-source");
            AddAxes("mca-category");
            expected.Add("mca-indicator");
            if (names[^1] == "mca-source-notes") expected.Add(names[^1]);
        }
        if (!names.SequenceEqual(expected, StringComparer.Ordinal)) return false;

        int columns = tables[1].ColumnCount - (profile == Simple ? 1 : 2);
        int rows = profile == Simple ? tables[1].RowCount - 2 : tables[^1].Id == "mca-source-notes"
            ? tables[^2].RowCount - 3 : tables[^1].RowCount - 3;
        if (columns is < 2 or > 256 || rows < 2 || (long)rows * columns > 500000) return false;
        bool Shape(string id, int expectedRows, int expectedColumns)
        {
            var table = tables.First(item => item.Id == id);
            return table.RowCount == expectedRows && table.ColumnCount == expectedColumns;
        }

        if (profile == Simple)
        {
            if (!Shape("ca-summary", 12, 2) || !Shape("ca-row-source", rows + 2, 4) ||
                !Shape("ca-column-source", columns + 2, 4) || !Shape("ca-row-profile", rows + 2, 5) ||
                !Shape("ca-column-profile", columns + 2, 5)) return false;
            for (int axis = 1; axis <= axes; axis++)
                if (!Shape(expected[5 + axis], rows + 2, 6) || !Shape(expected[6 + axes + axis], columns + 2, 6)) return false;
        }
        else
        {
            if (!Shape("mca-summary", 11, 2) || !Shape("mca-burt", columns + 3, columns + 2) ||
                !Shape("mca-category-source", columns + 2, 5) || !Shape("mca-category-profile", columns + 2, 6) ||
                !Shape("mca-indicator", rows + 3, columns + 3)) return false;
            for (int axis = 1; axis <= axes; axis++)
                if (!Shape(expected[4 + axis], columns + 2, 7)) return false;
        }
        return true;
    }

    private static FormatException Invalid() => new("Incomplete or inconsistent retained correspondence pages.");
}

internal sealed class CorrespondenceTransferTiming
{
    internal int Pages, AppendSamples;
    internal long WireCharacters, PlanTicks, EncodeTicks, DigestTicks, FrameTicks,
        PullTicks, Base64Ticks, DecodeAppendTicks, AppendSampleTicks, ProgressTicks;

    internal string ToJson() => JsonSerializer.Serialize(new CorrespondenceTransferTimingSummary(
        Pages, WireCharacters, Milliseconds(PlanTicks), Milliseconds(EncodeTicks), Milliseconds(DigestTicks),
        Milliseconds(FrameTicks), Milliseconds(PullTicks), Milliseconds(Base64Ticks), Milliseconds(DecodeAppendTicks),
        AppendSamples, Milliseconds(AppendSampleTicks), Milliseconds(ProgressTicks)),
        CorrespondenceTransferTimingJson.Default.CorrespondenceTransferTimingSummary);

    private static double Milliseconds(long ticks) => Stopwatch.GetElapsedTime(0, ticks).TotalMilliseconds;
}

internal sealed record CorrespondenceTransferTimingSummary(int Pages, long WireCharacters, double PlanMs,
    double EncodeMs, double DigestMs, double FrameMs, double PullMs, double Base64Ms, double DecodeAppendMs,
    int AppendSamples, double AppendSampleMs, double ProgressMs);

[JsonSerializable(typeof(CorrespondenceTransferTimingSummary))]
internal partial class CorrespondenceTransferTimingJson : JsonSerializerContext;
