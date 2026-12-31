using System.Buffers.Binary;
using System.Globalization;
using BESHStatNG.Core;
using BESHStatNG.Core.regression;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

/// <summary>Private binary observation vectors carried by bounded worksheet result pages.</summary>
internal static class LinearModelObservationReceipt
{
    internal const string Id = "linear-model-observations-v1";
    private const int RowsPerChunk = 128;

    internal static OutputTableArtifact Create(LinearModelObservationWeights retained)
    {
        IReadOnlyList<double>?[] vectors = [retained.Residuals, retained.Applied, retained.Raw, retained.LogRaw,
            retained.InitialFitted, retained.InitialResiduals, retained.Auxiliary];
        var mask = Enumerable.Range(0, vectors.Length).Where(i => vectors[i] is not null).Aggregate(0, (bits, i) => bits | (1 << i));
        var active = vectors.OfType<IReadOnlyList<double>>().ToArray();
        int width = sizeof(int) + active.Length * sizeof(double);
        int chunks = (retained.Rows.Count + RowsPerChunk - 1) / RowsPerChunk;
        var values = new object[chunks + 1, 1];
        values[0, 0] = FormattableString.Invariant($"{(int)retained.Method}/{mask}/{retained.Rows.Count}");
        for (var chunk = 0; chunk < chunks; chunk++)
        {
            var first = chunk * RowsPerChunk;
            var count = Math.Min(RowsPerChunk, retained.Rows.Count - first);
            var bytes = new byte[count * width];
            for (var row = 0; row < count; row++)
            {
                var cell = bytes.AsSpan(row * width, width);
                BinaryPrimitives.WriteInt32LittleEndian(cell, retained.Rows[first + row]);
                for (var i = 0; i < active.Length; i++)
                    BinaryPrimitives.WriteDoubleLittleEndian(cell[(sizeof(int) + i * sizeof(double))..], active[i][first + row]);
            }
            values[chunk + 1, 0] = Convert.ToBase64String(bytes);
        }
        return new OutputTableArtifact(Id, new ResultTableOutputModel(values));
    }

    internal static (OutputDocument Output, LinearModelObservationWeights? Observations) Read(OutputDocument output,
        PreparedLinearModelInput prepared, LinearModelAnalysisOptions options)
    {
        var items = output.Artifacts.Where(item => item.Id == Id).ToArray();
        if (output.Artifacts.OfType<OutputDiagnosticArtifact>().Any(item => item.Severity == OutputDiagnosticSeverity.Fault &&
            item.Code != "linear-model.unsafe-write"))
        {
            if (items.Length == 0) return (output, null);
            throw new FormatException("Unexpected LM observation receipt on a refused fit.");
        }

        if (items.Length != 1 || items[0] is not OutputTableArtifact { ColumnCount: 1 } table)
            throw new FormatException("Missing LM observation receipt.");
        var observed = prepared.Model.SourceRows.Select(row => row.WorksheetRow > 0 ? row.WorksheetRow : row.SelectedRow).ToArray();
        var values = table.Model.Values;
        var method = options.Weighting.Method == LinearModelWeightMethod.FromSelection
            ? prepared.WeightName is null ? LinearModelWeightMethod.Ordinary : LinearModelWeightMethod.Supplied
            : options.Weighting.Method;
        var metadata = (values[0, 0] as string)?.Split('/');
        if (metadata is not { Length: 3 } ||
            !int.TryParse(metadata[1], NumberStyles.None, CultureInfo.InvariantCulture, out var mask) ||
            metadata[0] != ((int)method).ToString(CultureInfo.InvariantCulture) ||
            metadata[2] != observed.Length.ToString(CultureInfo.InvariantCulture) ||
            table.RowCount != 1 + (observed.Length + RowsPerChunk - 1) / RowsPerChunk)
            throw new FormatException("Invalid LM observation receipt shape.");
        var expectedMask = method switch
        {
            LinearModelWeightMethod.Ordinary => 1,
            LinearModelWeightMethod.Supplied => 3,
            LinearModelWeightMethod.SquaredFittedResponse => 63,
            _ => 127
        };
        // A supplied Original fit may have been prepared without an explicit
        // weighting stage. Its raw values equal the applied precision weights.
        if (mask != expectedMask && !(method == LinearModelWeightMethod.Supplied && mask == 15 &&
            options.Weighting.Scaling == LinearModelWeightScaling.MeanOne))
            throw new FormatException("Invalid LM observation receipt fields.");
        var vectors = Enumerable.Range(0, 7).Select(i => (mask & (1 << i)) != 0 ? new double[observed.Length] : null).ToArray();
        var active = vectors.OfType<double[]>().ToArray();
        var width = sizeof(int) + sizeof(double) * active.Length;
        for (var chunk = 0; chunk + 1 < table.RowCount; chunk++)
        {
            var first = chunk * RowsPerChunk;
            var count = Math.Min(RowsPerChunk, observed.Length - first);
            var expectedBytes = count * width;
            if (values[chunk + 1, 0] is not string encoded || encoded.Length != 4 * ((expectedBytes + 2) / 3))
                throw new FormatException("Invalid LM observation receipt page.");
            var bytes = Convert.FromBase64String(encoded);
            if (bytes.Length != expectedBytes) throw new FormatException("Invalid LM observation receipt length.");
            for (var row = 0; row < count; row++)
            {
                var cell = bytes.AsSpan(row * width, width);
                if (BinaryPrimitives.ReadInt32LittleEndian(cell) != observed[first + row])
                    throw new FormatException("LM observation receipt belongs to a different sample.");
                for (var i = 0; i < active.Length; i++)
                    active[i][first + row] = BinaryPrimitives.ReadDoubleLittleEndian(cell[(sizeof(int) + i * sizeof(double))..]);
            }
        }
        if (vectors[1]?.Any(value => !double.IsFinite(value) || value <= 0) == true ||
            vectors[3]?.Any(value => !double.IsFinite(value)) == true ||
            vectors[2]?.Any(value => !double.IsNaN(value) && (!double.IsFinite(value) || value <= 0)) == true)
            throw new FormatException("Invalid LM observation receipt weights.");
        return (new OutputDocument(output.Artifacts.Where(item => item.Id != Id)),
            new LinearModelObservationWeights(method, observed, vectors[0], vectors[1], vectors[2], vectors[3], vectors[4], vectors[5], vectors[6]));
    }
}
