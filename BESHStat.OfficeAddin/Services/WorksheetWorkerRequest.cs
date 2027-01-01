using System.Buffers;
using System.Text.Json;
using System.Text.Json.Serialization.Metadata;

namespace BESHStat.OfficeAddin.Services;

/// <summary>Retains the method's typed request until the worker admits its fragments.</summary>
internal abstract class WorksheetWorkerRequest(string workflow, string? reportProfile)
{
    internal string Workflow { get; } = workflow;
    internal string? ReportProfile { get; } = reportProfile;

    internal abstract Task SendAsync(Func<string, CancellationToken, Task> send, CancellationToken cancellation);

    // The string contract remains available to the standalone method codecs and test adapters.
    internal abstract string EncodeStandalone();

    internal static WorksheetWorkerRequest Create<T>(string workflow, T request, JsonTypeInfo<T> type, string? reportProfile = null) =>
        new TypedRequest<T>(workflow, request, type, reportProfile);

    internal static bool Supports(string workflow) => workflow is
        DistributionWorkerContract.Workflow or DistributionCurveWorkerContract.Workflow or MultivariateWorkerContract.Workflow or AncovaWorkerContract.Workflow or ManovaWorkerContract.Workflow or
        KruskalWallisWorkerContract.Workflow or SpcWorkerContract.Workflow or PsmWorkerContract.Workflow or SankeyWorkerContract.Workflow or PolarWorkerContract.Workflow or GraphicsWorkerContract.Workflow or
        NcaWorkerContract.Workflow or "categorical-logit" or "basic-regression" or "normality" or "blocked" or "survival" or "cox" or "mmrm" or "lmm";

    internal static T? Deserialize<T>(ReadOnlySequence<byte> utf8, JsonTypeInfo<T> type)
    {
        var reader = new Utf8JsonReader(utf8, new JsonReaderOptions { MaxDepth = type.Options.MaxDepth });
        var request = JsonSerializer.Deserialize(ref reader, type);
        if (reader.Read()) throw new JsonException("Unexpected data after worksheet worker request.");
        return request;
    }

    private sealed class TypedRequest<T>(string workflow, T request, JsonTypeInfo<T> type, string? reportProfile) :
        WorksheetWorkerRequest(workflow, reportProfile)
    {
        internal override Task SendAsync(Func<string, CancellationToken, Task> send, CancellationToken cancellation) =>
            GeeWorkerContract.SendFragmentsAsync(request, type, send, cancellation);

        internal override string EncodeStandalone()
        {
            var wire = JsonSerializer.Serialize(request, type);
            GeeWorkerContract.CheckLength(wire);
            return wire;
        }
    }
}
