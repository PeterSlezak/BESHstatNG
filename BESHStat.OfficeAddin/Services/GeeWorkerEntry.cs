using System.Runtime.InteropServices.JavaScript;
using System.Runtime.Versioning;
using System.Text.Json;
using BESHStatNG.Core.AppInfrastructure;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

[SupportedOSPlatform("browser")]
internal static partial class GeeWorkerEntry
{
    [JSExport]
    internal static string BuildIdentity() => $"{GeeWorkerContract.Version}/{typeof(GeeWorkerEntry).Module.ModuleVersionId}/" +
        $"{typeof(GeeApplicationService).Module.ModuleVersionId}/{typeof(CoreServices).Module.ModuleVersionId}";

    [JSExport]
    internal static string Run(string wire)
    {
        GeeWorkerRequest request;
        try { request = GeeWorkerContract.Decode(wire); }
        catch (JsonException) { return string.Empty; }
        var preceding = CoreServices.Logger;
        CoreServices.Logger = new FitSignal();
        try { return GeeWorkerContract.EncodeResult(GeeWorkerContract.Compute(request)); }
        finally { CoreServices.Logger = preceding; }
    }

    [JSImport("fitEntered", "beshstat.gee.worker")]
    private static partial void FitEntered();

    [JSImport("fitFinished", "beshstat.gee.worker")]
    private static partial void FitFinished();

    private sealed class FitSignal : IAppLogger
    {
        public void Debug(string message)
        {
            if (message.StartsWith("GEE.Fit start.", StringComparison.Ordinal)) FitEntered();
            else if (message.StartsWith("GEE.Fit completed.", StringComparison.Ordinal)) FitFinished();
        }

        public void Info(string message) { }
        public void Warn(string message) { }
        public void Trace(string message) { }
        public void Error(string message) { }
        public void Error(Exception ex, string? message = null) { }
        public void WriteError(string message) { }
        public void WriteError(Exception ex, string message) { }
        public void Dispose() { }
    }
}
