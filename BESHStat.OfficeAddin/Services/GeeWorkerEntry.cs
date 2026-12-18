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

    [JSExport]
    internal static string RunCategoricalLogit(string wire)
    {
        (CategoricalLogitWorkerRequest Request, CategoricalLogitOptions Options) input;
        try { input = CategoricalLogitWorkerContract.Decode(wire); }
        catch (JsonException) { return string.Empty; }
        var preceding = CoreServices.Logger;
        var fitName = input.Options.Kind == CategoricalLogitKind.Ordinal ? "OrdinalLogitModel" : "MultinomialLogtModel";
        CoreServices.Logger = new FitSignal(fitName);
        try { return CategoricalLogitWorkerContract.EncodeResult(CategoricalLogitWorkerContract.Compute(input.Request, input.Options)); }
        finally { CoreServices.Logger = preceding; }
    }

    [JSExport]
    internal static string RunBasicRegression(string wire)
    {
        BasicRegressionWorkerRequest request;
        try { request = BasicRegressionWorkerContract.Decode(wire); }
        catch (JsonException) { return string.Empty; }
        var preceding = CoreServices.Logger;
        CoreServices.Logger = new FitSignal(request.Kind == BasicRegressionKind.Linear ? "LinearModel" : "GLM");
        try { return PortableOutputCodec.WriteDocument(BasicRegressionWorkerContract.Compute(request)); }
        finally { CoreServices.Logger = preceding; }
    }

    [JSImport("fitEntered", "beshstat.gee.worker")]
    private static partial void FitEntered();

    [JSImport("fitFinished", "beshstat.gee.worker")]
    private static partial void FitFinished();

    private sealed class FitSignal(string fitName = "GEE") : IAppLogger
    {
        private readonly string start = fitName + ".Fit start.";
        private readonly string end = fitName + ".Fit completed.";

        public void Debug(string message)
        {
            if (message.StartsWith(start, StringComparison.Ordinal)) FitEntered();
            else if (message.StartsWith(end, StringComparison.Ordinal)) FitFinished();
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
