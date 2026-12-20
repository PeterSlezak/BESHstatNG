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
        CoreServices.Logger = request.Kind switch
        {
            BasicRegressionKind.Linear => new FitSignal("LinearModel"),
            BasicRegressionKind.NegativeBinomial2 => new FitSignal("NB2 Office fit started.", "NB2 Office fit finished."),
            BasicRegressionKind.ZeroInflatedPoisson => new FitSignal("ZIP Office fit started.", "ZIP Office fit finished."),
            _ => new FitSignal("GLM")
        };
        try { return PortableOutputCodec.WriteDocument(BasicRegressionWorkerContract.Compute(request)); }
        finally { CoreServices.Logger = preceding; }
    }

    [JSExport]
    internal static string RunNormality(string wire)
    {
        NormalityWorkerRequest request;
        try { request = NormalityWorkerContract.Decode(wire); }
        catch (JsonException) { return string.Empty; }
        FitEntered();
        var document = NormalityWorkerContract.Compute(request);
        FitFinished();
        return PortableOutputCodec.WriteDocument(document);
    }

    [JSExport]
    internal static string RunBlocked(string wire)
    {
        BlockedWorkerRequest request;
        try { request = BlockedWorkerContract.Decode(wire); }
        catch (JsonException) { return string.Empty; }
        var started = false;
        var document = BlockedWorkerContract.Compute(request, () => { started = true; FitEntered(); });
        if (started) FitFinished();
        return PortableOutputCodec.WriteDocument(document);
    }

    [JSExport]
    internal static string RunSurvival(string wire)
    {
        SurvivalWorkerRequest request;
        try { request = SurvivalWorkerContract.Decode(wire); }
        catch (JsonException) { return string.Empty; }
        var started = false;
        var document = SurvivalWorkerContract.Compute(request, () => { started = true; FitEntered(); });
        if (started) FitFinished();
        return PortableOutputCodec.WriteDocument(document);
    }

    [JSImport("fitEntered", "beshstat.gee.worker")]
    private static partial void FitEntered();

    [JSImport("fitFinished", "beshstat.gee.worker")]
    private static partial void FitFinished();

    private sealed class FitSignal(string start, string end) : IAppLogger
    {
        public FitSignal(string fitName = "GEE") : this(fitName + ".Fit start.", fitName + ".Fit completed.") { }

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
