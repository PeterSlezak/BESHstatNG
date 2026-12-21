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

    private static readonly FineGrayProjectionCache CompetingRiskCache = new();

    [JSExport]
    internal static string RunCompetingRisk(string wire)
    {
        CompetingRiskWorkerRequest request;
        try { request = CompetingRiskWorkerContract.Decode(wire); }
        catch (JsonException) { return string.Empty; }
        var entered = false;
        var projection = false;
        try
        {
            return PortableOutputCodec.WriteDocument(CompetingRiskWorkerContract.Compute(request, cache: CompetingRiskCache,
                started: reused =>
                {
                    entered = true;
                    projection = reused;
                    if (reused) ProjectionEntered();
                    else FitEntered();
                }));
        }
        finally { if (entered && !projection) FitFinished(); }
    }

    [JSExport]
    internal static string RunCox(string wire)
    {
        CoxWorkerRequest request;
        try { request = CoxWorkerContract.Decode(wire); }
        catch (JsonException) { return string.Empty; }

        var preceding = CoreServices.Logger;
        var signal = new FitSignal("COX.Fit start.", "GLM.Fit completed.");
        CoreServices.Logger = signal;
        try { return PortableOutputCodec.WriteDocument(CoxWorkerContract.Compute(request)); }
        finally
        {
            signal.Complete();
            CoreServices.Logger = preceding;
        }
    }

    [JSExport]
    internal static string RunMmrm(string wire)
    {
        MmrmWorkerRequest request;
        try { request = MmrmWorkerContract.Decode(wire); }
        catch (JsonException) { return string.Empty; }

        var preceding = CoreServices.Logger;
        var signal = new FitSignal("MixedModelEngine.Fit start.", "MixedModelEngine.Fit completed.", useInfo: true);
        CoreServices.Logger = signal;
        try { return PortableOutputCodec.WriteDocument(MmrmWorkerContract.Compute(request)); }
        finally
        {
            signal.Complete();
            CoreServices.Logger = preceding;
        }
    }

    [JSExport]
    internal static string RunLmm(string wire)
    {
        LmmWorkerRequest request;
        try { request = LmmWorkerContract.Decode(wire); }
        catch (JsonException) { return string.Empty; }

        var preceding = CoreServices.Logger;
        var signal = new FitSignal("MixedModelEngine.Fit start.", "MixedModelEngine.Fit completed.", useInfo: true);
        CoreServices.Logger = signal;
        try { return PortableOutputCodec.WriteDocument(LmmWorkerContract.Compute(request)); }
        finally
        {
            signal.Complete();
            CoreServices.Logger = preceding;
        }
    }

    [JSImport("fitEntered", "beshstat.gee.worker")]
    private static partial void FitEntered();

    [JSImport("projectionEntered", "beshstat.gee.worker")]
    private static partial void ProjectionEntered();

    [JSImport("fitFinished", "beshstat.gee.worker")]
    private static partial void FitFinished();

    private sealed class FitSignal(string start, string end, bool useInfo = false) : IAppLogger
    {
        private bool hasEntered;
        private bool hasFinished;

        public FitSignal(string fitName = "GEE") : this(fitName + ".Fit start.", fitName + ".Fit completed.") { }

        public void Debug(string message)
        {
            if (!useInfo) Observe(message);
        }

        private void Observe(string message)
        {
            if (message.StartsWith(start, StringComparison.Ordinal))
            {
                hasEntered = true;
                FitEntered();
            }
            else if (message.StartsWith(end, StringComparison.Ordinal)) Complete();
        }

        public void Complete()
        {
            if (!hasEntered || hasFinished) return;
            hasFinished = true;
            FitFinished();
        }

        public void Info(string message)
        {
            if (useInfo) Observe(message);
        }
        public void Warn(string message) { }
        public void Trace(string message) { }
        public void Error(string message) { }
        public void Error(Exception ex, string? message = null) { }
        public void WriteError(string message) { }
        public void WriteError(Exception ex, string message) { }
        public void Dispose() { }
    }
}
