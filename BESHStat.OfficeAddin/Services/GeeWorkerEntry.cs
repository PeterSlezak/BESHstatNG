using System.Buffers;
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
        Phase("decode-start");
        try { request = GeeWorkerContract.Decode(wire); }
        catch (JsonException) { return string.Empty; }
        return RunPrepared(request);
    }

    private sealed class InputFragment : ReadOnlySequenceSegment<byte>
    {
        internal InputFragment(byte[] bytes, InputFragment? previous)
        {
            Memory = bytes;
            if (previous is null) return;
            RunningIndex = previous.RunningIndex + previous.Memory.Length;
            previous.Next = this;
        }
    }

    private static InputFragment? firstFragment, lastFragment;
    private static int receivedFragments;
    private static WorksheetResultPageCursor? worksheetPages;
    private static CorrespondenceTransferTiming? correspondenceTiming;
    private static bool worksheetUsesBrowserDigests;

    [JSExport]
    internal static bool WorksheetUsesBrowserDigests() => worksheetUsesBrowserDigests;

    [JSExport]
    internal static void EnableCorrespondenceTransferTiming() => correspondenceTiming = new();

    [JSExport]
    internal static string CollectCorrespondenceTransferTiming()
    {
        var timing = correspondenceTiming;
        correspondenceTiming = null;
        return timing?.ToJson() ?? "";
    }

    [JSExport]
    internal static bool AppendGeeInput(int sequence, string base64)
    {
        if (sequence != receivedFragments || base64.Length is < 4 or > 699052 ||
            lastFragment is { } preceding && preceding.Memory.Length != GeeWorkerContract.FragmentBytes)
            return false;
        byte[] bytes;
        try { bytes = Convert.FromBase64String(base64); }
        catch (FormatException) { return false; }
        var consumed = lastFragment is null ? 0 : lastFragment.RunningIndex + lastFragment.Memory.Length;
        if (bytes.Length is 0 or > GeeWorkerContract.FragmentBytes || consumed + bytes.Length > GeeWorkerContract.MaximumEncodedBytes)
            return false;
        lastFragment = new InputFragment(bytes, lastFragment);
        firstFragment ??= lastFragment;
        receivedFragments++;
        return true;
    }

    [JSExport]
    internal static bool FinishGeeInput(int count, string operation)
    {
        Phase("decode-start");
        GeeWorkerRequest request;
        try
        {
            if (count != receivedFragments || firstFragment is null || lastFragment is null ||
                !Guid.TryParseExact(operation, "N", out _)) return false;
            request = GeeWorkerContract.DecodeFragments(new(firstFragment, 0, lastFragment, lastFragment.Memory.Length));
        }
        catch (JsonException) { return false; }
        finally { firstFragment = lastFragment = null; receivedFragments = 0; }
        RunPrepared(request, operation);
        return true;
    }

    private static string RunPrepared(GeeWorkerRequest request, string? operation = null)
    {
        Phase("decode-end");
        var preceding = CoreServices.Logger;
        CoreServices.Logger = new FitSignal();
        try
        {
            Phase("prepare-start");
            var report = GeeWorkerContract.Compute(request, () => Phase("prepare-end"));
            Phase("encode-start");
            var result = "";
            if (operation is null) result = GeeWorkerContract.EncodeResult(report);
            else
            {
                var receipt = new OutputDiagnosticArtifact(CompetingRiskResultPages.GeeReceiptId,
                    OutputDiagnosticSeverity.Warning, AnalysisIds.Gee, operation, "execution");
                CompetingRiskResultPages.Send(new OutputDocument(report.Artifacts.Append(receipt)),
                    CompetingRiskResultPages.GeeReceiptId, ResultPage);
            }
            Phase("encode-end");
            return result;
        }
        finally { CoreServices.Logger = preceding; }
    }

    [JSExport]
    internal static string RunCategoricalLogit(string wire)
    {
        (CategoricalLogitWorkerRequest Request, CategoricalLogitOptions Options) input;
        try { input = CategoricalLogitWorkerContract.Decode(wire); }
        catch (JsonException) { return string.Empty; }
        return CategoricalLogitWorkerContract.EncodeResult(ComputeCategoricalLogit(input));
    }

    private static OutputDocument ComputeCategoricalLogit((CategoricalLogitWorkerRequest Request, CategoricalLogitOptions Options) input)
    {
        var preceding = CoreServices.Logger;
        var fitName = input.Options.Kind == CategoricalLogitKind.Ordinal ? "OrdinalLogitModel" : "MultinomialLogtModel";
        CoreServices.Logger = new FitSignal(fitName);
        try { return CategoricalLogitWorkerContract.Compute(input.Request, input.Options); }
        finally { CoreServices.Logger = preceding; }
    }

    [JSExport]
    internal static string RunBasicRegression(string wire)
    {
        BasicRegressionWorkerRequest request;
        try { request = BasicRegressionWorkerContract.Decode(wire); }
        catch (JsonException) { return string.Empty; }
        return PortableOutputCodec.WriteDocument(ComputeBasicRegression(request));
    }

    private static OutputDocument ComputeBasicRegression(BasicRegressionWorkerRequest request)
    {
        if (request.Selection is not null && OperatingSystem.IsBrowser())
        {
            FitEntered();
            try { return BasicRegressionWorkerContract.Compute(request, FitProgress); }
            finally { FitFinished(); }
        }
        var preceding = CoreServices.Logger;
        CoreServices.Logger = request.Kind switch
        {
            BasicRegressionKind.Linear => new FitSignal("LinearModel"),
            BasicRegressionKind.NegativeBinomial2 => new FitSignal("NB2 Office fit started.", "NB2 Office fit finished."),
            BasicRegressionKind.ZeroInflatedPoisson => new FitSignal("ZIP Office fit started.", "ZIP Office fit finished."),
            _ => new FitSignal("GLM")
        };
        try { return BasicRegressionWorkerContract.Compute(request); }
        finally { CoreServices.Logger = preceding; }
    }

    [JSExport]
    internal static string RunNormality(string wire)
    {
        NormalityWorkerRequest request;
        try { request = NormalityWorkerContract.Decode(wire); }
        catch (JsonException) { return string.Empty; }
        return PortableOutputCodec.WriteDocument(ComputeNormality(request));
    }

    private static OutputDocument ComputeNormality(NormalityWorkerRequest request)
    {
        FitEntered();
        var document = NormalityWorkerContract.Compute(request);
        FitFinished();
        return document;
    }

    private static OutputDocument ComputeDistribution(DistributionWorkerRequest request)
    {
        FitEntered();
        var result = DistributionWorkerContract.Compute(request);
        FitFinished();
        return result;
    }

    private static OutputDocument ComputeDistributionCurve(DistributionCurveWorkerRequest request)
    {
        FitEntered();
        var result = DistributionCurveWorkerContract.Compute(request);
        FitFinished();
        return result;
    }

    private static OutputDocument ComputeGraphics(GraphicsWorkerRequest request)
    {
        if (OperatingSystem.IsBrowser()) FitEntered();
        try { return GraphicsWorkerContract.Compute(request); }
        finally { if (OperatingSystem.IsBrowser()) FitFinished(); }
    }

    private static OutputDocument ComputePolar(PolarWorkerRequest request)
    {
        if (OperatingSystem.IsBrowser()) FitEntered();
        try { return PolarWorkerContract.Compute(request); }
        finally { if (OperatingSystem.IsBrowser()) FitFinished(); }
    }

    private static OutputDocument ComputeSankey(SankeyWorkerRequest request)
    {
        if (OperatingSystem.IsBrowser()) FitEntered();
        try { return SankeyWorkerContract.Compute(request); }
        finally { if (OperatingSystem.IsBrowser()) FitFinished(); }
    }

    private static OutputDocument ComputeMultivariate(MultivariateWorkerRequest request)
    {
        var browser = OperatingSystem.IsBrowser();
        if (browser) FitEntered();
        var result = MultivariateWorkerContract.Compute(request, fitProgress: browser ? FitProgress : null);
        if (browser) FitFinished();
        return result;
    }

    [JSExport]
    internal static string RunBlocked(string wire)
    {
        BlockedWorkerRequest request;
        try { request = BlockedWorkerContract.Decode(wire); }
        catch (JsonException) { return string.Empty; }
        return PortableOutputCodec.WriteDocument(ComputeBlocked(request));
    }

    private static OutputDocument ComputeKruskalWallis(KruskalWallisWorkerInput request)
    {
        if (OperatingSystem.IsBrowser()) FitEntered();
        var output = KruskalWallisWorkerContract.Compute(request);
        if (OperatingSystem.IsBrowser()) FitFinished();
        return output;
    }

    private static OutputDocument ComputeBlocked(BlockedWorkerRequest request)
    {
        var started = false;
        var document = BlockedWorkerContract.Compute(request, () => { started = true; FitEntered(); });
        if (started) FitFinished();
        return document;
    }

    [JSExport]
    internal static string RunSurvival(string wire)
    {
        SurvivalWorkerRequest request;
        try { request = SurvivalWorkerContract.Decode(wire); }
        catch (JsonException) { return string.Empty; }
        return PortableOutputCodec.WriteDocument(ComputeSurvival(request));
    }

    private static OutputDocument ComputeSurvival(SurvivalWorkerRequest request)
    {
        var started = false;
        var document = SurvivalWorkerContract.Compute(request, () => { started = true; FitEntered(); });
        if (started) FitFinished();
        return document;
    }

    private static readonly FineGrayProjectionCache CompetingRiskCache = new();

    [JSExport]
    internal static bool RunCompetingRisk(string wire)
    {
        CompetingRiskWorkerRequest request;
        try { request = CompetingRiskWorkerContract.Decode(wire); }
        catch (JsonException) { return false; }
        return RunCompetingRiskPrepared(request);
    }

    [JSExport]
    internal static bool FinishCompetingRiskInput(int count)
    {
        CompetingRiskWorkerRequest request;
        Phase("decode-start");
        try
        {
            if (count != receivedFragments || firstFragment is null || lastFragment is null) return false;
            request = CompetingRiskWorkerContract.DecodeFragments(new(firstFragment, 0, lastFragment, lastFragment.Memory.Length));
        }
        catch (JsonException) { return false; }
        finally { firstFragment = lastFragment = null; receivedFragments = 0; }
        Phase("decode-end");
        return RunCompetingRiskPrepared(request);
    }

    private static bool RunCompetingRiskPrepared(CompetingRiskWorkerRequest request)
    {
        var entered = false;
        var projection = false;
        try
        {
            Phase("prepare-start");
            var document = CompetingRiskWorkerContract.Compute(request, cache: CompetingRiskCache,
                started: reused =>
                {
                    entered = true;
                    projection = reused;
                    Phase("prepare-end");
                    if (reused) ProjectionEntered();
                    else FitEntered();
                });
            if (entered && !projection) { entered = false; FitFinished(); }
            Phase("encode-start");
            CompetingRiskWorkerContract.SendResultPages(document, ResultPage);
            Phase("encode-end");
            return true;
        }
        finally { if (entered && !projection) FitFinished(); }
    }

    [JSExport]
    internal static string RunCox(string wire)
    {
        CoxWorkerRequest request;
        try { request = CoxWorkerContract.Decode(wire); }
        catch (JsonException) { return string.Empty; }
        return PortableOutputCodec.WriteDocument(ComputeCox(request));
    }

    private static OutputDocument ComputeCox(CoxWorkerRequest request)
    {

        var preceding = CoreServices.Logger;
        var signal = new FitSignal("COX.Fit start.", "GLM.Fit completed.");
        CoreServices.Logger = signal;
        try { return CoxWorkerContract.Compute(request); }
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
        return PortableOutputCodec.WriteDocument(ComputeMmrm(request));
    }

    private static OutputDocument ComputeMmrm(MmrmWorkerRequest request)
    {

        var preceding = CoreServices.Logger;
        var signal = new FitSignal("MixedModelEngine.Fit start.", "MixedModelEngine.Fit completed.", useInfo: true);
        CoreServices.Logger = signal;
        try { return MmrmWorkerContract.Compute(request); }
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
        return PortableOutputCodec.WriteDocument(ComputeLmm(request));
    }

    private static OutputDocument ComputeLmm(LmmWorkerRequest request)
    {

        var preceding = CoreServices.Logger;
        var signal = new FitSignal("MixedModelEngine.Fit start.", "MixedModelEngine.Fit completed.", useInfo: true);
        CoreServices.Logger = signal;
        try { return LmmWorkerContract.Compute(request); }
        finally
        {
            signal.Complete();
            CoreServices.Logger = preceding;
        }
    }

    [JSExport]
    internal static int FinishWorksheetInput(int count, string operation, string workflow)
    {
        if (worksheetPages is not null) return 0;
        if (OperatingSystem.IsBrowser()) Phase("decode-start");
        Func<OutputDocument> compute;
        try
        {
            if (count != receivedFragments || firstFragment is null || lastFragment is null ||
                !Guid.TryParseExact(operation, "N", out _) || !WorksheetWorkerRequest.Supports(workflow))
                return 0;
            var bytes = new ReadOnlySequence<byte>(firstFragment, 0, lastFragment, lastFragment.Memory.Length);
            compute = workflow switch
            {
                "categorical-logit" => Prepare(CategoricalLogitWorkerContract.DecodeFragments(bytes), ComputeCategoricalLogit),
                "basic-regression" => Prepare(BasicRegressionWorkerContract.DecodeFragments(bytes), ComputeBasicRegression),
                "normality" => Prepare(NormalityWorkerContract.DecodeFragments(bytes), ComputeNormality),
                DistributionWorkerContract.Workflow => Prepare(DistributionWorkerContract.DecodeFragments(bytes), ComputeDistribution),
                DistributionCurveWorkerContract.Workflow => Prepare(DistributionCurveWorkerContract.DecodeFragments(bytes), ComputeDistributionCurve),
                GraphicsWorkerContract.Workflow => Prepare(GraphicsWorkerContract.DecodeFragments(bytes), ComputeGraphics),
                PolarWorkerContract.Workflow => Prepare(PolarWorkerContract.DecodeFragments(bytes), ComputePolar),
                SankeyWorkerContract.Workflow => Prepare(SankeyWorkerContract.DecodeFragments(bytes), ComputeSankey),
                MultivariateWorkerContract.Workflow => Prepare(MultivariateWorkerContract.DecodeFragments(bytes), ComputeMultivariate),
                ManovaWorkerContract.Workflow => Prepare(ManovaWorkerContract.DecodeFragments(bytes), ComputeManova),
                AncovaWorkerContract.Workflow => Prepare(AncovaWorkerContract.DecodeFragments(bytes), ComputeAncova),
                NcaWorkerContract.Workflow => Prepare(NcaWorkerContract.DecodeFragments(bytes), NcaWorkerContract.Compute),
                SpcWorkerContract.Workflow => Prepare(SpcWorkerContract.DecodeFragments(bytes), ComputeSpc),
                PsmWorkerContract.Workflow => Prepare(PsmWorkerContract.DecodeFragments(bytes), ComputePsm),
                "blocked" => Prepare(BlockedWorkerContract.DecodeFragments(bytes), ComputeBlocked),
                KruskalWallisWorkerContract.Workflow => Prepare(KruskalWallisWorkerContract.Decode(bytes), ComputeKruskalWallis),
                "survival" => Prepare(SurvivalWorkerContract.DecodeFragments(bytes), ComputeSurvival),
                "cox" => Prepare(CoxWorkerContract.DecodeFragments(bytes), ComputeCox),
                "mmrm" => Prepare(MmrmWorkerContract.DecodeFragments(bytes), ComputeMmrm),
                "lmm" => Prepare(LmmWorkerContract.DecodeFragments(bytes), ComputeLmm),
                _ => throw new JsonException()
            };
        }
        catch (JsonException) { return 0; }
        finally { firstFragment = lastFragment = null; receivedFragments = 0; }
        if (OperatingSystem.IsBrowser())
        {
            Phase("decode-end");
            Phase("prepare-start");
        }
        var report = compute();
        if (OperatingSystem.IsBrowser())
        {
            Phase("prepare-end");
            Phase("encode-start");
        }
        var receipt = new OutputDiagnosticArtifact(CompetingRiskResultPages.WorksheetReceiptId,
            OutputDiagnosticSeverity.Warning, workflow, operation, "execution");
        WorksheetResultPageCursor PreparePages(OutputDocument output)
        {
            worksheetUsesBrowserDigests = OperatingSystem.IsBrowser() && workflow == MultivariateWorkerContract.Workflow &&
                output.Artifacts.OfType<OutputTableArtifact>().Any(table => table.IsCompact);
            return new(CompetingRiskResultPages.Encode(new OutputDocument(output.Artifacts.Append(receipt)), receipt.Id,
                correspondenceTiming, worksheetUsesBrowserDigests));
        }
        WorksheetResultPageCursor pages;
        try { pages = PreparePages(report); }
        catch (CorrespondenceReportCapacityException)
        {
            // The compact plan is sized before its first page is exposed. A held report
            // therefore produces the established diagnostic receipt without a partial result.
            pages = PreparePages(CorrespondenceApplicationService.RetainedCapacityDiagnostic());
        }
        if (!pages.IsClosed) worksheetPages = pages;
        return pages.Count;
    }

    [JSExport]
    internal static string TakeWorksheetResultPage(int sequence)
    {
        var pages = worksheetPages;
        if (pages is null) return string.Empty;
        try { return pages.Take(sequence); }
        finally { if (pages.IsClosed) worksheetPages = null; }
    }

    private static readonly ManovaWorkerSession manovaSession = new();

    private static OutputDocument ComputeManova(ManovaWorkerRequest request)
    {
        var fitting = OperatingSystem.IsBrowser() && !request.ValidateOnly && request.Source is not null;
        if (fitting) FitEntered();
        else if (OperatingSystem.IsBrowser()) ProjectionEntered();
        try { return manovaSession.Run(request); }
        finally { if (fitting) FitFinished(); }
    }

    private static OutputDocument ComputeAncova(AncovaWorkerRequest request)
    {
        if (OperatingSystem.IsBrowser()) FitEntered();
        try { return AncovaWorkerContract.Compute(request); }
        finally { if (OperatingSystem.IsBrowser()) FitFinished(); }
    }

    private static OutputDocument ComputeSpc(SpcWorkerRequest request)
    {
        if (OperatingSystem.IsBrowser()) FitEntered();
        try { return SpcWorkerContract.Compute(request); }
        finally { if (OperatingSystem.IsBrowser()) FitFinished(); }
    }

    private static OutputDocument ComputePsm(PsmWorkerRequest request)
    {
        if (OperatingSystem.IsBrowser()) FitEntered();
        try
        {
            return PsmWorkerContract.Compute(request, progress: completed =>
            {
                if (OperatingSystem.IsBrowser()) FitProgress(completed);
            });
        }
        finally { if (OperatingSystem.IsBrowser()) FitFinished(); }
    }

    private static Func<OutputDocument> Prepare<T>(T request, Func<T, OutputDocument> compute) =>
        () => compute(request);

    [JSImport("resultPage", "beshstat.gee.worker")]
    private static partial void ResultPage(int sequence, int total, string document);

    [JSImport("fitEntered", "beshstat.gee.worker")]
    private static partial void FitEntered();

    [JSImport("fitProgress", "beshstat.gee.worker")]
    private static partial void FitProgress(int completed);

    [JSImport("phase", "beshstat.gee.worker")]
    private static partial void Phase(string phase);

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
