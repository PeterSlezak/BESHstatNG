using global::BESHStatNG.Core;
using BESHStat.OfficeAddin.Infrastructure;
using BESHStat.OfficeAddin.Components;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using BESHStatNG.Core.AppInfrastructure;
using BESHStatNG.Core.Multivariate;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.JSInterop;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System.Buffers;
using System.Text;
using System.Text.Json;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class WorkbookAdapterTests
{
    [TestMethod]
    public async Task FactorReviewUsesCompleteBudgetedRowsRequiresConsentAndRejectsLateSources()
    {
        var transport = NumericTransport();
        var shape = SpreadsheetRangeReference.FromAddress("F12:G21", "Synthetic");
        shape.WorksheetId = "synthetic";
        var host = new ReviewSourceHost { Reference = shape };
        var preferences = PreferenceSnapshot.Normalize(new PreferenceData { WorksheetInputCells = "13", WorksheetOutputCells = "1" }).Snapshot;
        await using var workbook = new WorkbookAdapter(new Ready(), transport);
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.FactorAnalysis);
        using var draft = new FactorInputOptionDraft();
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host, preferences: preferences);
        state.SetInterpretation(SpreadsheetGroupedOrientation.GroupsInColumns, SpreadsheetHeaderMode.None);

        Assert.AreEqual(0, transport.PayloadCells);
        await state.ValidateAsync();
        Assert.IsTrue(state.RequiresInputConsent);
        Assert.IsNull(state.FactorInputSummary);
        Assert.AreEqual(12, transport.PayloadCells);
        CollectionAssert.AreEqual(new[] { "F12:G17" }, transport.Addresses.ToArray());
        await state.ConfirmReducedInputAsync(false);
        Assert.IsNull(state.FactorInputSummary);
        Assert.IsFalse(state.RequiresInputConsent);

        await state.ValidateAsync();
        await state.ConfirmReducedInputAsync(true);
        Assert.AreEqual("workbook.ok", state.Code);
        Assert.IsNotNull(state.FactorInputSummary);
        CollectionAssert.AreEqual(Enumerable.Range(12, 6).ToArray(), state.FactorInputSummary.RetainedRows.ToArray());
        Assert.AreEqual("Review.xlsx", state.FactorInputSummary.WorkbookDisplayName);
        Assert.AreEqual("physical-book", state.FactorInputSummary.WorkbookId);
        Assert.AreEqual("synthetic", state.FactorInputSummary.WorksheetId);
        Assert.AreEqual("F12:G17", state.FactorInputSummary.SourceAddress);

        state.InputReference.Edit("'Synthetic'!F13:G21");
        Assert.IsNull(state.FactorInputSummary);
        await state.ValidateAsync();
        host.PauseCheck = new(TaskCreationOptions.RunContinuationsAsynchronously);
        var paused = state.ConfirmReducedInputAsync(true);
        Assert.IsTrue(state.Busy);
        state.Cancel();
        host.PauseCheck.SetResult(new() { Code = "workbook.ok" });
        await paused;
        Assert.AreEqual("user.cancelled", state.Code);
        Assert.IsNull(state.FactorInputSummary);
        host.PauseCheck = null;
        host.ChangeDocument();
        await state.ValidateAsync();
        host.CheckCode = "user.document-changed";
        await state.ConfirmReducedInputAsync(true);
        Assert.AreEqual("user.document-changed", state.Code);
        Assert.IsNull(state.FactorInputSummary);
        host.CheckCode = "workbook.ok";
        await state.ValidateAsync();
        await state.ConfirmReducedInputAsync(true);
        Assert.IsNotNull(state.FactorInputSummary);
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanRequestWrite);
        await state.WriteResultsAsync();
        Assert.AreEqual(0, host.Inspections);
        Assert.AreEqual(0, transport.Writes);
        state.Reset();
        Assert.IsNull(state.FactorInputSummary);
        Assert.AreEqual(SpreadsheetHeaderMode.Required, state.Header);
    }

    [TestMethod]
    public async Task FactorRunAcquiresAndConfirmsItsOwnCompletePrefixAfterReview()
    {
        var transport = NumericTransport();
        var shape = SpreadsheetRangeReference.FromAddress("F12:G21", "Synthetic");
        shape.WorksheetId = "synthetic";
        var host = new ReviewSourceHost { Reference = shape };
        var settings = PreferenceSnapshot.Normalize(new PreferenceData { WorksheetInputCells = "13" }).Snapshot;
        await using var workbook = new WorkbookAdapter(new Ready(), transport);
        using var draft = new FactorInputOptionDraft
        {
            Extraction = FactorAnalysisExtractionMethod.PrincipalComponents,
            Rotation = FactorAnalysisRotationMethod.None
        };
        draft.SetRetentionValue("1", System.Globalization.CultureInfo.InvariantCulture);
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.FactorAnalysis),
            draft, workbook, host, preferences: settings);
        state.SetInterpretation(SpreadsheetGroupedOrientation.GroupsInColumns, SpreadsheetHeaderMode.None);

        await state.ValidateAsync();
        await state.ConfirmReducedInputAsync(true);
        Assert.IsNotNull(state.FactorInputSummary);
        Assert.IsNull(state.PreparedDocument);
        await state.RunAsync();
        Assert.IsTrue(state.RequiresInputConsent);
        Assert.IsNull(state.FactorInputSummary);
        Assert.IsNull(state.PreparedDocument);
        Assert.AreEqual(24, transport.PayloadCells);

        host.CheckCode = "user.document-changed";
        await state.ConfirmReducedInputAsync(true);
        Assert.IsNull(state.PreparedDocument);
        Assert.AreEqual("user.document-changed", state.Code);
        host.CheckCode = "workbook.ok";
        await state.RunAsync();
        await state.ConfirmReducedInputAsync(true);
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsTrue(state.CanRequestWrite);
        var document = state.PreparedDocument!;
        Assert.AreEqual(36, transport.PayloadCells);
        Assert.IsTrue(transport.Addresses.All(address => address == "F12:G17"));
        var data = document.Artifacts.OfType<OutputTableArtifact>().Single(a => a.Id == FactorReport.DataTableId).Model.Values;
        CollectionAssert.AreEqual(Enumerable.Range(12, 6).ToArray(),
            Enumerable.Range(2, 6).Select(i => Convert.ToInt32(data[i, 0])).ToArray());
        var source = document.Artifacts.OfType<OutputTableArtifact>().Single(a => a.Id == "factor-source").Model.Values;
        Assert.AreEqual("Review.xlsx", source[2, 1]);
        Assert.AreEqual(10, source[5, 1]);
        Assert.AreEqual(6, source[7, 1]);
        Assert.IsTrue(document.Artifacts.OfType<OutputDiagnosticArtifact>().Any(a => a.Code == "factor.input-truncated"));
        Assert.AreEqual(0, host.Inspections);
        Assert.AreEqual(0, transport.Writes);
    }

    [DataTestMethod]
    [DataRow(true)]
    [DataRow(false)]
    public async Task FactorAndDiscriminantReviewReportWhenInputCannotAdmitAWholeRow(bool factor)
    {
        var transport = NumericTransport();
        var shape = SpreadsheetRangeReference.FromAddress("F12:G21", "Synthetic");
        shape.WorksheetId = "synthetic";
        var host = new ReviewSourceHost { Reference = shape };
        var descriptor = AnalysisCatalog.GetById(factor ? AnalysisIds.FactorAnalysis : AnalysisIds.DiscriminantAnalysis);
        var settings = PreferenceSnapshot.Normalize(new PreferenceData { WorksheetInputCells = "1" }).Snapshot;
        using var draft = new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        await using var workbook = new WorkbookAdapter(new Ready(), transport);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host, preferences: settings);
        await state.ValidateAsync();
        Assert.AreEqual("input.validation-failed", state.Code);
        Assert.IsNotNull(state.InputTruncationNotice);
        Assert.IsFalse(state.RequiresInputConsent);
        Assert.IsNull(state.PreparedDocument);
        Assert.IsNull(state.ReviewedMultivariateSource);
        Assert.AreEqual(0, transport.PayloadCells);
        Assert.AreEqual(0, host.Inspections);
    }

    [TestMethod]
    public async Task DiscriminantRunRequiresItsOwnPrefixConsentAndRejectsLateSources()
    {
        var transport = NumericTransport();
        var numeric = transport.ReadReference!;
        var source = DiscriminantOfficeRunTests.Cases(quadratic: false, origin: 1e9);
        transport.ReadReference = reference =>
        {
            var (metadata, rows) = numeric(reference);
            for (int i = 0; i < rows.Count; i++)
                for (int j = 0; j < reference.ColumnCount; j++)
                {
                    var cell = source.Rows[reference.StartRow + i - 12][j];
                    rows[i][j] = new() { Kind = cell.Kind, TextValue = cell.TextValue ?? "",
                        NumberValue = cell.NumberValue, NumberFormat = "General", NativeErrorCode = "" };
                }
            return (metadata, rows);
        };
        var shape = SpreadsheetRangeReference.FromAddress("F12:H21", "Synthetic");
        shape.WorksheetId = "synthetic";
        var host = new ReviewSourceHost { Reference = shape };
        var settings = PreferenceSnapshot.Normalize(new PreferenceData { WorksheetInputCells = "22" }).Snapshot;
        await using var workbook = new WorkbookAdapter(new Ready(), transport);
        using var draft = new DiscriminantInputOptionDraft { Label = "3", ValidationMode = DiscriminantValidationMode.LeaveOneOut };
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.DiscriminantAnalysis),
            draft, workbook, host, preferences: settings);
        await state.ValidateAsync();
        Assert.IsTrue(state.RequiresInputConsent);
        Assert.IsNull(state.DiscriminantInputSummary);
        await state.ConfirmReducedInputAsync(true);
        Assert.IsNotNull(state.DiscriminantInputSummary);
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanRequestWrite);
        await state.RunAsync();
        Assert.IsTrue(state.RequiresInputConsent);
        Assert.IsNull(state.Preview);
        await state.ConfirmReducedInputAsync(false);
        Assert.AreEqual("input.truncation-declined", state.Code);
        Assert.IsNull(state.PreparedDocument);

        await state.RunAsync();
        host.PauseCheck = new(TaskCreationOptions.RunContinuationsAsynchronously);
        var pending = state.ConfirmReducedInputAsync(true);
        Assert.IsTrue(state.Busy);
        state.Cancel();
        host.PauseCheck.SetResult(new() { Code = "workbook.ok" });
        await pending;
        Assert.AreEqual("user.cancelled", state.Code);
        Assert.IsNull(state.PreparedDocument);
        host.PauseCheck = null;
        await state.RunAsync();
        host.CheckCode = "user.document-changed";
        await state.ConfirmReducedInputAsync(true);
        Assert.AreEqual("user.document-changed", state.Code);
        Assert.IsNull(state.PreparedDocument);
        host.CheckCode = "workbook.ok";
        await state.RunAsync();
        await state.ConfirmReducedInputAsync(true);
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsTrue(state.CanRequestWrite);
        Assert.AreEqual(105, transport.PayloadCells);
        Assert.IsTrue(transport.Addresses.All(address => address == "F12:H18"));
        var document = state.PreparedDocument!;
        var table = document.Artifacts.OfType<OutputTableArtifact>().Single(a => a.Id == "discriminant-source").Model.Values;
        Assert.AreEqual("Review.xlsx", table[2, 1]);
        Assert.AreEqual("F12:H18", table[4, 1]);
        Assert.AreEqual(10, table[5, 1]);
        Assert.AreEqual(7, table[7, 1]);
        const double defaultRidge = 1e-8;
        const double tolerance = 1e-10;
        var cases = document.Artifacts.OfType<OutputTableArtifact>()
            .Single(a => a.Id == DiscriminantReport.TrainingCasesTableId).Model.Values;
        Assert.AreEqual("A", cases[2, 3]);
        Assert.AreEqual(1 / (1 + Math.Exp(-4 / (1 + defaultRidge))), Convert.ToDouble(cases[2, 4]), tolerance);
        var held = document.Artifacts.OfType<OutputTableArtifact>()
            .Single(a => a.Id == DiscriminantReport.ValidationCasesTableId).Model.Values;
        double heldVariance = 5d / 6d + defaultRidge;
        double distanceA = 2.25 / heldVariance, distanceB = 9 / heldVariance;
        Assert.AreEqual("A", held[2, 3]);
        Assert.AreEqual(1 / (1 + 1.5 * Math.Exp((distanceA - distanceB) / 2)), Convert.ToDouble(held[2, 4]), tolerance);
        Assert.AreEqual(distanceA, Convert.ToDouble(held[2, 7]), tolerance);
        Assert.AreEqual(distanceB, Convert.ToDouble(held[2, 8]), tolerance);
        var canonical = document.Artifacts.OfType<OutputTableArtifact>()
            .Single(a => a.Id == "discriminant-canonical-summary").Model.Values;
        Assert.AreEqual(1.5 / (1 + defaultRidge), Convert.ToDouble(canonical[2, 1]), tolerance);
        Assert.IsTrue(document.Artifacts.OfType<OutputDiagnosticArtifact>().Any(a => a.Code == "discriminant.input-truncated"));
        Assert.AreEqual(0, host.Inspections);
        Assert.AreEqual(0, transport.Writes);
    }

    [DataTestMethod]
    [DataRow("en-US", "Multivariate results", "Survival results", "Affected worksheet rows")]
    [DataRow("sk-SK", "Výsledky viacrozmernej analýzy", "Výsledky analýzy prežitia", "Dotknuté riadky hárka")]
    public async Task MultivariateCaptionCoversPreparedClusteringFaultAndRecoveredFit(string locale, string heading,
        string survivalHeading, string affectedRows)
    {
        var transport = NumericTransport();
        var fixture = new double[][] { [0, 0], [99, 99], [2, 2], [3, 3] };
        var numeric = transport.ReadReference!;
        transport.ReadReference = reference =>
        {
            var (metadata, rows) = numeric(reference);
            for (int i = 0; i < rows.Count; i++)
                for (int j = 0; j < reference.ColumnCount; j++)
                {
                    var row = reference.StartRow + i;
                    rows[i][j] = row == 12 ? new() { Kind = SpreadsheetCellKind.Text, TextValue = "Duplicate", NumberFormat = "General", NativeErrorCode = "" } :
                        row == 14 && j == 0 ? new() { Kind = SpreadsheetCellKind.Blank, NumberFormat = "General", TextValue = "", NativeErrorCode = "" } :
                        new() { Kind = SpreadsheetCellKind.Number, NumberValue = fixture[row - 13][j], NumberFormat = "General", TextValue = "", NativeErrorCode = "" };
                }
            return (metadata, rows);
        };
        var shape = SpreadsheetRangeReference.FromAddress("F12:G16", "Synthetic");
        shape.WorksheetId = "synthetic";
        var host = new ReviewSourceHost { Reference = shape };
        await using var workbook = new WorkbookAdapter(new Ready(), transport);
        using var preferences = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage
        {
            Saved = PreferenceSnapshot.Normalize(new PreferenceData()).Snapshot.ToData(),
            SavedForceEnglish = false
        }));
        using var strings = new OfficeStrings(new OfficePreferenceTests.Browser(locale), preferences);
        await strings.InitializeAsync();
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.HierarchicalClustering);
        using var draft = new ClusteringOptionDraft(new() { Hierarchical = true, Clusters = 2,
            Missing = ClusterMissingValuePolicy.ListwiseDeletion, Linkage = HierarchicalLinkageMethod.Complete,
            Distance = HierarchicalDistanceMetric.Cosine });
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host, strings: strings);
        await state.RunAsync();
        Assert.IsNotNull(state.PreparedDocument, state.Code);
        Assert.AreEqual(heading, AnalysisPilot.ResultPreviewHeading(state, strings));
        StringAssert.Contains(state.MultivariateFaultMessage, "1: 13");
        StringAssert.Contains(strings.InputIssueMessage(state.Code, state.MultivariateFaultMessage), affectedRows);
        Assert.IsFalse(state.CanRequestWrite);
        draft.Distance = HierarchicalDistanceMetric.Correlation;
        Assert.IsNull(state.PreparedDocument);
        await state.RunAsync();
        Assert.AreEqual(heading, AnalysisPilot.ResultPreviewHeading(state, strings));
        StringAssert.Contains(state.MultivariateFaultMessage, "3: 13, 15, 16");
        Assert.IsFalse(state.CanRequestWrite);
        draft.Distance = HierarchicalDistanceMetric.Euclidean;
        await state.RunAsync();
        Assert.IsNotNull(state.PreparedDocument, state.Code);
        Assert.IsNull(state.MultivariateFaultMessage);
        Assert.AreEqual(heading, AnalysisPilot.ResultPreviewHeading(state, strings));
        Assert.IsTrue(state.CanRequestWrite);
        Assert.AreEqual(0, transport.Writes);

        foreach (var id in new[] { AnalysisIds.Pca, AnalysisIds.Hotelling, AnalysisIds.CorrespondenceAnalysis,
                     AnalysisIds.MultipleCorrespondenceAnalysis, AnalysisIds.KMeans, AnalysisIds.KaplanMeier })
        {
            var next = AnalysisCatalog.GetById(id);
            using var nextDraft = new AnalysisEditorRegistry().Create(next)!.Draft;
            await using var nextState = new AnalysisPilotState(next, nextDraft, workbook, new AnalysisPilotTests.Host());
            Assert.AreEqual(id == AnalysisIds.KaplanMeier ? survivalHeading : heading, AnalysisPilot.ResultPreviewHeading(nextState, strings));
        }
    }

    private sealed class ReviewSourceHost : AnalysisPilotTests.Host, IWorksheetPrefixSourceHost, IPilotHost
    {
        public TaskCompletionSource<PilotReply?>? PauseCheck;
        public string WorkbookIdentity = "physical-book";

        public Task<PilotReply?> PinWorksheetPrefixesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token) =>
            Task.FromResult<PilotReply?>(new() { Code = "workbook.ok", WorkbookDisplayName = "Review.xlsx",
                WorkbookIdentity = WorkbookIdentity, SessionIdentity = "review-session", SourceToken = "pinned-review" });

        Task<PilotReply?> IPilotHost.CheckSourceAsync(string sourceToken, CancellationToken token) =>
            PauseCheck?.Task ?? CheckSourceAsync(sourceToken, token);
    }

    [TestMethod]
    public async Task DiscriminantReviewDiscardsPriorsWhenSameCaptionResolvesToAnotherWorkbook()
    {
        var source = SpecificationBuilderTests.Source(["Class", "Reading", "Reading"],
            [1, 0, 3], [2, 1, 6], [1, 2, 4], [2, 5, 7], [1, 6, 8], [2, 9, 10]);
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new ReviewSourceHost { Reference = source.ToReference() };
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.DiscriminantAnalysis);
        using var draft = new DiscriminantInputOptionDraft { Group = "1", Predictors = "3,2", PriorMode = DiscriminantPriorMode.UserSpecified };
        var culture = System.Globalization.CultureInfo.InvariantCulture;
        foreach (var (index, label, weight) in new[] { (0, "2", "3"), (1, "1", "1") })
        {
            draft.AddPrior();
            draft.SetPriorLabel(index, label);
            draft.SetPriorWeight(index, weight, culture);
        }
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        await state.ValidateAsync();
        Assert.IsNotNull(state.DiscriminantInputSummary, state.Code);
        CollectionAssert.AreEqual(new[] { "1", "2" }, state.DiscriminantInputSummary.Classes.Select(item => item.Label).ToArray());
        CollectionAssert.AreEqual(new[] { .25, .75 }, state.DiscriminantInputSummary.Classes.Select(item => item.Prior).ToArray());
        host.WorkbookIdentity = "another-workbook-with-same-caption";
        await state.ValidateAsync();
        Assert.IsNull(state.DiscriminantInputSummary);
        Assert.AreEqual(0, draft.Priors.Count);
        Assert.AreEqual("input.validation-failed", state.Code);
        Assert.IsTrue(state.Preview!.Issues.Any(issue => issue.Code == "discriminant.prior-missing"));
        draft.PriorMode = DiscriminantPriorMode.Equal;
        await state.ValidateAsync();
        Assert.IsNotNull(state.DiscriminantInputSummary);
        Assert.IsNull(state.PreparedDocument);
        Assert.AreEqual(0, workbook.Writes);
    }

    [DataTestMethod]
    [DataRow(false, false, false)] [DataRow(false, true, false)]
    [DataRow(false, false, true)] [DataRow(false, true, true)]
    [DataRow(true, false, false)] [DataRow(true, true, false)]
    [DataRow(true, false, true)] [DataRow(true, true, true)]
    public async Task BudgetedRectangleFeedsBothCompiledTypedRegistrations(bool gee, bool inputBinding, bool outputBinding)
    {
        int width = gee ? 4 : 2;
        const int rows = 33;
        string last = gee ? "D" : "B";
        long requested = rows * width;
        long input = inputBinding ? 24 * width + 1 : requested;
        long? output = outputBinding ? 13 : null;
        var storage = new OfficePreferenceTests.Storage();
        using (var saving = new OfficePreferenceSession(new OfficePreferenceStore(storage)))
        {
            var settings = PreferenceSnapshot.Normalize(new PreferenceData {
                WorksheetInputCells = input.ToString(System.Globalization.CultureInfo.InvariantCulture),
                WorksheetOutputCells = output?.ToString(System.Globalization.CultureInfo.InvariantCulture)
            }).Snapshot;
            Assert.IsTrue(await saving.SaveAsync(settings));
        }
        using var preferences = new OfficePreferenceSession(new OfficePreferenceStore(storage));
        await preferences.InitializeAsync();
        Assert.AreEqual(input, preferences.Effective.WorksheetInputCells);
        Assert.AreEqual(output, preferences.Effective.WorksheetOutputCells);

        static double X(int i) => (i / 4 % 17) / 8d + (i % 4) / 4d;
        static double Y(int i) => 2 + .6 * X(i) + Math.Sin((i + 1) * .73);
        var names = gee ? new[] { "Y", "X", "Subject", "Visit" } : ["A", "B"];
        var transport = new Transport
        {
            ReadReference = reference => (new RangeMetadata {
                WorksheetId = reference.WorksheetId, WorksheetName = reference.WorksheetName, Address = reference.Address,
                StartRow = reference.StartRow, StartColumn = reference.StartColumn,
                RowCount = reference.RowCount, ColumnCount = reference.ColumnCount
            }, Enumerable.Range(reference.StartRow, reference.RowCount).Select(row =>
                Enumerable.Range(reference.StartColumn, reference.ColumnCount).Select(column => row == 1
                    ? new CellReply { Kind = SpreadsheetCellKind.Text, TextValue = names[column - 1], NumberFormat = "General", NativeErrorCode = "" }
                    : new CellReply { Kind = SpreadsheetCellKind.Number, NumberFormat = "General", TextValue = "", NativeErrorCode = "",
                        NumberValue = gee ? column switch { 1 => Y(row - 2), 2 => X(row - 2), 3 => (row - 2) / 4, _ => (row - 2) % 4 }
                            : (row - 1) * column }).ToList()).ToList())
        };
        await using var adapter = new WorkbookAdapter(new Ready(), transport);
        var selection = SpreadsheetRangeReference.FromAddress($"A1:{last}{rows}", "Synthetic");
        selection.WorksheetId = "synthetic";
        var read = await adapter.ReadWorksheetPrefixAsync(selection, new WorksheetCellPrefix(rows, width,
            preferences.Effective.WorksheetInputCells), default);
        Assert.AreEqual("workbook.ok", read.Code);
        Assert.AreEqual(input, (long)transport.PayloadCells);
        CollectionAssert.AreEqual(inputBinding ? new[] { $"A1:{last}24", "A25:A25" } : [$"A1:{last}{rows}"],
            transport.Addresses.ToArray());
        var snapshot = read.Value!;
        int admitted = inputBinding ? 23 : 32;
        Assert.AreEqual(admitted + 1, snapshot.RowCount);
        string id = gee ? AnalysisIds.Gee : AnalysisIds.DescriptiveStatistics;
        SpreadsheetAnalysisInput prepared;
        SpreadsheetAnalysisOptions options;
        if (gee)
        {
            var settings = new GeeAnalysisOptions(family: RegressionFamily.Gaussian, link: RegressionLink.Identity,
                clusterColumn: 2, visitColumn: 3);
            options = settings;
            var result = GeeApplicationService.Prepare(snapshot, new SpreadsheetModelParseOptions {
                PredictorColumnIndices = [1]
            }, settings);
            Assert.IsTrue(result.Success);
            prepared = result.Data;
        }
        else
        {
            options = new DescriptiveStatisticsAnalysisOptions();
            prepared = GroupedNumericRangeParser.Parse(snapshot);
        }

        foreach (var registration in new SpreadsheetAnalysisInput[] { snapshot, prepared })
        {
            var result = SharedAnalysisApplicationService.RunDocument(id, registration, options);
            Assert.AreEqual(0, result.Faults.Count);
            var document = OutputDocument.FromPreparedAnalysis(result);
            if (gee)
            {
                var cohort = Enumerable.Range(0, admitted).ToArray();
                double meanX = cohort.Average(X), meanY = cohort.Average(Y);
                double beta = cohort.Sum(i => (X(i) - meanX) * (Y(i) - meanY)) /
                    cohort.Sum(i => Math.Pow(X(i) - meanX, 2));
                var table = document.Artifacts.OfType<OutputTableArtifact>().Single(t => t.Id == "table-gee-coefficients").Model;
                var intercept = table.TitleRows + table.HeaderTopRows;
                Assert.AreEqual(meanY - beta * meanX, Convert.ToDouble(table.Values[intercept, 1]), 2e-10);
                Assert.AreEqual(beta, Convert.ToDouble(table.Values[intercept + 1, 1]), 2e-10);
            }
            else
            {
                var table = document.Artifacts.OfType<OutputTableArtifact>().First().Model;
                var mean = Enumerable.Range(0, table.RowCount).Single(r => Equals(table.Values[r, 0], "Mean"));
                Assert.AreEqual((admitted + 1) / 2d, Convert.ToDouble(table.Values[mean, 1]), 1e-12);
            }
            var target = new SpreadsheetOutputTarget { Destination = SpreadsheetOutputDestination.CurrentWorksheet };
            var prefix = WorksheetOutputPrefix.Create(document, target, preferences.Effective.WorksheetOutputCells);
            var styles = OutputSemanticPlanner.Create(prefix.Document, null, .05);
            var plan = OfficeOutputPlanAdapter.PrepareWorksheetPrefix(prefix, styles, allowPortableErrors: !gee);
            var complete = document.Artifacts.OfType<OutputTableArtifact>().Sum(table => table.RowCount * table.ColumnCount);
            Assert.AreEqual(outputBinding ? 13 : complete, plan.Tables.Sum(table => table.Cells.Count));
            transport.WriteReply = new() { State = OutputWriteState.Completed, Code = WriteCodes.Completed,
                MutationMayHaveOccurred = true, ConfirmedWrittenIds = plan.Tables.Select(t => t.ArtifactId).ToList() };
            var intent = new WriteIntent("typed-prefix", "typed-target", target,
                plan.Tables.Select(table => new WriteRegion(table.ArtifactId, table.Bounds)),
                workbookIdentity: "synthetic-workbook", worksheetIdentity: "output");
            Assert.AreEqual(OutputWriteState.Completed, (await adapter.WriteAsync(plan, intent)).State);
            Console.WriteLine(JsonSerializer.Serialize(new { method = id, registration = registration.GetType().Name,
                input, inputBinding, outputBinding, admitted, addresses = transport.Addresses,
                complete, projected = plan.Tables.Sum(table => table.Cells.Count) }, Wire));
        }
        Assert.AreEqual(2, transport.Writes);
        Assert.AreEqual(input, (long)transport.PayloadCells);
    }

    [TestMethod]
    public async Task WorksheetDiscoveryUsesTypedTransportAndOwnerFilteredRedactedCallbacks()
    {
        var js=new Runtime{CatalogReply=new(){Code="workbook.ok",DocumentIdentity="doc",ActiveWorksheetId="sheet",Worksheets=[new("sheet","Hárok 1","Visible")]}};
        await using var transport=new WorkbookTransport(js);
        var response=await transport.GetWorksheetsAsync("owner",default);Assert.AreSame(js.CatalogReply,response);Assert.IsTrue(js.Calls.Contains("getWorksheets"));
        var codes=new List<string>();transport.WorksheetsInvalidated+=(owner,code)=>{Assert.AreEqual("owner",owner);codes.Add(code);};
        transport.WorksheetCatalogInvalidated("owner","SECRET");Assert.AreEqual("spec.source-stale",codes.Single());
        await transport.DisposeAsync();transport.WorksheetCatalogInvalidated("owner","user.document-changed");Assert.AreEqual(1,codes.Count);
    }

    [TestMethod]
    public async Task WorksheetDiscoveryInteropFailureNeverExposesNativeException()
    {
        var js=new Runtime{FailAt="getWorksheets"};await using var transport=new WorkbookTransport(js);
        var error=await Assert.ThrowsExceptionAsync<WorkbookTransportException>(()=>transport.GetWorksheetsAsync("owner",default));
        Assert.AreEqual("host.interop-invoke-failed",error.Code);Assert.IsFalse(error.Message.Contains("SECRET"));
    }

    private static readonly JsonSerializerOptions Wire = new(JsonSerializerDefaults.Web);
    private static string Root()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !File.Exists(Path.Combine(dir.FullName, "BESHStatNG.sln"))) dir = dir.Parent;
        return dir!.FullName;
    }
    private static (RangeMetadata Metadata, List<List<CellReply>> Rows) Fixture(int index = 0)
    {
        using var json = JsonDocument.Parse(File.ReadAllText(Path.Combine(Root(), "BESHStat.Excel.Common.Tests/TestData/Acquisition/canonical-two-ranges.json")));
        var range = json.RootElement.GetProperty("Ranges")[index];
        var meta = JsonSerializer.Deserialize<RangeMetadata>(range.GetRawText(), Wire)!;
        meta.WorksheetId = "native-sheet";
        return (meta, JsonSerializer.Deserialize<List<List<CellReply>>>(range.GetProperty("Rows").GetRawText(), Wire)!);
    }

    [TestMethod]
    public async Task RegistrationsAreScopedIdempotentAndBorrowTheAcceptedReadiness()
    {
        var services = new ServiceCollection().AddScoped<IOfficeHostReadiness>(_ => new Ready()).AddScoped<IWorkbookTransport>(_ => new Transport());
        services.AddOfficeFoundation().AddOfficeFoundation();
        Assert.AreEqual(1, services.Count(d => d.ServiceType == typeof(IWorkbookAdapter)));
        Assert.AreEqual(1, services.Count(d => d.ServiceType == typeof(IWorkbookTransport)));
        await using var provider = services.BuildServiceProvider(new ServiceProviderOptions { ValidateScopes = true });
        await using var first = provider.CreateAsyncScope();
        await using var second = provider.CreateAsyncScope();
        var adapter = first.ServiceProvider.GetRequiredService<IWorkbookAdapter>();
        Assert.AreSame(adapter, first.ServiceProvider.GetRequiredService<IWorkbookAdapter>());
        Assert.AreNotSame(adapter, second.ServiceProvider.GetRequiredService<IWorkbookAdapter>());
        Assert.IsTrue((await adapter.GetCapabilitiesAsync()).Value!.Supports(HostCapabilityIds.ReadSelectedRange));
        Assert.IsFalse((await adapter.GetCapabilitiesAsync()).Value!.Supports(HostCapabilityIds.WriteResultTables));
        Assert.AreEqual(2, ((Ready)first.ServiceProvider.GetRequiredService<IOfficeHostReadiness>()).Calls);
    }

    [DataTestMethod]
    [DataRow(0)] [DataRow(1)]
    public async Task CanonicalCellsMapThroughTypedChunksWithoutInventedProvenance(int index)
    {
        var fake = new Transport(index);
        await using var adapter = new WorkbookAdapter(new Ready(), fake);
        var result = await adapter.ReadSelectionAsync(new InputSizeLimits(maxChunkCells: 2));
        Assert.AreEqual("workbook.ok", result.Code);
        var actual = result.Value!;
        var fixture = Fixture(index);
        Assert.AreEqual(fixture.Metadata.Address, actual.Address);
        Assert.AreEqual(fixture.Metadata.StartRow, actual.StartRow);
        Assert.AreEqual(fixture.Metadata.StartColumn, actual.StartColumn);
        Assert.AreEqual("native-sheet", actual.WorksheetId);
        Assert.AreEqual("", actual.WorkbookId);
        Assert.AreEqual("", actual.WorkbookName);
        Assert.AreEqual("", actual.SelectionId);
        Assert.AreEqual("", actual.SelectionRevision);
        Assert.AreEqual(SpreadsheetDateSystem.Unknown, actual.DateSystem);
        Assert.IsNull(actual.DateSerialOrigin);
        Assert.AreEqual(JsonSerializer.Serialize(fixture.Rows, Wire), JsonSerializer.Serialize(actual.Rows, Wire));
        Assert.AreEqual(1, fake.Cancelled);
    }

    [DataTestMethod]
    [DataRow("office.unavailable", HostState.Standalone)]
    [DataRow("office.unsupported-api", HostState.Unsupported)]
    [DataRow("office.timeout", HostState.Failed)]
    public async Task NoWorkbookCallBeforeExcelReady(string code, HostState state)
    {
        var transport = new Transport();
        await using var adapter = new WorkbookAdapter(new Ready { Status = new(state, code) }, transport);
        Assert.AreEqual(code, (await adapter.ReadSelectionAsync()).Code);
        Assert.AreEqual(0, transport.Begins);
    }

    [TestMethod]
    public async Task PublicCapabilityErrorsAreSafeAndDisposedReadinessIsNotOwned()
    {
        var host = new Ready { Throw = true };
        var adapter = new WorkbookAdapter(host, new Transport());
        Assert.AreEqual("host.operation-failed", (await adapter.GetCapabilitiesAsync()).Code);
        await adapter.DisposeAsync();
        Assert.AreEqual(0, host.Disposals);
        Assert.AreEqual("user.cancelled", (await adapter.ReadSelectionAsync()).Code);
        Assert.AreEqual("user.cancelled", (await adapter.GetCapabilitiesAsync()).Code);
        await adapter.DisposeAsync();
    }

    [TestMethod]
    public async Task InconsistentReadyStateCannotAuthorizeAWorkbookCall()
    {
        var transport = new Transport();
        await using var adapter = new WorkbookAdapter(new Ready { Status = new(HostState.Excel, "office.unavailable") }, transport);
        Assert.AreEqual("office.unavailable", (await adapter.ReadSelectionAsync()).Code);
        Assert.AreEqual(0, transport.Begins);
    }

    [TestMethod]
    public async Task MetadataQueryLoadsNoCellsAndReturnsDimensionsAndTypedReference()
    {
        var transport = new Transport();
        await using var adapter = new WorkbookAdapter(new Ready(), transport);
        var result = await adapter.InspectSelectionAsync();
        Assert.AreEqual(2, result.Value!.RowCount);
        Assert.AreEqual(4, result.Value.ColumnCount);
        Assert.AreEqual("native-sheet", result.Value.Reference.WorksheetId);
        Assert.AreEqual("C4:F5", result.Value.Reference.Address);
        Assert.AreEqual("", result.Value.Reference.WorkbookId);
        Assert.AreEqual(8L, result.Value!.CellCount);
        Assert.AreEqual(0, transport.Tiles);
    }

    [DataTestMethod]
    [DataRow(7, 23, 5, "A1:D5,A6:C6")]
    [DataRow(7, 24, 6, "A1:D6")]
    [DataRow(7, 28, 7, "A1:D7")]
    [DataRow(2600, 10005, 2501, "A1:D2500,A2501:D2501,A2502:A2502")]
    public async Task CellPrefixReadsOnlyPlannedAddressesAndDropsThePartialRecord(int rows, int limit, int complete, string addresses)
    {
        var fake = new Transport
        {
            ReadReference = reference => (new RangeMetadata
            {
                WorksheetId = reference.WorksheetId, WorksheetName = reference.WorksheetName, Address = reference.Address,
                StartRow = reference.StartRow, StartColumn = reference.StartColumn,
                RowCount = reference.RowCount, ColumnCount = reference.ColumnCount
            },
            Enumerable.Range(reference.StartRow, reference.RowCount).Select(row =>
                Enumerable.Range(reference.StartColumn, reference.ColumnCount).Select(column => new CellReply
                {
                    Kind = SpreadsheetCellKind.Number, NumberValue = 4 * (row - 1) + column,
                    TextValue = "", NumberFormat = "General", NativeErrorCode = ""
                }).ToList()).ToList())
        };
        var reference = SpreadsheetRangeReference.FromAddress($"A1:D{rows}", "Synthetic");
        reference.WorksheetId = "synthetic";
        await using var adapter = new WorkbookAdapter(new Ready(), fake);
        var result = await adapter.ReadWorksheetPrefixAsync(reference, new WorksheetCellPrefix(rows, 4, limit), default);
        Assert.AreEqual("workbook.ok", result.Code);
        Assert.AreEqual(addresses, string.Join(",", fake.Addresses));
        Assert.AreEqual(limit, fake.PayloadCells);
        Assert.AreEqual(complete, result.Value!.RowCount);
        Assert.AreEqual(complete * 4, result.Value.Rows[^1][3].NumberValue);
    }

    [TestMethod]
    public async Task OrdinaryRangeReadUsesSavedInputWithoutCallerMaximum()
    {
        var storage = new OfficePreferenceTests.Storage();
        using (var saving = new OfficePreferenceSession(new OfficePreferenceStore(storage)))
        {
            var settings = PreferenceSnapshot.Normalize(new PreferenceData { WorksheetInputCells = "3" }).Snapshot;
            Assert.IsTrue(await saving.SaveAsync(settings));
        }
        using var preferences = new OfficePreferenceSession(new OfficePreferenceStore(storage));
        await preferences.InitializeAsync();
        var transport = NumericTransport();
        await using var adapter = new WorkbookAdapter(new Ready(), transport, preferences: preferences);
        var reply = await adapter.ReadRangeAsync(Column("B", 1, 6));
        Assert.AreEqual("workbook.ok", reply.Code);
        CollectionAssert.AreEqual(new[] { "B1:B3" }, transport.Addresses);
        Assert.AreEqual(3, transport.PayloadCells);
        Assert.AreEqual(3, reply.Value!.RowCount);
        Assert.AreEqual(6L, reply.InputExtract!.Requested);
        Assert.AreEqual(3L, reply.InputExtract.Retained);
    }

    [DataTestMethod]
    [DataRow(9999, 100000, 9999)]
    [DataRow(10000, 100000, 10000)]
    [DataRow(10001, 100000, 10001)]
    [DataRow(59999, 100000, 59999)]
    [DataRow(60000, 100000, 60000)]
    [DataRow(60001, 100000, 60001)]
    [DataRow(70000, 100000, 70000)]
    [DataRow(99999, 100000, 99999)]
    [DataRow(100000, 100000, 100000)]
    [DataRow(100001, 100000, 100000)]
    [DataRow(100001, 100001, 100001)]
    public async Task LargeNumericPrefixesRemainBoundedPerTransfer(int requested, int limit, int retained)
    {
        var fake = NumericTransport();
        await using var adapter = new WorkbookAdapter(new Ready(), fake);
        var reference = Column("B", 1, requested);
        var reply = await adapter.ReadWorksheetPrefixAsync(reference, new(requested, 1, limit), default);
        Assert.AreEqual("workbook.ok", reply.Code);
        Assert.AreEqual(retained, fake.PayloadCells);
        Assert.AreEqual(retained, reply.Value!.RowCount);
        Assert.AreEqual(retained * 10d + 2, reply.Value.Rows[^1][0].NumberValue);
        var expected = Enumerable.Range(0, (retained + 9999) / 10000).Select(tile =>
            $"B{tile * 10000 + 1}:B{Math.Min((tile + 1) * 10000, retained)}");
        CollectionAssert.AreEqual(expected.ToArray(), fake.Addresses.ToArray());
    }

    [TestMethod]
    public async Task ProfileReadsOnlyNewPhysicalCellsAndReusesTrainingAtZeroAllowance()
    {
        var fake = NumericTransport();
        await using var adapter = new WorkbookAdapter(new Ready(), fake);
        var trainingShape = SpreadsheetRangeReference.FromAddress("B1:C4", "Synthetic");
        trainingShape.WorksheetId = "synthetic";
        var training = (await adapter.ReadWorksheetPrefixAsync(trainingShape, new(4, 2, null), default)).Value!;
        var profile = SpreadsheetRangeReference.FromAddress("A2:D4", "Synthetic");
        profile.WorksheetId = trainingShape.WorksheetId;
        var (captured, prefix, reused) = await adapter.ReadWorksheetProfileAsync(profile, training, 5, default);
        Assert.AreEqual("workbook.ok", captured.Code);
        Assert.AreEqual(2, prefix.CompleteRows);
        Assert.AreEqual(3, prefix.PartialColumns);
        Assert.AreEqual(6L, reused);
        Assert.AreEqual(13, fake.PayloadCells);
        CollectionAssert.AreEquivalent(new[] { "B1:C4", "A2:A4", "D2:D3" }, fake.Addresses.ToArray());
        CollectionAssert.AreEqual(new[] { 21d, 22d, 23d, 24d },
            captured.Value!.Rows[0].Select(cell => cell.NumberValue).ToArray());
        CollectionAssert.AreEqual(new[] { 31d, 32d, 33d, 34d },
            captured.Value.Rows[1].Select(cell => cell.NumberValue).ToArray());

        var overlapping = SpreadsheetRangeReference.FromAddress("B2:C4", "Synthetic");
        overlapping.WorksheetId = trainingShape.WorksheetId;
        var (allShared, admitted, reusedAll) = await adapter.ReadWorksheetProfileAsync(overlapping, training, 0, default);
        Assert.AreEqual("workbook.ok", allShared.Code);
        Assert.AreEqual(3, admitted.CompleteRows);
        Assert.AreEqual(6L, reusedAll);
        Assert.AreEqual(13, fake.PayloadCells);

        overlapping.WorksheetId = "other-physical-sheet";
        var (none, empty, notReused) = await adapter.ReadWorksheetProfileAsync(overlapping, training, 0, default);
        Assert.AreEqual("input.validation-failed", none.Code);
        Assert.AreEqual(0L, empty.Retained);
        Assert.AreEqual(0L, notReused);
        Assert.AreEqual(13, fake.PayloadCells);
    }

    [TestMethod]
    public async Task ProfileCanUseAPositionAlreadyReadFromAnIncompleteTrainingRow()
    {
        var fake = NumericTransport();
        await using var adapter = new WorkbookAdapter(new Ready(), fake);
        var trainingShape = SpreadsheetRangeReference.FromAddress("B1:C4", "Synthetic");
        trainingShape.WorksheetId = "synthetic";
        var fragments = new List<SpreadsheetRangeData>();
        var admitted = await adapter.ReadWorksheetPrefixAsync(trainingShape, new(4, 2, 7), default, fragments.Add);
        Assert.AreEqual(3, admitted.Value!.RowCount);
        Assert.AreEqual(1, fragments.Count);
        Assert.AreEqual(4, fragments[0].StartRow);
        var profile = SpreadsheetRangeReference.FromAddress("B4:B5", "Synthetic");
        profile.WorksheetId = trainingShape.WorksheetId;
        var (result, prefix, reused) = await adapter.ReadWorksheetProfileAsync(profile, admitted.Value, 0, default, fragments);
        Assert.AreEqual("workbook.ok", result.Code);
        Assert.AreEqual(1L, reused);
        Assert.AreEqual(1, prefix.CompleteRows);
        Assert.AreEqual(42d, result.Value!.Rows.Single().Single().NumberValue);
        Assert.AreEqual(7, fake.PayloadCells);
        CollectionAssert.AreEqual(new[] { "B1:C3", "B4:B4" }, fake.Addresses.ToArray());
    }

    [TestMethod]
    public async Task UnequalAlignedRolesReadOnePhysicalPrefixAndExcludePartialRows()
    {
        var fake = NumericTransport();
        await using var adapter = new WorkbookAdapter(new Ready(), fake);
        var roles = new[] { Column("D", 2, 6), Column("B", 1, 5), Column("D", 3, 5) };
        var plan = new WorksheetColumnReadPlan(roles, 8, false);
        var reply = await adapter.ReadWorksheetColumnsAsync(roles, plan, default);
        Assert.AreEqual("workbook.ok", reply.Code);
        Assert.AreEqual(10L, plan.Requested);
        Assert.AreEqual(5, plan.FirstIncompleteRow);
        Assert.AreEqual(8, fake.PayloadCells);
        CollectionAssert.AreEqual(new[] { "D2:D4", "B1:B4", "B5:B5" }, fake.Addresses.ToArray());
        CollectionAssert.AreEqual(new[] { 3, 4, 2 }, reply.Value!.Select(role => role.RowCount).ToArray());
        Assert.AreEqual(34d, reply.Value![2].Rows[0][0].NumberValue);
    }

    [TestMethod]
    public async Task IndependentRolesInterleaveAndDeduplicateOverlappingPositions()
    {
        var fake = NumericTransport();
        await using var adapter = new WorkbookAdapter(new Ready(), fake);
        var roles = new[] { Column("B", 1, 5), Column("B", 3, 8) };
        var plan = new WorksheetColumnReadPlan(roles, 5, true);
        var reply = await adapter.ReadWorksheetColumnsAsync(roles, plan, default);
        Assert.AreEqual("workbook.ok", reply.Code);
        Assert.AreEqual(8L, plan.Requested);
        Assert.AreEqual(5, fake.PayloadCells);
        CollectionAssert.AreEqual(new[] { "B1:B5" }, fake.Addresses.ToArray());
        CollectionAssert.AreEqual(new[] { 4, 3 }, reply.Value!.Select(role => role.RowCount).ToArray());
        Assert.AreEqual(0, plan.FirstIncompleteRow);
        Assert.AreEqual(32d, reply.Value![1].Rows[0][0].NumberValue);
    }

    [TestMethod]
    public void SnapshotPreservesSignedNumericZeroAndRejectsAForgedMarker()
    {
        var reply = new CellReply { Kind = SpreadsheetCellKind.Number, NumberValue = 0,
            TextValue = "", NumberFormat = "General", NativeErrorCode = "", NegativeZero = true };
        Assert.AreEqual(long.MinValue, BitConverter.DoubleToInt64Bits(WorkbookAdapter.CopyCell(reply).NumberValue));
        reply.NumberValue = 1;
        Assert.ThrowsException<InvalidDataException>(() => WorkbookAdapter.CopyCell(reply));
    }

    private static SpreadsheetRangeReference Column(string name, int first, int last)
    {
        var reference = SpreadsheetRangeReference.FromAddress($"{name}{first}:{name}{last}", "Synthetic");
        reference.WorksheetId = "synthetic";
        return reference;
    }

    private static Transport NumericTransport() => new()
    {
        ReadReference = reference => (new RangeMetadata
        {
            WorksheetId = reference.WorksheetId, WorksheetName = reference.WorksheetName, Address = reference.Address,
            StartRow = reference.StartRow, StartColumn = reference.StartColumn,
            RowCount = reference.RowCount, ColumnCount = reference.ColumnCount
        }, Enumerable.Range(reference.StartRow, reference.RowCount).Select(row =>
            Enumerable.Range(reference.StartColumn, reference.ColumnCount).Select(column => new CellReply
            {
                Kind = SpreadsheetCellKind.Number, NumberValue = 10d * row + column,
                TextValue = "", NumberFormat = "General", NativeErrorCode = ""
            }).ToList()).ToList())
    };

    [TestMethod]
    public async Task CancellationBeforeStartupDoesNotTouchEitherBoundary()
    {
        var host = new Ready(); var transport = new Transport();
        await using var adapter = new WorkbookAdapter(host, transport);
        Assert.AreEqual("user.cancelled", (await adapter.ReadSelectionAsync(cancellationToken: new(true))).Code);
        Assert.AreEqual(0, host.Calls); Assert.AreEqual(0, transport.Begins);
    }

    [TestMethod]
    public async Task CancellationBetweenTilesDiscardsPartialCopyAndAllowsRetry()
    {
        using var cancel = new CancellationTokenSource();
        var transport = new Transport { AfterTile = () => cancel.Cancel() };
        await using var adapter = new WorkbookAdapter(new Ready(), transport);
        var result = await adapter.ReadSelectionAsync(new InputSizeLimits(maxChunkCells: 2), cancel.Token);
        Assert.AreEqual("user.cancelled", result.Code); Assert.IsNull(result.Value);
        transport.AfterTile = null;
        Assert.IsTrue((await adapter.ReadSelectionAsync()).Succeeded);
    }

    [TestMethod]
    public async Task TimeoutIsBoundedEvenWhenInjectedTransportIgnoresCancellation()
    {
        var transport = new Transport { Hang = true };
        await using var adapter = new WorkbookAdapter(new Ready(), transport);
        var result = await adapter.ReadSelectionAsync(new InputSizeLimits(timeBudgetMilliseconds: 20));
        Assert.AreEqual("input.time-budget", result.Code); Assert.IsNull(result.Value);
        Assert.AreEqual(1, transport.Cancelled);
    }

    [TestMethod]
    public async Task AcquisitionTimeoutDuringReadinessIsNotMislabelledAsUserCancellation()
    {
        var transport = new Transport();
        await using var adapter = new WorkbookAdapter(new Ready { Hang = true }, transport);
        Assert.AreEqual("input.time-budget", (await adapter.ReadSelectionAsync(new InputSizeLimits(timeBudgetMilliseconds: 20))).Code);
        Assert.AreEqual(0, transport.Begins);
    }

    [TestMethod]
    public async Task ConcurrentReadIsRejectedAndDisposeCancelsOwnerWithoutDisposingReadiness()
    {
        var host = new Ready(); var transport = new Transport { Hang = true };
        var adapter = new WorkbookAdapter(host, transport);
        var first = adapter.ReadSelectionAsync();
        Assert.AreEqual("host.busy", (await adapter.ReadSelectionAsync()).Code);
        await adapter.DisposeAsync();
        Assert.AreEqual("user.cancelled", (await first).Code);
        Assert.AreEqual(1, transport.Disposals); Assert.AreEqual(0, host.Disposals);
    }

    [DataTestMethod]
    [DataRow("shape")] [DataRow("position")] [DataRow("done")] [DataRow("number")]
    [DataRow("kind")] [DataRow("code")] [DataRow("metadata")] [DataRow("sheet")]
    public async Task MalformedOrStaleReplyNeverReturnsPartialSnapshot(string failure)
    {
        var transport = new Transport { ChangeReply = reply => {
            if (failure == "shape") reply.Rows = [];
            if (failure == "position") reply.RowOffset = 9;
            if (failure == "done") reply.Done = false;
            if (failure == "number") reply.Rows![0][0].NumberValue = double.NaN;
            if (failure == "kind") reply.Rows![0][0].Kind = (SpreadsheetCellKind)99;
            if (failure == "code") reply.Code = "SECRET workbook URL";
            if (failure == "metadata") reply.Metadata!.Address = "not A1";
            if (failure == "sheet") reply.Metadata!.WorksheetId = "replacement";
        } };
        await using var adapter = new WorkbookAdapter(new Ready(), transport);
        var result = await adapter.ReadSelectionAsync();
        Assert.AreEqual(failure == "sheet" ? "user.document-changed" : "host.invalid-response", result.Code);
        Assert.IsNull(result.Value); Assert.IsFalse(result.ToString().Contains("SECRET"));
    }

    [DataTestMethod]
    [DataRow("cell")] [DataRow("metadata")] [DataRow("write")]
    public void MissingJsonFieldsCannotBecomeDefaultValidCellsOrOutcomes(string kind)
    {
        if (kind == "cell") Assert.ThrowsException<JsonException>(() => JsonSerializer.Deserialize<CellReply>("{}", Wire));
        if (kind == "metadata") Assert.ThrowsException<JsonException>(() => JsonSerializer.Deserialize<RangeMetadata>("{}", Wire));
        if (kind == "write") Assert.ThrowsException<JsonException>(() => JsonSerializer.Deserialize<WriteReply>("{}", Wire));
    }

    [TestMethod]
    public async Task QuotasAreRecheckedInCommonBeforeAnyTile()
    {
        var transport = new Transport();
        await using var adapter = new WorkbookAdapter(new Ready(), transport);
        Assert.AreEqual("input.range-cells", (await adapter.ReadSelectionAsync(new InputSizeLimits(maxRangeCells: 7))).Code);
        Assert.AreEqual(0, transport.Tiles);
        Assert.AreEqual("user.input-invalid", (await adapter.ReadSelectionAsync(new InputSizeLimits(maxTotalCells: 10001))).Code);
    }

    [TestMethod]
    public async Task ExplicitReferenceMustCarryVerifiableSheetAndMatchingCoordinates()
    {
        await using var adapter = new WorkbookAdapter(new Ready(), new Transport());
        var reference = SpreadsheetRangeReference.FromAddress("C4:F5", "Study Data");
        Assert.AreEqual("user.input-invalid", (await adapter.ReadRangeAsync(reference)).Code);
        reference.WorksheetId = "native-sheet";
        Assert.IsTrue((await adapter.ReadRangeAsync(reference)).Succeeded);
        reference.WorkbookId = "unknown";
        Assert.AreEqual("user.input-invalid", (await adapter.ReadRangeAsync(reference)).Code);
    }

    [DataTestMethod]
    [DataRow("import", "host.interop-import-failed")]
    [DataRow("create", "host.interop-create-failed")]
    [DataRow("beginRead", "host.interop-invoke-failed")]
    public async Task RealTransportSeparatesImportCreateInvokeFailures(string stage, string code)
    {
        var js = new Runtime { FailAt = stage };
        await using var adapter = new WorkbookAdapter(new Ready(), new WorkbookTransport(js));
        var result = await adapter.ReadSelectionAsync();
        Assert.AreEqual(code, result.Code); Assert.IsFalse(result.ToString().Contains("SECRET"));
    }

    [TestMethod]
    public async Task TransportUsesPlainFactoryOnceAndReleasesBothReferences()
    {
        var js = new Runtime();
        var transport = new WorkbookTransport(js);
        await transport.BeginReadAsync("first", new(), null, true, default);
        await transport.BeginReadAsync("second", new(), null, true, default);
        Assert.AreEqual(1, js.Calls.Count(c => c == "import"));
        Assert.AreEqual(1, js.Calls.Count(c => c == "create"));
        await transport.DisposeAsync(); await transport.DisposeAsync();
        Assert.AreEqual(2, js.Disposals); Assert.AreEqual(1, js.Calls.Count(c => c == "dispose"));
    }

    [DataTestMethod]
    [DataRow("import", 1)] [DataRow("create", 2)]
    public async Task LateImportOrFactoryCompletionAfterDisposeReleasesEveryAcquiredReference(string stage, int expected)
    {
        var js = new Runtime { BlockAt = stage, Pause = new(TaskCreationOptions.RunContinuationsAsynchronously) };
        var transport = new WorkbookTransport(js);
        using var cancel = new CancellationTokenSource();
        var pending = transport.BeginReadAsync("late", new(), null, true, cancel.Token);
        cancel.Cancel();
        var closing = transport.DisposeAsync().AsTask();
        js.Pause.SetResult(true);
        await closing;
        await Assert.ThrowsExceptionAsync<OperationCanceledException>(async () => await pending);
        Assert.AreEqual(expected, js.Disposals);
        Assert.IsFalse(js.Calls.Contains("beginRead"));
    }

    [TestMethod]
    public async Task FailedImportCanBeRetriedWithoutReusingTheFailedTask()
    {
        var js = new Runtime { FailAt = "import" };
        await using var transport = new WorkbookTransport(js);
        await Assert.ThrowsExceptionAsync<WorkbookTransportException>(async () => await transport.BeginReadAsync("first", new(), null, true, default));
        js.FailAt = null;
        await transport.BeginReadAsync("retry", new(), null, true, default);
        Assert.AreEqual(2, js.Calls.Count(c => c == "import"));
        Assert.AreEqual(1, js.Calls.Count(c => c == "create"));
    }

    private static (OfficeOutputPlan Plan, WriteIntent Intent) Output()
    {
        var document = new OutputDocument([new OutputTableArtifact("table", new global::BESHStatNG.Core.ResultTableOutputModel(new object[,] { { 1d } }))]);
        var target = new SpreadsheetOutputTarget { Destination = SpreadsheetOutputDestination.CurrentWorksheet };
        var semantics = OutputSemanticPlanner.Create(document, null, 0.05);
        var layout = OutputLayoutPlanner.Create(document, target, semanticPlan: semantics);
        var plan = OfficeOutputPlanAdapter.Prepare(document, semantics, layout);
        return (plan, new WriteIntent("fixture-plan", "fixture-target", target, plan.Tables.Select(t => new WriteRegion(t.ArtifactId, t.Bounds)),
            workbookIdentity: "fixture-workbook", worksheetIdentity: "native-sheet"));
    }

    [TestMethod]
    public async Task SourceCallbacksAreBoundToTheCurrentPinAndRetiredByWriteAndInvalidation()
    {
        var js = new Runtime { PinReply = new() { Code = "workbook.ok", SourceToken = "first", SessionIdentity = "first" } };
        await using var transport = new WorkbookTransport(js); var invalidations = 0;
        transport.Invalidated += () => invalidations++;
        await transport.PinSourceAsync(new(), default);
        transport.SourceInvalidated("first"); Assert.AreEqual(1, invalidations);
        js.PinReply = new() { Code = "workbook.ok", SourceToken = "second", SessionIdentity = "second" };
        await transport.PinSourceAsync(new(), default);
        transport.SourceInvalidated("first"); Assert.AreEqual(1, invalidations);
        transport.SourceInvalidated("second"); Assert.AreEqual(2, invalidations);
        var output = Output(); await transport.WriteAsync(output.Plan, output.Intent, null, default);
        transport.SourceInvalidated("second"); Assert.AreEqual(2, invalidations);
        await transport.PinSourceAsync(new(), default); await transport.InvalidateAsync();
        transport.SourceInvalidated("second"); Assert.AreEqual(2, invalidations);
        transport.SourceInvalidated(null!); Assert.AreEqual(2, invalidations);
    }

    [TestMethod]
    public async Task LatePinReplyAfterInvalidationCannotRebindCallbacks()
    {
        var js = new Runtime { PinReply = new() { Code = "workbook.ok", SourceToken = "late", SessionIdentity = "late" }, BlockAt = "pinSource", Pause = new() };
        await using var transport = new WorkbookTransport(js); var invalidations = 0;
        transport.Invalidated += () => invalidations++;
        var pending = transport.PinSourceAsync(new(), default); await transport.InvalidateAsync();
        js.Pause.SetResult(true); await pending; transport.SourceInvalidated("late");
        Assert.AreEqual(0, invalidations);
    }

    [TestMethod]
    public async Task SharedTransportWaitsForPreviousOwnersRetirementBeforeFreshPinAndIgnoresOldCallbacks()
    {
        var js = new Runtime { PinReply = new() { Code = "workbook.ok", SourceToken = "first", SessionIdentity = "first" } };
        await using var transport = new WorkbookTransport(js); int invalidations = 0;
        transport.Invalidated += () => invalidations++;
        await transport.PinSourceAsync(new(), default);
        js.BlockAt = "invalidate"; js.Pause = new(TaskCreationOptions.RunContinuationsAsynchronously);
        var retirement = transport.InvalidateAsync();
        js.PinReply = new() { Code = "workbook.ok", SourceToken = "second", SessionIdentity = "second" };
        var next = transport.PinSourceAsync(new(), default);
        Assert.AreEqual(1, js.Calls.Count(c => c == "pinSource"));
        js.Pause.SetResult(true); await retirement; await next;
        transport.SourceInvalidated("first"); Assert.AreEqual(0, invalidations);
        transport.SourceInvalidated("second"); Assert.AreEqual(1, invalidations);
    }

    [DataTestMethod]
    [DataRow(OutputWriteState.Completed, "output.completed", true)]
    [DataRow(OutputWriteState.PartiallyWritten, "output.mutation-uncertain", true)]
    [DataRow(OutputWriteState.RejectedBeforeWrite, "output.rejected", false)]
    public async Task TypedWriterPreservesCommonTerminalStates(OutputWriteState state, string code, bool mutation)
    {
        var output = Output();
        var transport = new Transport { WriteReply = new() { State = state, Code = code, MutationMayHaveOccurred = mutation,
            ConfirmedWrittenIds = state == OutputWriteState.Completed ? ["table"] : [] } };
        await using var adapter = new WorkbookAdapter(new Ready(), transport);
        var result = await adapter.WriteAsync(output.Plan, output.Intent);
        Assert.AreEqual(state, result.State); Assert.AreEqual(mutation, result.MutationMayHaveOccurred);
        Assert.IsFalse(result.RollbackAttempted); Assert.IsFalse(result.UndoSupported);
    }

    [TestMethod]
    public async Task CompletedWriteCannotBeRelabelledByLateCancellation()
    {
        using var cancel = new CancellationTokenSource();
        var output = Output();
        var transport = new Transport { BeforeWriteReturn = () => cancel.Cancel(), WriteReply = new() {
            State = OutputWriteState.Completed, Code = WriteCodes.Completed, MutationMayHaveOccurred = true, ConfirmedWrittenIds = ["table"] } };
        await using var adapter = new WorkbookAdapter(new Ready(), transport);
        Assert.AreEqual(OutputWriteState.Completed, (await adapter.WriteAsync(output.Plan, output.Intent, cancellationToken: cancel.Token)).State);
    }

    [TestMethod]
    public async Task UnverifiedWriterReplyRemainsMutationUncertain()
    {
        var output = Output();
        await using var adapter = new WorkbookAdapter(new Ready(), new Transport());
        Assert.AreEqual(OutputWriteState.PartiallyWritten, (await adapter.WriteAsync(output.Plan, output.Intent)).State);
    }

    [TestMethod]
    public async Task ContradictoryWriteStateAndCodeCannotClaimSuccess()
    {
        var output = Output();
        var transport = new Transport { WriteReply = new() { State = OutputWriteState.Completed, Code = WriteCodes.Rejected,
            MutationMayHaveOccurred = true, ConfirmedWrittenIds = ["table"] } };
        await using var adapter = new WorkbookAdapter(new Ready(), transport);
        Assert.AreEqual(OutputWriteState.PartiallyWritten, (await adapter.WriteAsync(output.Plan, output.Intent)).State);
    }

    [TestMethod]
    public async Task TargetOrRegionMismatchNeverInvokesTheMockWriter()
    {
        var output = Output();
        var target = new SpreadsheetOutputTarget { Destination = SpreadsheetOutputDestination.CurrentWorksheet };
        var wrong = new WriteIntent("different-plan", "different-target", target, [new WriteRegion("wrong", new OutputRectangle(2, 2, 2, 2))]);
        var transport = new Transport();
        await using var adapter = new WorkbookAdapter(new Ready(), transport);
        Assert.AreEqual(OutputWriteState.RejectedBeforeWrite, (await adapter.WriteAsync(output.Plan, wrong)).State);
        Assert.AreEqual(0, transport.Writes);
    }

    [TestMethod]
    public void DevelopmentStagesAreBoundedAllowlistedAndDisabledInRelease()
    {
        Assert.AreEqual(0, new WorkbookDiagnostics().Snapshot().Length);
        var trace = new WorkbookDiagnostics(true);
        trace.Record("SECRET");
        for (int i = 0; i < 100; i++) trace.Record("cs.read-started");
#if DEBUG
        Assert.IsTrue(trace.Enabled);
        Assert.AreEqual(80, trace.Snapshot().Length);
        Assert.IsTrue(trace.Snapshot().All(e => e.Code == "cs.read-started" && e.ElapsedMs >= 0));
        trace.Snapshot()[0] = new("SECRET", 0);
        Assert.AreEqual("cs.read-started", trace.Snapshot()[0].Code);
#else
        Assert.IsFalse(trace.Enabled);
        Assert.AreEqual(0, trace.Snapshot().Length);
#endif
    }

    [DataTestMethod]
    [DataRow("begin", "cs.begin-started")]
    [DataRow("tile", "cs.tile-started")]
    [DataRow("finish", "cs.finish-started")]
    public async Task CSharpDeadlineIdentifiesStageAndRejectsLateCompletionBeforeSuccessfulRetry(string stage, string expected)
    {
        var trace = new WorkbookDiagnostics(true);
        var fake = new Transport { PendingStage = stage, Pending = new(TaskCreationOptions.RunContinuationsAsynchronously) };
        await using var adapter = new WorkbookAdapter(new Ready(), fake, trace);
        var result = await adapter.ReadSelectionAsync(new InputSizeLimits(timeBudgetMilliseconds: 100));
        Assert.AreEqual("input.time-budget", result.Code);
        Assert.IsNull(result.Value);
#if DEBUG
        Assert.IsTrue(trace.Snapshot().Any(e => e.Code == expected));
        Assert.AreEqual(1, trace.Snapshot().Count(e => e.Code == "cs.timeout"));
        Assert.IsFalse(trace.Snapshot().Any(e => e.Code == "cs.js-timeout-received" || e.Code == "cs.read-completed"));
#endif
        var count = trace.Snapshot().Length;
        fake.Pending.SetResult(new() { Code = "workbook.ok", Metadata = Fixture().Metadata });
        await Task.Yield();
        Assert.AreEqual(count, trace.Snapshot().Length);
        fake.PendingStage = null;
        Assert.AreEqual("workbook.ok", (await adapter.ReadSelectionAsync()).Code);
    }

    [TestMethod]
    public async Task JavaScriptBudgetReplyHasDifferentOriginFromCSharpCancellation()
    {
        var trace = new WorkbookDiagnostics(true);
        var fake = new Transport { BeginCode = "input.time-budget" };
        await using var adapter = new WorkbookAdapter(new Ready(), fake, trace);
        Assert.AreEqual("input.time-budget", (await adapter.ReadSelectionAsync()).Code);
#if DEBUG
        Assert.IsTrue(trace.Snapshot().Any(e => e.Code == "cs.js-timeout-received"));
        Assert.IsFalse(trace.Snapshot().Any(e => e.Code == "cs.timeout"));
#endif
        fake.BeginCode = "workbook.ok";
        Assert.AreEqual("workbook.ok", (await adapter.ReadSelectionAsync()).Code);
    }

    [TestMethod]
    public async Task DelayedPaneReadinessGatesTransportAndMetadataComparisonDoesNotReadTiles()
    {
        var ready = new Ready { Pending = new(TaskCreationOptions.RunContinuationsAsynchronously) };
        var fake = new Transport();
        await using var adapter = new WorkbookAdapter(ready, fake);
        var pending = adapter.InspectSelectionAsync();
        Assert.AreEqual(0, fake.Begins);
        ready.Pending.SetResult(ready.Status);
        Assert.AreEqual("workbook.ok", (await pending).Code);
        Assert.AreEqual(0, fake.Tiles);
        Assert.AreEqual("workbook.ok", (await adapter.ReadSelectionAsync()).Code);
        Assert.IsTrue(fake.Tiles > 0);
    }

    [DataTestMethod]
    [DataRow(false)] [DataRow(true)]
    public async Task CancelOrDisposeDuringPayloadDoesNotAcceptLateResult(bool dispose)
    {
        var fake = new Transport { PendingStage = "tile", Pending = new(TaskCreationOptions.RunContinuationsAsynchronously) };
        using var cancellation = new CancellationTokenSource();
        var trace = new WorkbookDiagnostics(true);
        await using var adapter = new WorkbookAdapter(new Ready(), fake, trace);
        var pending = adapter.ReadSelectionAsync(cancellationToken: cancellation.Token);
        Assert.AreEqual(1, fake.Tiles);
        if (dispose) await adapter.DisposeAsync(); else cancellation.Cancel();
        Assert.AreEqual("user.cancelled", (await pending).Code);
        fake.Pending.SetResult(new() { Code = "workbook.ok", Metadata = Fixture().Metadata });
        await Task.Yield();
        Assert.IsFalse(trace.Snapshot().Any(e => e.Code == "cs.read-completed"));
        if (!dispose) { fake.PendingStage = null; Assert.AreEqual("workbook.ok", (await adapter.ReadSelectionAsync()).Code); }
    }

    internal sealed class Ready : IOfficeHostReadiness
    {
        public HostStatus Status { get; set; } = new(HostState.Excel, "office.excel-ready", "OfficeOnline");
        public int Calls, Disposals;
        public bool Throw, Hang;
        public TaskCompletionSource<HostStatus>? Pending;
        public Task<HostStatus> InitializeAsync(CancellationToken cancellationToken = default, bool retry = false)
        { Calls++; if (Throw) throw new Exception("SECRET"); return Pending?.Task ?? (Hang ? new TaskCompletionSource<HostStatus>().Task : Task.FromResult(Status)); }
        public ValueTask DisposeAsync() { Disposals++; return ValueTask.CompletedTask; }
    }

    [DataTestMethod]
    [DataRow(1999)]
    [DataRow(2000)]
    public async Task SimpleCorrespondenceCapturesExactGeneralRectangleWithinSnapshotBudget(int rows)
    {
        const int columns = 250;
        const int startRow = 12;
        const int startColumn = 2;
        var address = $"B12:{SpreadsheetRangeAddress.ColumnLetters(startColumn + columns - 1)}{startRow + rows - 1}";
        var reference = SpreadsheetRangeReference.FromAddress(address, "Numeric counts");
        reference.WorksheetId = "counts";
        var transport = new Transport
        {
            ReadReference = tile =>
            {
                var metadata = new RangeMetadata { WorksheetId = tile.WorksheetId,
                    WorksheetName = tile.WorksheetName, Address = tile.Address, StartRow = tile.StartRow,
                    StartColumn = tile.StartColumn, RowCount = tile.RowCount, ColumnCount = tile.ColumnCount };
                var payload = Enumerable.Range(0, tile.RowCount).Select(row =>
                    Enumerable.Range(0, tile.ColumnCount).Select(column => new CellReply {
                        Kind = SpreadsheetCellKind.Number, NumberValue = 1 + (row + tile.StartRow + column) % 13,
                        NumberFormat = new string("General".ToCharArray()), TextValue = "", NativeErrorCode = ""
                    }).ToList()).ToList();
                return (metadata, payload);
            }
        };
        await using var adapter = new WorkbookAdapter(new Ready(), transport);
        var prefix = new WorksheetCellPrefix(rows, columns, rows * columns);
        var captured = await adapter.ReadSimpleCorrespondencePrefixAsync(reference, prefix, default);
        Assert.IsTrue(captured.Succeeded, captured.Code);
        Assert.AreEqual(rows * columns, transport.PayloadCells);
        Assert.AreEqual(address, captured.Value!.Address);
        Assert.AreEqual("counts", captured.Value.WorksheetId);
        Assert.AreEqual(1d + (startRow + rows - 1 + columns - 1) % 13, captured.Value.Rows[^1][^1].NumberValue);
        Assert.AreSame(CorrespondenceSnapshotBudget.General, captured.Value.Rows[^1][^1].NumberFormat);
        GeeWorkerContract.ValidateSimpleCorrespondenceRange(captured.Value);
        var wire = MultivariateWorkerContract.Prepare(captured.Value, new CorrespondenceAnalysisOptions()).EncodeStandalone();
        Assert.IsTrue(wire.StartsWith("{\"CompactCells\":true,", StringComparison.Ordinal));
        Assert.IsTrue(wire.Length < (long)rows * columns * 20, "Finite General counts should use one short binary64 token each.");
        Assert.AreEqual(0, transport.Writes);
    }

    [TestMethod]
    public void SimpleCorrespondenceBudgetChargesMixedTextAndChecksSeparateShapeLimits()
    {
        var ownedFormat = new string("General".ToCharArray());
        var cell = SpreadsheetCellValue.NumberCell(1);
        cell.NumberFormat = ownedFormat;
        var budget = new CorrespondenceSnapshotBudget(2000, 500000);
        for (int i = 0; i < 500000 && budget.Fits; i++) budget.Admit(cell);
        Assert.IsFalse(budget.Fits, "Distinct format storage must be charged.");
        var mixed = new CorrespondenceSnapshotBudget(2000, 500000);
        var label = SpreadsheetCellValue.TextCell(new string('x', 32767));
        for (int i = 0; i < 250 && mixed.Fits; i++) mixed.Admit(label);
        Assert.IsFalse(mixed.Fits, "Bounded mixed capture must charge full text.");
        Assert.AreEqual("correspondence.source-capacity",
            AnalysisPilotState.PlanCorrespondenceCapture(2001, 250, 500250, false, false).Refusal);
        Assert.IsNull(AnalysisPilotState.PlanCorrespondenceCapture(2, 255, 510, false, false).Refusal);
        Assert.IsNull(AnalysisPilotState.PlanCorrespondenceCapture(2, 256, 512, false, false).Refusal);
        Assert.AreEqual("correspondence.column-capacity",
            AnalysisPilotState.PlanCorrespondenceCapture(2, 257, 514, false, false).Refusal);
    }

    [TestMethod]
    public void CompactCorrespondenceDispatchPreservesMixedCellsAndRejectsMismatchedWire()
    {
        var negativeZero = SpreadsheetCellValue.NumberCell(BitConverter.Int64BitsToDouble(long.MinValue));
        negativeZero.NumberFormat = CorrespondenceSnapshotBudget.General;
        var formatted = SpreadsheetCellValue.NumberCell(1.25);
        formatted.NumberFormat = "0.00";
        var label = SpreadsheetCellValue.TextCell("Source \ud800\r\n");
        var error = new SpreadsheetCellValue { Kind = SpreadsheetCellKind.CellError, TextValue = "#N/A",
            NativeErrorCode = "native-na", NumberFormat = "General" };
        var sample = new SpreadsheetRangeData { WorkbookId = "workbook-id", WorksheetId = "source-id",
            WorksheetName = "Input", Address = "B12:D13", StartRow = 12, StartColumn = 2, RowCount = 2, ColumnCount = 3,
            Rows = [[label, negativeZero, formatted], [error, SpreadsheetCellValue.BooleanCell(false), SpreadsheetCellValue.BlankCell()]] };
        var wire = MultivariateWorkerContract.Prepare(sample, new CorrespondenceAnalysisOptions()).EncodeStandalone();
        Assert.IsTrue(wire.Contains("\"8000000000000000\"", StringComparison.Ordinal));
        static MultivariateWorkerRequest Decode(string value) =>
            MultivariateWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(value)));
        var restored = Decode(wire).First;
        Assert.AreEqual("workbook-id", restored.WorkbookId);
        Assert.AreEqual("source-id", restored.WorksheetId);
        Assert.AreEqual("B12:D13", restored.Address);
        Assert.AreEqual(label.TextValue, restored.Rows[0][0].TextValue);
        Assert.AreEqual(long.MinValue, BitConverter.DoubleToInt64Bits(restored.Rows[0][1].NumberValue));
        Assert.AreSame(CorrespondenceSnapshotBudget.General, restored.Rows[0][1].NumberFormat);
        Assert.AreEqual(formatted.NumberValue, restored.Rows[0][2].NumberValue);
        Assert.AreEqual(formatted.NumberFormat, restored.Rows[0][2].NumberFormat);
        Assert.AreEqual(error.NativeErrorCode, restored.Rows[1][0].NativeErrorCode);
        Assert.AreEqual(SpreadsheetCellKind.Bool, restored.Rows[1][1].Kind);
        Assert.AreEqual(SpreadsheetCellKind.Blank, restored.Rows[1][2].Kind);
        Assert.ThrowsException<JsonException>(() => Decode(wire.Replace("\"8000000000000000\"", "\"7ff0000000000000\"", StringComparison.Ordinal)));
        Assert.ThrowsException<JsonException>(() => Decode(wire.Replace("\"CompactCells\":true,", "", StringComparison.Ordinal)));
    }

    internal sealed class Transport(int fixture = 0) : IWorkbookTransport
    {
        public int Begins, Tiles, Cancelled, Disposals, Writes;
        public bool Hang;
        public string? PendingStage;
        public TaskCompletionSource<ReadReply?>? Pending;
        public string BeginCode = "workbook.ok";
        public Action? AfterTile, BeforeWriteReturn;
        public Action<ReadReply>? ChangeReply;
        public WriteReply? WriteReply;
        public Func<SpreadsheetRangeReference, (RangeMetadata Metadata, List<List<CellReply>> Rows)>? ReadReference;
        public List<string> Addresses { get; } = [];
        public int PayloadCells;
        private InputSizeLimits limits = new();
        private int row, col;
        private (RangeMetadata Metadata, List<List<CellReply>> Rows)? active;
        public Task<ReadReply?> BeginReadAsync(string id, InputSizeLimits policy, SpreadsheetRangeReference? reference, bool metadataOnly, CancellationToken token)
        {
            Begins++; limits = policy; row = col = 0;
            active = reference is not null && ReadReference is not null ? ReadReference(reference) : null;
            if (active is { } source) Addresses.Add(source.Metadata.Address!);
            if (PendingStage == "begin") return Pending!.Task;
            return Hang ? new TaskCompletionSource<ReadReply?>().Task : Task.FromResult<ReadReply?>(new() { Code = BeginCode, Metadata = (active ?? Fixture(fixture)).Metadata });
        }
        public Task<ReadReply?> ReadNextAsync(string id, CancellationToken token)
        {
            Tiles++;
            if (PendingStage == "tile") return Pending!.Task;
            var source = active ?? Fixture(fixture);
            int width = Math.Min(source.Metadata.ColumnCount, limits.MaxChunkCells), height = Math.Max(1, limits.MaxChunkCells / width);
            var rows = source.Rows.Skip(row).Take(height).Select(r => r.Skip(col).Take(width).ToList()).ToList();
            var reply = new ReadReply { Code = "workbook.ok", Metadata = source.Metadata, RowOffset = row, ColumnOffset = col, Rows = rows };
            PayloadCells += rows.Sum(r => r.Count);
            col += width;
            if (col >= source.Metadata.ColumnCount) { col = 0; row += height; }
            reply.Done = row >= source.Metadata.RowCount;
            ChangeReply?.Invoke(reply); AfterTile?.Invoke();
            return Task.FromResult<ReadReply?>(reply);
        }
        public Task<ReadReply?> FinishReadAsync(string id, CancellationToken token) => PendingStage == "finish" ? Pending!.Task : Task.FromResult<ReadReply?>(new() { Code = "workbook.ok", Metadata = (active ?? Fixture(fixture)).Metadata });
        public Task CancelAsync(string id) { Cancelled++; return Task.CompletedTask; }
        public Task<WriteReply?> WriteAsync(OfficeOutputPlan plan, WriteIntent intent, WriteConsent? consent, CancellationToken token)
        { Writes++; BeforeWriteReturn?.Invoke(); return Task.FromResult(WriteReply); }
        public ValueTask DisposeAsync() { Disposals++; return ValueTask.CompletedTask; }
    }

    private sealed class Runtime : IJSRuntime, IJSObjectReference
    {
        public WorksheetCatalogReply? CatalogReply;
        public PilotReply? PinReply;
        public string? FailAt;
        public string? BlockAt;
        public TaskCompletionSource<bool>? Pause;
        public List<string> Calls { get; } = [];
        public int Disposals;
        public ValueTask<T> InvokeAsync<T>(string identifier, object?[]? args) => InvokeAsync<T>(identifier, default, args);
        public async ValueTask<T> InvokeAsync<T>(string identifier, CancellationToken token, object?[]? args)
        {
            Calls.Add(identifier);
            if (identifier == FailAt) throw new JSException("SECRET worksheet URL/values");
            if (identifier == BlockAt) await Pause!.Task;
            if (identifier is "import" or "create") return (T)(object)this;
            if (identifier == "pinSource") return (T)(object?)PinReply!;
            if (identifier == "getWorksheets") return (T)(object?)CatalogReply!;
            return default!;
        }
        public ValueTask DisposeAsync() { Disposals++; return ValueTask.CompletedTask; }
    }
}
