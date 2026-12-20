using System.Text.Json;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed record FittedArtifactChoice(string Id, string Label, string Kind, bool InferenceAvailable);

internal sealed class FittedModelReceipt
{
    private const string IdentityTable = "table-fitted-model-identity";
    private const string Profiles = "table-cox-profile-predictions";
    private const string Vertices = "table-cox-survival-vertices";
    private const string AllMmrmFamilies = "all-mmrm-families";
    private static readonly IReadOnlyDictionary<string, string> MmrmFamilies =
        new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["table-mmrm-advanced-mean-visit"] = "MeansByVisit",
            ["table-mmrm-advanced-mean-group"] = "MeansByGroup",
            ["table-mmrm-advanced-change-visit"] = "ChangesByVisit",
            ["table-mmrm-advanced-change-group"] = "ChangesByGroup",
            ["table-mmrm-advanced-group-difference"] = "GroupDifferences",
            ["table-mmrm-advanced-difference-in-change"] = "DifferencesInChange"
        };
    private readonly OutputDocument captured;
    private readonly string model;
    private readonly string catalog;
    private readonly string choicePrefix;

    private FittedModelReceipt(string id, string model, OutputDocument captured)
    {
        Id = id;
        this.model = model;
        this.captured = captured;
        (catalog, choicePrefix) = model switch
        {
            AnalysisIds.Mmrm => ("table-mmrm-post-fit-choices", "table-mmrm-comparison-"),
            AnalysisIds.Lmm => ("table-lmm-post-fit-choices", "table-lmm-population-mean-"),
            _ => ("", "")
        };
        Choices = Array.AsReadOnly(ReadChoices());
    }

    internal string Id { get; }
    internal IReadOnlyList<FittedArtifactChoice> Choices { get; }
    internal string? DefaultChoice => Choices.FirstOrDefault()?.Id switch
    {
        AllMmrmFamilies => AllMmrmFamilies,
        "all-profiles" => "all-profiles",
        _ => null
    };

    internal static bool IsMmrmFamily(string id) => MmrmFamilies.ContainsKey(id);

    internal static void ValidateRequestId(string? id)
    {
        if (id is not null && !Guid.TryParseExact(id, "N", out _))
            throw new JsonException("Invalid fitted model identity.");
    }

    internal static OutputDocument Attach(OutputDocument output, string? id, string model,
        SpreadsheetRangeData source, double alpha)
    {
        if (id is null || !output.Artifacts.OfType<OutputTableArtifact>().Any() ||
            model == AnalysisIds.CoxPh && CoxWorkerContract.IsPreflightDocument(output))
            return output;
        object[,] values = {
            { "Fit ID", "Model", "Worksheet", "Source", "Source revision", "Start row", "Start column", "Alpha" },
            { id, model, source.WorksheetName, source.Address, source.SelectionRevision ?? "", source.StartRow, source.StartColumn, alpha }
        };
        return new(output.Artifacts.Append(new OutputTableArtifact(IdentityTable,
            new ResultTableOutputModel(values, headerTopRows: 1), "Fitted model identity")));
    }

    internal static FittedModelReceipt? Read(OutputDocument output, string id, string model,
        SpreadsheetRangeData source, double alpha)
    {
        var identity = Find(output, IdentityTable);
        if (identity is null)
        {
            if (output.Artifacts.OfType<OutputDiagnosticArtifact>().Any(item => item.Severity == OutputDiagnosticSeverity.Fault))
                return null;
            throw new FormatException("Missing fitted model identity.");
        }
        var values = identity.Model.Values;
        if (identity is not { RowCount: 2, ColumnCount: 8 } || !Equals(values[1, 0], id) ||
            !Equals(values[1, 1], model) || !Equals(values[1, 2], source.WorksheetName) ||
            !Equals(values[1, 3], source.Address) || !Equals(values[1, 4], source.SelectionRevision ?? "") ||
            Number(values[1, 5]) != source.StartRow || Number(values[1, 6]) != source.StartColumn ||
            Number(values[1, 7]) != alpha)
            throw new FormatException("Mismatched fitted model identity.");
        return new(id, model, output);
    }

    internal OutputDocument Select(string? choice)
    {
        if (choice is not null && Choices.All(item => item.Id != choice))
            throw new ArgumentException("Unknown fitted artifact.", nameof(choice));
        if (model == AnalysisIds.CoxPh)
        {
            return new(captured.Artifacts.Select(item => item switch
            {
                OutputTableArtifact table when table.Id == Vertices => FilterProfiles(table, choice, includeBaseline: true),
                OutputTableArtifact table when table.Id == Profiles && choice != "all-profiles" =>
                    FilterProfiles(table, choice, includeBaseline: false),
                _ => item
            }).Where(item => item is not null).Select(item => item!));
        }
        return new(captured.Artifacts.Where(item => item.Id != catalog &&
            (!item.Id.StartsWith(choicePrefix, StringComparison.Ordinal) || item.Id == choice) &&
            (model != AnalysisIds.Mmrm || !IsMmrmFamily(item.Id) || choice == AllMmrmFamilies || item.Id == choice)));
    }

    private FittedArtifactChoice[] ReadChoices()
    {
        if (model == AnalysisIds.CoxPh)
        {
            var profileTable = Find(captured, Profiles);
            if (profileTable is null) return [];
            var m = profileTable.Model;
            if (m.ColumnCount < 10 || m.HeaderTopRows != 1 || m.TitleRows != 0)
                throw new FormatException("Invalid Cox profile artifact.");
            var profiles = Enumerable.Range(1, m.RowCount - m.FooterRows - 1)
                .Select(row => IntegralProfile(m.Values[row, 0])).Distinct().ToArray();
            if (profiles.Length == 0 || !profiles.SequenceEqual(Enumerable.Range(1, profiles.Length)))
                throw new FormatException("Invalid Cox profile order.");
            return [new("all-profiles", "", "CoxProfiles", true),
                .. profiles.Select(profile => new FittedArtifactChoice(
                    FormattableString.Invariant($"profile-{profile}"), profile.ToString(System.Globalization.CultureInfo.InvariantCulture), "CoxProfile", true))];
        }
        var choiceTable = Find(captured, catalog);
        var choices = new List<FittedArtifactChoice>();
        if (choiceTable is not null)
        {
            var m = choiceTable.Model;
            if (m.ColumnCount != 4 || m.HeaderTopRows != 1 || m.FooterRows != 0 || m.TitleRows != 0 || m.RowCount > 513)
                throw new FormatException("Invalid fitted artifact catalog.");
            var ids = new HashSet<string>(StringComparer.Ordinal);
            for (var row = 1; row < m.RowCount; row++)
            {
                if (m.Values[row, 0] is not string id || m.Values[row, 2] is not string kind ||
                    !ValidChoiceIdentity(id, kind) ||
                    !ids.Add(id) || Find(captured, id) is null || m.Values[row, 1] is not string label ||
                    m.Values[row, 3] is not ("Available" or "InferenceUnavailable"))
                    throw new FormatException("Invalid fitted artifact choice.");
                choices.Add(new(id, label, kind, Equals(m.Values[row, 3], "Available")));
            }
        }
        if (model == AnalysisIds.Mmrm)
        {
            var actual = captured.Artifacts.OfType<OutputTableArtifact>()
                .Where(table => IsMmrmFamily(table.Id)).Select(table => table.Id).ToArray();
            var listed = choices.Where(choice => IsMmrmFamily(choice.Id)).Select(choice => choice.Id).ToArray();
            if (actual.Length != listed.Length || !actual.ToHashSet(StringComparer.Ordinal).SetEquals(listed) ||
                listed.Length > 0 && listed.Length != choices.Count)
                throw new FormatException("Invalid MMRM family selection.");
            if (listed.Length > 0)
                choices.Insert(0, new(AllMmrmFamilies, "", "AllMmrmFamilies", true));
        }
        if (model == AnalysisIds.Lmm)
        {
            if (Find(captured, "table-lmm-observations") is not null)
                choices.Add(new("table-lmm-observations", "", "LmmObservations", true));
            if (Find(captured, "table-lmm-random-effects") is not null)
                choices.Add(new("table-lmm-random-effects", "", "LmmRandomEffects", true));
        }
        return choices.ToArray();
    }

    private bool ValidChoiceIdentity(string id, string kind) =>
        id.StartsWith(choicePrefix, StringComparison.Ordinal) ||
        model == AnalysisIds.Mmrm && MmrmFamilies.TryGetValue(id, out var expected) && expected == kind;

    private static OutputTableArtifact? FilterProfiles(OutputTableArtifact table, string? choice, bool includeBaseline)
    {
        if (choice == "all-profiles") return table;
        if (choice is null && !includeBaseline) return null;
        var model = table.Model;
        if (model.HeaderTopRows != 1 || model.TitleRows != 0 || model.ColumnCount < 1)
            throw new FormatException("Invalid Cox profile geometry.");
        var rows = new List<int> { 0 };
        for (var row = 1; row < model.RowCount - model.FooterRows; row++)
        {
            var profile = IntegralProfile(model.Values[row, 0]);
            if ((includeBaseline && profile == 0) || choice == FormattableString.Invariant($"profile-{profile}"))
                rows.Add(row);
        }
        if (rows.Count == 1) return null;
        for (var row = model.RowCount - model.FooterRows; row < model.RowCount; row++) rows.Add(row);
        var values = new object[rows.Count, model.ColumnCount];
        for (var row = 0; row < rows.Count; row++)
            for (var column = 0; column < model.ColumnCount; column++)
                values[row, column] = model.Values[rows[row], column];
        return new(table.Id, new ResultTableOutputModel(values, headerTopRows: 1,
            headerLeftColumns: model.HeaderLeftColumns, footerRows: model.FooterRows), table.Caption);
    }

    private static OutputTableArtifact? Find(OutputDocument doc, string id) =>
        doc.Artifacts.OfType<OutputTableArtifact>().SingleOrDefault(item => item.Id == id);

    private static int IntegralProfile(object? value)
    {
        var number = Number(value);
        if (number is < 0 or > 512 || number != Math.Truncate(number))
            throw new FormatException("Invalid profile identity.");
        return (int)number;
    }

    private static double Number(object? value) => value switch
    {
        int number => number,
        long number => number,
        double number when double.IsFinite(number) => number,
        _ => throw new FormatException("Expected numeric fitted artifact value.")
    };
}
