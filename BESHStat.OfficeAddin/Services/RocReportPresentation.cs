using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal static class RocReportPresentation
{
    internal static bool IsClassAnnotation(ChartLabel label) => label.Key is
        "roc-positive-class" or "roc-positive-source" or "roc-negative-class" or "roc-negative-source";

    internal static bool HasOnlyClassAnnotations(ChartDescription chart) => chart.ReferenceKey == "roc-curve" &&
        chart.Annotations.Count == 4 && chart.Annotations.All(IsClassAnnotation);

    internal static string? ChartDescription(ChartDescription chart, OfficeStrings strings)
    {
        if (!HasOnlyClassAnnotations(chart)) return null;
        var labels = chart.Annotations.ToDictionary(label => label.Key, label => label.Text, StringComparer.Ordinal);
        var roc = chart.Series.FirstOrDefault(series => series.Id == "roc");
        if (roc is null) return null;
        var lower = roc.GroupKey?.StartsWith("lower-positive-", StringComparison.Ordinal) == true;
        return strings.Format("RocReportChartDescription",
            labels["roc-positive-class"], Source(labels["roc-positive-source"], strings),
            labels["roc-negative-class"], Source(labels["roc-negative-source"], strings),
            strings[lower ? "RocReportLowerRule" : "RocReportHigherRule"]);
    }

    internal static OutputDocument LocalizeDocument(OutputDocument document, OfficeStrings? strings) =>
        strings is null || !document.Artifacts.OfType<OutputTableArtifact>().Any(IsRocTable)
            ? document : new(document.Artifacts.Select(item => item is OutputTableArtifact table ? LocalizeTable(table, strings) : item));

    internal static OutputTableArtifact LocalizeTable(OutputTableArtifact table, OfficeStrings? strings)
    {
        if (strings is null || !IsRocTable(table)) return table;
        var model = table.Model;
        var cells = model.Values;
        if (table.Id == OutputDocument.DistributionRocCutoffsTableId)
        {
            cells[0, 0] = strings["RocReportCutoff"];
            cells[0, 1] = strings["RocReportSensitivity"];
            cells[0, 2] = strings["RocReportSpecificity"];
        }
        else
        {
            var slovak = strings.Culture.TwoLetterISOLanguageName == "sk";
            cells[0, 0] = strings["RocReportTitle"];
            for (var row = 1; row < table.RowCount; row++)
            {
                if (cells[row, 0] is not string label) continue;
                switch (label)
                {
                    case "Positive class": cells[row, 0] = strings["RocReportPositive"]; break;
                    case "Negative class": cells[row, 0] = strings["RocReportNegative"]; break;
                    case "Positive source":
                    case "Negative source":
                        cells[row, 0] = strings[label == "Positive source" ? "RocReportPositiveSource" : "RocReportNegativeSource"];
                        if (cells[row, 1] is string source) cells[row, 1] = Source(source, strings);
                        break;
                    case "Score direction":
                        cells[row, 0] = strings["RocReportDirection"];
                        cells[row, 1] = strings[Equals(cells[row, 1], "Lower scores") ? "RocReportLower" : "RocReportHigher"];
                        break;
                    case "Decision rule":
                        cells[row, 0] = strings["RocReportRule"];
                        cells[row, 1] = strings[cells[row, 1] is string rule && rule.StartsWith("score ≤", StringComparison.Ordinal)
                            ? "RocReportLowerRule" : "RocReportHigherRule"];
                        break;
                    case "Wilcoxon AUC": cells[row, 0] = strings["RocReportAuc"]; break;
                    case "DeLong Standard error": cells[row, 0] = strings["RocReportDeLongSe"]; break;
                    case "Hanley–McNeil Standard error": cells[row, 0] = strings["RocReportHanleySe"]; break;
                    case "Two-sided p-value (AUC different from 0.5)": cells[row, 0] = strings["RocReportPValue"]; break;
                    default:
                        if (!slovak || !label.EndsWith("confidence interval", StringComparison.OrdinalIgnoreCase)) break;
                        cells[row, 0] = label[..^"confidence interval".Length].Replace('.', ',') + strings["RocReportConfidenceInterval"];
                        if (cells[row, 1] is string interval)
                            cells[row, 1] = interval == "Unavailable" ? strings["RocReportUnavailable"]
                                : interval.Replace('.', ',').Replace(" to ", " až ", StringComparison.Ordinal);
                        break;
                }
            }
        }
        return new(table.Id, model, table.Caption);
    }

    private static bool IsRocTable(OutputTableArtifact table) =>
        table.Id is OutputDocument.DistributionRocSummaryTableId or OutputDocument.DistributionRocCutoffsTableId;

    internal static string Source(string source, OfficeStrings strings)
    {
        foreach (var (prefix, key) in SourcePrefixes)
            if (source.StartsWith(prefix, StringComparison.Ordinal)) return strings[key] + source[prefix.Length..];
        return source;
    }

    private static readonly (string Prefix, string Resource)[] SourcePrefixes =
    [
        ("column:", "RocReportSelectedColumn"),
        ("row:", "RocReportSelectedRow"),
        ("id:text:", "RocReportTextId"),
        ("id:number:", "RocReportNumericId"),
        ("id:boolean:", "RocReportBooleanId"),
        ("group:", "RocReportSelectedGroup")
    ];
}
