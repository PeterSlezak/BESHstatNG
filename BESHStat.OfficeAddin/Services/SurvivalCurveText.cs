using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal static class SurvivalCurveText
{
    internal static ChartDescription? Localize(ChartDescription chart, OfficeStrings strings)
    {
        var titleKey = chart.ReferenceKey switch
        {
            "kaplan-meier" => "SurvivalKaplanMeier",
            "cox-survival" => "CoxSurvivalCurve",
            "aalen-johansen-cif" or "fine-gray-observed-cif" => "CompetingRiskObservedCif",
            "fine-gray-predicted-cif" => "CompetingRiskPredictedCif",
            _ => null
        };
        if (titleKey is null) return null;

        var km = chart.ReferenceKey == "kaplan-meier";
        var cox = chart.ReferenceKey == "cox-survival";
        var generatedTitle = strings[titleKey];
        var title = km && chart.DisplayTitle ? chart.Title : generatedTitle;
        var description = strings[chart.ReferenceKey switch
        {
            "kaplan-meier" => "KaplanMeierCurveDescription",
            "cox-survival" => chart.Series.Any(s => s.Id.StartsWith("profile-", StringComparison.Ordinal))
                ? "CoxProfileCurveDescription" : "CoxBaselineCurveDescription",
            "fine-gray-predicted-cif" => "CompetingRiskPredictedCifDescription",
            _ => "CompetingRiskObservedCifDescription"
        }];

        ChartAxis? x = chart.XAxis, y = chart.YAxis;
        if (x is not null && y is not null)
        {
            var unitKey = "SurvivalUnit_" + x.Units;
            var units = strings[unitKey] == unitKey ? x.Units : strings[unitKey];
            x = new(x.Scale, units.Length == 0 ? strings["CoxTimeAxis"] : strings.Format("SurvivalTimeAxis", units),
                units, x.Minimum, x.Maximum, x.MajorUnit, x.Order, x.Categories);
            y = new(y.Scale, strings[km || cox ? "SurvivalProbability" : "CompetingRiskCifAxis"], y.Units,
                y.Minimum, y.Maximum, y.MajorUnit, y.Order, y.Categories);
        }

        var profile = 0;
        var localizedNames = new Dictionary<string, string>(StringComparer.Ordinal);
        var series = chart.Series.Select(s =>
        {
            var name = s.Name;
            if (km && s.Role is ChartSeriesRole.Censor or ChartSeriesRole.LowerConfidence or ChartSeriesRole.UpperConfidence)
                name = strings.Format("SurvivalCurveRole_" + s.Role, s.GroupLabel ?? "");
            else if (cox)
            {
                name = s.Id.StartsWith("profile-", StringComparison.Ordinal)
                    ? strings.Format("CoxProfileNumber", ++profile) : strings["CoxBaseline"];
                if (!string.IsNullOrEmpty(s.GroupLabel)) name += " | " + s.GroupLabel;
            }
            else if (s.GroupKey == "pooled" && name.StartsWith("Pooled | ", StringComparison.Ordinal))
                name = strings["CompetingRiskPooledCif"] + name["Pooled".Length..];
            if (name != s.Name) localizedNames.Add(s.Id, name);
            return new ChartSeries(s.Id, name, s.Role, s.Connection, s.Marker, s.Points,
                s.GroupKey, s.GroupLabel, s.Color, s.Dashed, s.Emphasis, s.ColorKey);
        }).ToArray();
        return new(chart.Id, chart.ArtifactId, chart.ReferenceKey, title, generatedTitle, chart.Purpose, description,
            chart.Kind, chart.Availability, x, y, series, chart.DisplayTitle, chart.ShowLegend,
            chart.Legend.Select(item => new ChartLabel(item.Key, localizedNames.GetValueOrDefault(item.Key, item.Text))),
            chart.Diagnostic, chart.Warnings, chart.Annotations.Select(label => label.Key == "pooled-within-groups"
                ? new ChartLabel(label.Key, strings["SurvivalPooledCurve"]) : label), chart.Dependencies);
    }
}
