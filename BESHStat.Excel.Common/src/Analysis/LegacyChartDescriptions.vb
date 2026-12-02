Option Explicit On
Option Strict On
Option Infer On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.survival
Imports BESHStatNG.Core.StatisticalProcessControl

''' <summary>Descriptions of existing plotted roles; never derives inference from coordinates or colors.</summary>
Public NotInheritable Class LegacyChartDescriptions
    Private Sub New()
    End Sub

    Public Shared Function KaplanMeierAnnotation(data As KaplanMeierPlotData, plotConfidence As Boolean) As String
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        Dim limits = If(plotConfidence,
            (100.0R * (1.0R - data.Alpha)).ToString("0.##", CultureInfo.CurrentCulture) & "% pointwise log-log confidence limits (Greenwood). ",
            "Confidence limits not plotted. ")
        Return limits & "+ marks censoring."
    End Function

    Public Shared Function KaplanMeier(data As KaplanMeierPlotData, plotConfidence As Boolean, timeTitle As String) As String
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        Dim warning As String = ""
        If plotConfidence AndAlso (data.LowerConfidenceLimit Is Nothing OrElse data.UpperConfidenceLimit Is Nothing OrElse
            data.LowerConfidenceLimit.Cast(Of Double)().Any(Function(v) Double.IsNaN(v) OrElse Double.IsInfinity(v)) OrElse
            data.UpperConfidenceLimit.Cast(Of Double)().Any(Function(v) Double.IsNaN(v) OrElse Double.IsInfinity(v))) Then
            warning = "Some prepared confidence coordinates are unavailable; unavailable values are not zero."
        End If
        Return ChartSemanticDescription.Create("Kaplan-Meier survival", timeTitle, "Survival probability (0 to 1)",
            KaplanMeierAnnotation(data, plotConfidence) & " Step curves retain observed event times. Limits are not a simultaneous confidence band. Group line patterns repeat after seven groups; the report retains group detail.",
            warning:=warning,
            seriesNames:=data.GroupLabels.Select(Function(label, index) label & " (" & KaplanMeierGroupLinePattern(index) & ")"))
    End Function

    Public Shared Function KaplanMeierGroupLinePattern(group As Integer) As String
        If group < 0 Then Throw New ArgumentOutOfRangeException(NameOf(group))
        Dim patterns As String() = {"solid", "dashed", "dotted", "dash-dot", "dash-dot-dot", "long dash", "long dash-dot"}
        Return patterns(group Mod patterns.Length)
    End Function

    Public Shared Function Cox(adjusted As Boolean) As String
        Return ChartSemanticDescription.Create("Cox survival", "Time", "Survival probability (0 to 1)",
            If(adjusted,
                "Baseline and adjusted survival. The adjusted curve uses the displayed covariate inputs; the first stratum supplies the default baseline and times. Other strata require the existing worksheet formula/time selection. No confidence limits are plotted.",
                "Baseline survival from the fitted model. No confidence limits are plotted."))
    End Function

    Public Shared Function ControlChart(result As SpcFitResult, panel As SpcPanelResult,
                                       presentation As SpcPanelPresentation, horizontalTitle As String) As String
        If result Is Nothing Then Throw New ArgumentNullException(NameOf(result))
        If panel Is Nothing Then Throw New ArgumentNullException(NameOf(panel))
        If presentation Is Nothing Then Throw New ArgumentNullException(NameOf(presentation))
        Dim meaning = "CL is the center line; UCL and LCL are control limits, not confidence limits. " &
            "LSL and USL, when present, are specification limits; Target is the supplied target. " &
            "Signal diamonds, when present, identify stored rule violations; R labels, when enabled, give rule numbers. Excluded points, when shown, use a distinct marker."
        Dim warnings = String.Join(" ", result.Warnings.Concat(panel.Warnings).Distinct())
        Return ChartSemanticDescription.Create(If(String.IsNullOrWhiteSpace(panel.DisplayName), "SPC control chart", panel.DisplayName & " control chart"), horizontalTitle, panel.ValueAxisTitle,
            meaning, warnings, presentation.Series.Select(Function(s) s.Name))
    End Function

    Public Shared Function BulletItem(item As BulletChartItem) As String
        If item Is Nothing Then Throw New ArgumentNullException(NameOf(item))
        Return ChartSemanticDescription.Create(If(String.IsNullOrWhiteSpace(item.MeasureLabel), "Bullet measure", item.MeasureLabel), "Measure scale", "",
            "Actual bar = " & Number(item.ActualValue) & "; target marker = " & Number(item.TargetValue) & ". " &
            If(item.HigherIsBetter, "Higher values are better. ", "Lower values are better. ") &
            "Qualitative ranges are descriptive supplied ranges, not confidence or control limits.")
    End Function

    Public Shared Function BulletBand(item As BulletChartItem, band As BulletChartBand) As String
        Return item.MeasureLabel & ": qualitative range " & (band.BandIndex + 1).ToString(CultureInfo.CurrentCulture) &
            ", " & Number(band.LowerBound) & " to " & Number(band.UpperBound) & "; descriptive supplied range."
    End Function

    Public Shared Function Dumbbell(result As DumbbellPlotResult, title As String, xQuantity As String,
                                    firstName As String, secondName As String, firstClosed As Boolean, secondClosed As Boolean,
                                    Optional endpointPairs As IEnumerable(Of String) = Nothing) As String
        If result Is Nothing Then Throw New ArgumentNullException(NameOf(result))
        Dim meaning = "First endpoint: " & firstName & If(firstClosed, " (hollow marker). ", " (selected open marker). ") &
            "Second endpoint: " & secondName & If(secondClosed, " (filled marker). ", " (selected open marker). ") &
            "Connectors join descriptive observations, not confidence intervals. "
        Dim warning = If(firstClosed AndAlso secondClosed, "", "Selected open markers have no hollow/filled distinction; named endpoint pairs provide the role detail. ")
        Dim categories = result.Categories
        If categories.Length > 24 Then warning &= "More than 24 categories: remaining endpoint pairs are omitted from this object description; use the original source table for complete per-category detail."
        Dim pairs As IEnumerable(Of String) = If(endpointPairs,
            categories.Take(24).Select(Function(c) c.CategoryLabel & ": " & firstName & "=" & Number(c.FirstValue) & "; " & secondName & "=" & Number(c.SecondValue)))
        pairs = pairs.Take(24)
        Return ChartSemanticDescription.Create(If(String.IsNullOrWhiteSpace(title), "Dumbbell plot", title), xQuantity, "Category", meaning, warning, pairs)
    End Function

    Public Shared Function SankeyNode(node As SankeyNode) As String
        If node Is Nothing Then Throw New ArgumentNullException(NameOf(node))
        Return "Sankey node " & node.Label & "; stage " & (node.StageIndex + 1).ToString(CultureInfo.CurrentCulture) &
            "; value " & Number(node.Value) & "."
    End Function

    Public Shared Function SankeyLink(source As SankeyNode, target As SankeyNode, link As SankeyLink) As String
        If source Is Nothing Then Throw New ArgumentNullException(NameOf(source))
        If target Is Nothing Then Throw New ArgumentNullException(NameOf(target))
        If link Is Nothing Then Throw New ArgumentNullException(NameOf(link))
        Return "Sankey flow from " & source.Label & " (stage " & (source.StageIndex + 1).ToString(CultureInfo.CurrentCulture) &
            ") to " & target.Label & " (stage " & (target.StageIndex + 1).ToString(CultureInfo.CurrentCulture) &
            "); weight " & Number(link.Value) & "."
    End Function

    Public Shared Function KiteMeaning(result As KiteChartResult) As String
        If result Is Nothing Then Throw New ArgumentNullException(NameOf(result))
        Dim options = result.Options
        Dim scale = If(options.ScaleMode = KiteScaleMode.CommonMaximum,
            "Common-maximum width scaling; magnitudes are comparable across series. ",
            "Per-series maximum width scaling; shapes can be compared but magnitudes are not comparable across series. ")
        Dim transform As String
        Select Case options.ValueTransform
            Case KiteValueTransform.SquareRoot : transform = "Square-root transform. "
            Case KiteValueTransform.LogOnePlus : transform = "Log(1 + value) transform. "
            Case Else : transform = "Linear values; no transform. "
        End Select
        Dim missing = If(options.MissingValueMode = KiteMissingValueMode.Gap,
            "Missing observations remain gaps. ", "The selected missing-value policy plots missing observations at zero width. ")
        Return scale & transform & missing & "Kite widths are descriptive magnitudes, not confidence regions."
    End Function

    Public Shared Function PolarMeaning(result As PolarPlotResult) As String
        If result Is Nothing Then Throw New ArgumentNullException(NameOf(result))
        Return "Angle unit: " & result.AngleUnit.ToString() & "; zero angle points " & result.ZeroAngle.ToString() &
            "; positive angles run " & result.Rotation.ToString().ToLowerInvariant() & ". Radius retains the supplied scale. " &
            "Group labels identify descriptive coordinates; no confidence limits are plotted."
    End Function

    Private Shared Function Number(value As Double) As String
        Return value.ToString("G17", CultureInfo.CurrentCulture)
    End Function
End Class
