Option Explicit On
Option Strict On
Option Infer On
Imports System
Imports System.Globalization
Imports System.Linq
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core
Imports BESHStatNG.Core.survival
Imports BESHStatNG.Core.StatisticalProcessControl
Imports BESHStatNG.Excel.Common

<TestClass>
Public Class LegacyChartSemanticTests
    <DataTestMethod><DataRow(0.01)><DataRow(0.1)><DataRow(0.2)>
    Public Sub KaplanMeierUsesCapturedAlphaPointwiseMethodAndCensorRole(alpha As Double)
        Dim errorText As String = Nothing
        Dim records = Global.BESHStatNG.Core.survival.Survival.CreatSurvivalData({1.0, 2.0, 3.0, 4.0, 5.0, 6.0}, {1, 0, 1, 1, 0, 1},
            {"A & Ω", "A & Ω", "A & Ω", "B < C", "B < C", "B < C"}, {"S", "S", "S", "S", "S", "S"}, errorText)
        Dim model As New Survival_KM_LR(records)
        Dim plot = model.GetKaplanMeierPlotData(alpha)
        Dim original = plot.SurvivalTime.Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray()
        Dim limits = plot.LowerConfidenceLimit.Cast(Of Double)().Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray()
        Dim text = LegacyChartDescriptions.KaplanMeier(plot, True, "Time (days)")
        StringAssert.Contains(text, (100 * (1 - alpha)).ToString("0.##", CultureInfo.CurrentCulture) & "% pointwise log-log confidence limits (Greenwood)")
        StringAssert.Contains(text, "+ marks censoring")
        StringAssert.Contains(text, "not a simultaneous confidence band")
        StringAssert.Contains(text, "A & Ω")
        StringAssert.Contains(text, "B < C")
        StringAssert.Contains(text, "Time (days)")
        Dim disabled = LegacyChartDescriptions.KaplanMeier(plot, False, "Time (days)")
        StringAssert.Contains(disabled, "Confidence limits not plotted")
        Assert.IsFalse(disabled.Contains("% pointwise"))
        CollectionAssert.AreEqual(original, plot.SurvivalTime.Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray())
        CollectionAssert.AreEqual(limits, plot.LowerConfidenceLimit.Cast(Of Double)().Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray())
    End Sub

    <TestMethod>
    Public Sub KaplanMeierUnavailableLimitAndRepeatedPatternsRemainExplicit()
        Dim plot As New KaplanMeierPlotData With {.Alpha = 0.1, .GroupLabels = {"one", "two"},
            .LowerConfidenceLimit = New Double(,){{Double.NaN, 0.0}}, .UpperConfidenceLimit = New Double(,){{1.0, Double.PositiveInfinity}}}
        Dim text = LegacyChartDescriptions.KaplanMeier(plot, True, "Time")
        StringAssert.Contains(text, "unavailable values are not zero")
        StringAssert.Contains(text, "one (solid)")
        StringAssert.Contains(text, "two (dashed)")
        Assert.AreEqual(7, Enumerable.Range(0, 7).Select(Function(i) LegacyChartDescriptions.KaplanMeierGroupLinePattern(i)).Distinct().Count())
        Assert.AreEqual("solid", LegacyChartDescriptions.KaplanMeierGroupLinePattern(7))
        StringAssert.Contains(text, "repeat after seven groups")
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() LegacyChartDescriptions.KaplanMeierGroupLinePattern(-1))
        Assert.IsTrue(Double.IsNaN(plot.LowerConfidenceLimit(0, 0)))
        Assert.IsTrue(Double.IsPositiveInfinity(plot.UpperConfidenceLimit(0, 1)))
    End Sub

    <TestMethod>
    Public Sub CoxFinalDescriptionNamesAdjustedAndFirstStratumWithoutInventingConfidence()
        Dim baseline = LegacyChartDescriptions.Cox(False)
        StringAssert.Contains(baseline, "Baseline survival")
        Assert.IsFalse(baseline.Contains("displayed covariate"))
        Dim adjusted = LegacyChartDescriptions.Cox(True)
        StringAssert.Contains(adjusted, "Baseline and adjusted survival")
        StringAssert.Contains(adjusted, "displayed covariate inputs")
        StringAssert.Contains(adjusted, "first stratum")
        StringAssert.Contains(adjusted, "No confidence limits are plotted")
        Assert.IsFalse(adjusted.Contains("residual plot"))
    End Sub

    <DataTestMethod><DataRow(True)><DataRow(False)>
    Public Sub BulletDescriptionDistinguishesStoredTargetDirectionAndQualitativeRange(higher As Boolean)
        Dim result = BulletChartCore.ComputeBasic({"Latency Ω"}, {12.0}, {10.0}, New Double(,) {{10, 20, 30}},
            New BulletChartOptions With {.DefaultDirection = If(higher, BulletChartDirection.HigherIsBetter, BulletChartDirection.LowerIsBetter)})
        Dim item = result.Items(0), before = BitConverter.DoubleToInt64Bits(item.ActualValue)
        Dim text = LegacyChartDescriptions.BulletItem(item)
        StringAssert.Contains(text, "Actual bar = 12; target marker = 10")
        StringAssert.Contains(text, If(higher, "Higher values are better", "Lower values are better"))
        StringAssert.Contains(text, "not confidence or control limits")
        StringAssert.Contains(LegacyChartDescriptions.BulletBand(item, item.Bands(1)), "10 to 20")
        Assert.AreEqual(before, BitConverter.DoubleToInt64Bits(item.ActualValue))
    End Sub

    <TestMethod>
    Public Sub SankeyFlowDescriptionNamesBothEndpointsAndStoredWeight()
        Dim result = SankeyPlotCore.Compute(New String(){"A & Ω", "A & Ω"}, New String(){"B < C", "B < C"}, New Double(){2, 3})
        Dim link = result.Links.Single(), source = result.Nodes.Single(Function(n) n.Id = link.SourceNodeId)
        Dim target = result.Nodes.Single(Function(n) n.Id = link.TargetNodeId)
        Dim before = BitConverter.DoubleToInt64Bits(link.Value)
        Dim text = LegacyChartDescriptions.SankeyLink(source, target, link)
        StringAssert.Contains(text, "from A & Ω (stage 1) to B < C (stage 2); weight 5")
        StringAssert.Contains(LegacyChartDescriptions.SankeyNode(source), "value 5")
        Assert.AreEqual(before, BitConverter.DoubleToInt64Bits(link.Value))
        Assert.IsFalse(text.Contains("confidence"))
    End Sub

    <DataTestMethod><DataRow(True)><DataRow(False)>
    Public Sub DumbbellEndpointPairTextRetainsRolesAndWarnsForOpenMarkers(closed As Boolean)
        Dim result = DumbbellPlotCore.Compute(New String(){"same Ω", "other"}, New Double(){9, 2}, New Double(){1, 7})
        Dim text = LegacyChartDescriptions.Dumbbell(result, "Observed changes", "Score", "Before", "After", closed, closed)
        StringAssert.Contains(text, "same Ω: Before=9; After=1")
        StringAssert.Contains(text, "other: Before=2; After=7")
        If closed Then
            StringAssert.Contains(text, "hollow marker")
            StringAssert.Contains(text, "filled marker")
        Else
            StringAssert.Contains(text, "no hollow/filled distinction")
        End If
        Assert.AreEqual(9.0, result.Categories(0).FirstValue)
        Assert.AreEqual(1.0, result.Categories(0).SecondValue)
    End Sub

    <DataTestMethod><DataRow("")><DataRow("   ")>
    Public Sub BlankOptionalTitleStillProducesKnownFamilyDescription(title As String)
        Dim result = DumbbellPlotCore.Compute(New String(){"A"}, New Double(){9}, New Double(){1})
        Dim text = LegacyChartDescriptions.Dumbbell(result, title, "", "Before", "After", True, True)
        StringAssert.Contains(text, "Dumbbell plot")
        StringAssert.Contains(text, "A: Before=9; After=1")
    End Sub

    <DataTestMethod><DataRow(0)><DataRow(3)><DataRow(8)><DataRow(14)>
    Public Sub ControlChartRolesWarningsAndSeriesAreTakenFromOnePreparedResult(index As Integer)
        Dim result = SpcEngine.Fit(ControlChartPreparationProfile.Request(index, True))
        Dim projection = SpcUnivariateChartProjectionPolicy.Project(result)
        For Each panel In projection.Panels
            Dim plan As New SpcPanelPresentation(panel, result.Request.SpecificationLimits, 3, True, True, True, True, False)
            Dim before = MultivariateControlChartPreparationFixture.Hash(panel)
            Dim text = LegacyChartDescriptions.ControlChart(result, panel.Panel, plan, "Source sample")
            StringAssert.Contains(text, "control limits, not confidence limits")
            StringAssert.Contains(text, "specification limits")
            StringAssert.Contains(text, "Signal diamonds, when present")
            StringAssert.Contains(text, "R labels, when enabled, give rule numbers")
            For Each warning In result.Warnings.Concat(panel.Panel.Warnings).Where(Function(w) Not String.IsNullOrEmpty(w))
                StringAssert.Contains(text, warning)
            Next
            Assert.AreEqual(before, MultivariateControlChartPreparationFixture.Hash(panel))
        Next
    End Sub
End Class
