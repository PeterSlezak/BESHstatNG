Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.survival
Imports BESHStatNG.Core.StatisticalProcessControl
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PortableSurvivalControlTransportTests
    Private Shared Sub Capture(name As String, json As String)
        Dim destination = Environment.GetEnvironmentVariable("BESH_TYPED_CAPTURE")
        If String.IsNullOrEmpty(destination) Then Return
        Dim folder = Path.Combine(destination, If(GetType(Object).Assembly.GetName().Name = "mscorlib", "net48", "net10"))
        Directory.CreateDirectory(folder)
        File.WriteAllText(Path.Combine(folder, name & ".json"), json, New System.Text.UTF8Encoding(False))
    End Sub
    Private Shared Function Bits(value As Double) As String
        Return BitConverter.DoubleToInt64Bits(value).ToString("X16", CultureInfo.InvariantCulture)
    End Function
    Private Shared Sub SameArray(expected As Array, actual As Array)
        If expected Is Nothing Then : Assert.IsNull(actual) : Return : End If
        Assert.IsNotNull(actual) : Assert.AreEqual(expected.Rank, actual.Rank)
        For i = 0 To expected.Rank - 1
            Assert.AreEqual(expected.GetLength(i), actual.GetLength(i))
        Next
        Dim left = expected.Cast(Of Object)().ToArray(), right = actual.Cast(Of Object)().ToArray()
        For i = 0 To left.Length - 1
            If TypeOf left(i) Is Double Then
                Assert.AreEqual(Bits(CDbl(left(i))), Bits(CDbl(right(i))))
            Else
                Assert.AreEqual(left(i), right(i))
            End If
        Next
    End Sub
    Private Shared Sub SameKm(source As KaplanMeierPlotData, actual As KaplanMeierPlotData)
        Assert.AreEqual(Bits(source.Alpha), Bits(actual.Alpha))
        SameArray(source.GroupLabels, actual.GroupLabels) : SameArray(source.MaximumTimeByGroup, actual.MaximumTimeByGroup)
        SameArray(source.CensoredCountByGroup, actual.CensoredCountByGroup)
        SameArray(source.CensorMarkerProbability, actual.CensorMarkerProbability) : SameArray(source.CensorMarkerTime, actual.CensorMarkerTime)
        SameArray(source.LowerConfidenceLimit, actual.LowerConfidenceLimit) : SameArray(source.UpperConfidenceLimit, actual.UpperConfidenceLimit)
        SameArray(source.SurvivalTime, actual.SurvivalTime) : SameArray(source.SurvivalProbability, actual.SurvivalProbability)
    End Sub
    Private Shared Function Phase(data As KaplanMeierPlotData, group As Integer, role As Integer) As String
        Try
            Dim series As KaplanMeierSeries
            Select Case role
                Case 0 : series = KaplanMeierSeriesGeometry.Survival(data, group)
                Case 1 : series = KaplanMeierSeriesGeometry.Censor(data, group)
                Case Else : series = KaplanMeierSeriesGeometry.Confidence(data, group, role = 2)
            End Select
            Return String.Join("|", {series.Role.ToString(), series.SourceGroupOrdinal.ToString(CultureInfo.InvariantCulture), series.AssignValues.ToString(),
                String.Join(",", series.XValues.Select(AddressOf Bits)), String.Join(",", series.YValues.Select(AddressOf Bits)),
                String.Join(",", series.XSourceSlots), String.Join(",", series.YSourceSlots)})
        Catch ex As Exception When TypeOf ex Is NullReferenceException OrElse TypeOf ex Is IndexOutOfRangeException OrElse TypeOf ex Is ArgumentException
            Return "EXCEPTION:" & ex.GetType().FullName & ":" & If(TryCast(ex, ArgumentException)?.ParamName, "")
        End Try
    End Function

    <DataTestMethod>
    <DataRow(0.05R, False)><DataRow(0.1R, False)><DataRow(0.05R, True)><DataRow(0.1R, True)>
    Public Sub ActualKaplanMeierCalculationFeedsTheSamePerPhaseGeometry(alpha As Double, noCensor As Boolean)
        Dim count = 18, times = Enumerable.Range(1, count).Select(Function(i) CDbl(i)).ToArray()
        Dim status = Enumerable.Range(0, count).Select(Function(i) If(Not noCensor AndAlso i Mod 4 = 0, 0, 1)).ToArray()
        Dim labels = Enumerable.Range(0, count).Select(Function(i) If(i Mod 2 = 0, "B", "A")).ToArray(), errorText = ""
        Dim records = Global.BESHStatNG.Core.survival.Survival.CreatSurvivalData(times, status, labels, Enumerable.Repeat("0", count).ToArray(), errorText)
        Assert.AreEqual("", errorText)
        Dim fit As New Survival_KM_LR(records), source = fit.GetKaplanMeierPlotData(alpha)
        Dim json = PortableOutputCodec.WriteKaplanMeier(source), actual = PortableOutputCodec.ReadKaplanMeier(json)
        SameKm(source, actual) : Assert.AreEqual(json, PortableOutputCodec.WriteKaplanMeier(actual))
        For group = 0 To source.GroupLabels.Length - 1
            For role = 0 To 3
                Assert.AreEqual(Phase(source, group, role), Phase(actual, group, role), "Existing KM phase/source-slot contract")
            Next
            Assert.AreEqual(-1, KaplanMeierSeriesGeometry.Survival(actual, group).XSourceSlots(0), "Synthetic origin is not an observation row.")
            If noCensor Then Assert.AreEqual(-2, KaplanMeierSeriesGeometry.Censor(actual, group).XSourceSlots(0), "Unwritten padding is retained.")
        Next
        actual.GroupLabels(0) = "changed" : Assert.AreEqual("B", source.GroupLabels(0))
        Capture("kaplan-meier-" & alpha.ToString(CultureInfo.InvariantCulture) & "-" & If(noCensor, "events", "mixed"), json)
    End Sub

    <TestMethod>
    Public Sub MutableLegacyPayloadKeepsMissingIndependentShapesAndExactExceptionalValues()
        Dim zeroRows(0 - 1, 2) As Double, zeroColumns(1, 0 - 1) As Double
        Dim source As New KaplanMeierPlotData With {.Alpha = BitConverter.Int64BitsToDouble(&H7FF8000000000031L),
            .GroupLabels = {Nothing, "", "x" & ChrW(0) & ChrW(&HD800)}, .MaximumTimeByGroup = {-0.0R, Double.PositiveInfinity, Double.NaN},
            .CensoredCountByGroup = {-1, 0}, .CensorMarkerProbability = zeroRows, .CensorMarkerTime = zeroColumns,
            .LowerConfidenceLimit = New Double(,) {{Double.NegativeInfinity}}, .UpperConfidenceLimit = Nothing,
            .SurvivalTime = Nothing, .SurvivalProbability = New Double(,) {{1, -0.0R}}}
        Dim json = PortableOutputCodec.WriteKaplanMeier(source), actual = PortableOutputCodec.ReadKaplanMeier(json)
        SameKm(source, actual) : Assert.AreEqual(json, PortableOutputCodec.WriteKaplanMeier(actual))
        For role = 0 To 3
            Assert.AreEqual(Phase(source, 0, role), Phase(actual, 0, role), "Transport preserves the phase's existing exception/availability behavior.")
        Next
        Dim empty As New KaplanMeierPlotData(), emptyJson = PortableOutputCodec.WriteKaplanMeier(empty)
        SameKm(empty, PortableOutputCodec.ReadKaplanMeier(emptyJson))
        Capture("kaplan-meier-independent-partial", json) : Capture("kaplan-meier-missing-arrays", emptyJson)
    End Sub

    <DataTestMethod>
    <DataRow(0, 2)><DataRow(1, 1)>
    Public Sub NonzeroClrMatrixBoundsRejectBeforeIndexingOrLosingEmptyShape(rows As Integer, columns As Integer)
        Dim unusual = DirectCast(Array.CreateInstance(GetType(Double), New Integer() {rows, columns}, New Integer() {1, -3}), Double(,))
        Dim source As New KaplanMeierPlotData With {.SurvivalProbability = unusual}
        Assert.ThrowsException(Of ArgumentException)(Sub() PortableOutputCodec.WriteKaplanMeier(source))
        Assert.AreEqual(1, source.SurvivalProbability.GetLowerBound(0))
        Assert.AreEqual(-3, source.SurvivalProbability.GetLowerBound(1))
    End Sub

    Private Shared Function FittedSpc() As SpcFitResult
        Dim values = Enumerable.Range(0, 24).Select(Function(i) 50.0R + (i Mod 5 - 2) * 0.3R).ToArray()
        values(values.Length - 1) = 70
        Dim options As New SpcAnalysisOptions With {.Exclusions = {New SpcExclusionDefinition(5)},
            .Rules = New SpcRuleOptions With {.Preset = SpcRulePreset.Nelson}}
        Dim input = SpcInputData.FromIndividualSequence(values, Enumerable.Range(1, values.Length).Select(Function(i) "P" & i).ToArray(),
            Enumerable.Range(1, values.Length).Select(Function(i) CDbl(i)).ToArray())
        Return SpcEngine.Fit(New SpcFitRequest(SpcChartType.IndividualsMovingRange, input, options,
            specificationLimits:=New SpcSpecificationLimits(45, 50, 55)))
    End Function

    <DataTestMethod>
    <DataRow(0)><DataRow(1)><DataRow(2)><DataRow(3)>
    Public Sub ActualFittedSpcProjectionPreservesSeriesRolesGapsAndSpecificationOwnership(zoneMode As Integer)
        Dim fit = FittedSpc(), projection = SpcUnivariateChartProjectionPolicy.Project(fit, True), panelIndex As Integer = 0
        For Each panel In projection.Panels
            Dim source As New SpcPanelPresentation(panel, fit.Request.SpecificationLimits, zoneMode, True, True, True, True, False)
            Dim json = PortableOutputCodec.WriteSpcPanel(source), actual = PortableOutputCodec.ReadSpcPanel(json)
            Assert.AreEqual(json, PortableOutputCodec.WriteSpcPanel(actual))
            Assert.AreEqual(source.IncludesBands, actual.IncludesBands) : Assert.AreEqual(source.Series.Count, actual.Series.Count)
            For i = 0 To source.Series.Count - 1
                Dim expected = source.Series(i), restored = actual.Series(i)
                Assert.AreEqual(expected.Role, restored.Role) : Assert.AreEqual(expected.Name, restored.Name)
                Assert.AreEqual(expected.LastValueOrdinal, restored.LastValueOrdinal)
                Assert.AreEqual(expected.ShowLimitLabel, restored.ShowLimitLabel) : Assert.AreEqual(expected.HideLegend, restored.HideLegend)
                Dim left = expected.Values, right = restored.Values
                Assert.AreEqual(left.Length, right.Length)
                For j = 0 To left.Length - 1
                    Assert.AreEqual(left(j).HasValue, right(j).HasValue)
                    If left(j).HasValue Then Assert.AreEqual(Bits(left(j).Value), Bits(right(j).Value))
                Next
                If right.Length > 0 Then right(0) = 999
                Assert.AreNotEqual(999.0R, restored.Values(0).GetValueOrDefault(), "Restored series remains detached and immutable.")
            Next
            Dim ownsSpecifications = panel.Panel.PanelType = SpcPanelType.IndividualValue
            Assert.AreEqual(ownsSpecifications, actual.Series.Any(Function(item) item.Role = SpcSeriesRole.Specification))
            Assert.AreEqual(ownsSpecifications, actual.Series.Any(Function(item) item.Role = SpcSeriesRole.Target))
            If panel.Panel.PanelType = SpcPanelType.MovingRange Then Assert.IsFalse(actual.Series(0).Values(0).HasValue, "Moving-range leading gap stays unavailable.")
            Capture("spc-panel-" & zoneMode.ToString(CultureInfo.InvariantCulture) & "-" & panelIndex.ToString(CultureInfo.InvariantCulture), json)
            panelIndex += 1
        Next
        Assert.AreEqual(2, panelIndex)
    End Sub

    <TestMethod>
    Public Sub MalformedMatrixShapesAndSpcRolesOrDerivedLabelsAreRejectedBeforeAllocation()
        Dim km = PortableOutputCodec.WriteKaplanMeier(New KaplanMeierPlotData With {.SurvivalProbability = New Double(,) {{0.5R}}})
        Dim badMatrices = {km.Replace("""rows"":1", """rows"":2147483647"), km.Replace("""columns"":1", """columns"":2"), km & "{}"}
        For Each invalid In badMatrices
            Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadKaplanMeier(invalid))
        Next
        Dim fit = FittedSpc(), panel = SpcUnivariateChartProjectionPolicy.Project(fit, True).Panels(0)
        Dim spc = PortableOutputCodec.WriteSpcPanel(New SpcPanelPresentation(panel, fit.Request.SpecificationLimits, 3, True, True, True, True, False))
        Dim badSeries = {spc.Replace("""role"":""statistic""", """role"":""unknown"""),
            spc.Replace("""lastValueOrdinal"":23", """lastValueOrdinal"":-1"), spc.Replace("""version"":1", """version"":2"), spc & "{}"}
        For Each invalid In badSeries
            Assert.AreNotEqual(spc, invalid)
            Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadSpcPanel(invalid))
        Next
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.ReadKaplanMeier(Nothing))
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.ReadSpcPanel(Nothing))
    End Sub
End Class
