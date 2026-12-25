Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Core.survival
Imports Microsoft.VisualStudio.TestTools.UnitTesting

' Executable transcription of the merged shipping calculation order. NOT_GOLDEN.
' This fixture deliberately does not reference the new Common survival services.
Public NotInheritable Class SurvivalWorkflowFixture
    Public Shared Function Cases() As IEnumerable(Of Object())
        Dim keys As New List(Of String)
        For Each weight In {"Logrank", "Tarone-Ware", "Gehan-Breslow", "Peto", "modified Peto"}
            For Each stratified In {False, True}
                keys.Add("KM|" & weight & "|" & If(stratified, "strata", "groups"))
            Next
        Next
        keys.AddRange({"KM|Logrank|single", "KM|Logrank|censored", "KM|Logrank|events", "KM|Logrank|mixed",
            "KM|Logrank|three", "KM|Logrank|optional-off", "KM|Logrank|alpha10", "KM|Logrank|zero"})
        For Each tie In {"Breslow", "Efron", "Exact"}
            For Each scenario In {"plain", "strata", "robust", "starts", "limit"}
                keys.Add("Cox|" & tie & "|" & scenario)
            Next
        Next
        keys.AddRange({"Cox|Breslow|noevents", "Cox|Breslow|emptystratum", "Cox|Breslow|singular", "Cox|Breslow|separated"})
        Return keys.Select(Function(k) New Object() {k})
    End Function
    Public Shared Function Records(key As String) As List(Of SurvivalRecord)
        Dim parts = key.Split("|"c), scenario = parts(2), cox = parts(0) = "Cox"
        Dim times As New List(Of Double), status As New List(Of Integer), groups As New List(Of String), strata As New List(Of String)
        For i = 0 To 23
            times.Add(CDbl(1 + (i * 7 Mod 11)))
            If scenario = "zero" AndAlso i < 3 Then times(i) = 0
            status.Add(If(i Mod 4 = 0, 0, 1))
            If scenario = "censored" OrElse scenario = "noevents" Then status(i) = 0
            If scenario = "events" Then status(i) = 1
            groups.Add(If(scenario = "single" OrElse scenario = "censored" OrElse scenario = "events" OrElse cox, "0", If(i Mod 3 = 0, "b", "A")))
            If scenario = "three" Then groups(i) = New String() {"Z", "a", "A"}(i Mod 3)
            If scenario = "mixed" AndAlso groups(i) = "b" Then status(i) = 0
            strata.Add(If(scenario = "strata" OrElse scenario = "emptystratum", If(i Mod 2 = 0, "S z", "S a"), "0"))
            If scenario = "emptystratum" AndAlso strata(i) = "S z" Then status(i) = 0
        Next
        Dim err = String.Empty
        Dim recs = Global.BESHStatNG.Core.survival.CreatSurvivalData(times.ToArray(), status.ToArray(), groups.ToArray(), strata.ToArray(), err)
        Assert.AreEqual("", err)
        For i = 0 To recs.Count - 1
            Dim r = recs(i)
            r.Index = 101 + i * 3
            If cox Then
                r.Stratum = strata(i) ' Cox uses literal strata, unlike CreatSurvivalData.
                r.Covariates = {CDbl((i * 5 Mod 13) - 6) / 5, CDbl(i Mod 3)}
                If scenario = "singular" Then r.Covariates(1) = r.Covariates(0)
                If scenario = "separated" Then r.Covariates(0) = CDbl(r.Censorship)
            End If
            recs(i) = r
        Next
        Return recs
    End Function
    Public Shared Function Km(key As String, records As List(Of SurvivalRecord)) As Survival_KM_LR
        Dim p = key.Split("|"c), fit As New Survival_KM_LR(records), alpha = If(p(2) = "alpha10", 0.1, 0.05)
        Dim ng = records.Select(Function(r) r.strGroup).Distinct().Count()
        If ng > 1 Then fit.WeightedLogRankTest(p(1), alpha)
        fit.BrookmeyerCrowleyMedianSurvivalCI(alpha)
        If p(2) <> "optional-off" Then fit.SurvivalCurveTabularOutput(alpha)
        If p(2) <> "optional-off" AndAlso ng > 1 Then fit.EqualityOfMedianTest()
        If p(2) <> "optional-off" AndAlso ng = 2 Then fit.CompareCurveFixTimePoint()
        Return fit
    End Function
    Public Shared Function Cox(key As String, records As List(Of SurvivalRecord)) As CoxPH
        Dim p = key.Split("|"c), fit As New CoxPH(records, {"x1", "x2"}, If(p(2) = "limit", 1, 50), 0.000001)
        fit.bRobustVariance = p(2) = "robust"
        fit.bReturnCov = True : fit.bComputeAllResiduals = True : fit.bComputePHScoreTest = True
        fit.bIterationDetails = True : fit.bTrace = False
        If p(2) = "starts" Then fit.startParams = {0.1, -0.1}
        Return fit
    End Function
    Public Shared Function Snapshot(key As String, Optional kmModel As Survival_KM_LR = Nothing, Optional coxModel As CoxPH = Nothing,
                                    Optional projectedTables As List(Of ResultTable) = Nothing) As String()
        Dim lines As New List(Of String) From {"04A13-Core-NOT_GOLDEN", key}, records = SurvivalWorkflowFixture.Records(key), p = key.Split("|"c)
        Try
            If p(0) = "KM" Then
                Dim model = If(kmModel, Km(key, records))
                lines.AddRange(Tables(If(projectedTables, model.wrapResults()), records.Select(Function(r) r.Index).ToArray()))
                Dim plot = model.GetKaplanMeierPlotData(If(p(2) = "alpha10", 0.1, 0.05))
                AddPlot(lines, plot)
            Else
                Dim model = If(coxModel, Cox(key, records))
                If coxModel Is Nothing Then model.Fit(DirectCast([Enum].Parse(GetType(TieMethod), p(1)), TieMethod))
                lines.AddRange(Tables(If(projectedTables, model.wrapResults(If(p(2) = "strata" OrElse p(2) = "emptystratum", "stratum", Nothing), 0.05)), records.Select(Function(r) r.Index).ToArray()))
                For Each pair In model.ComputeBaseline(False)
                    lines.Add("STRATUM|" & CStr(pair.Key)) : AddArray(lines, pair.Value)
                    lines.Add("STEP") : AddArray(lines, model.BaseSurvivalForPloting(pair.Value))
                Next
                For Each residual In model.wrapResiduals()
                    lines.AddRange(RegressionWorkflowFixture.Canonical(New RegressionWorkflowFixture With {.Tables = New List(Of ResultTable), .Ids = {}, .Residual = residual}))
                Next
            End If
        Catch ex As OperationCanceledException
            Throw
        Catch ex As Exception
            lines.Add("CORE_FAILURE|" & ex.GetType().FullName)
        End Try
        Return lines.ToArray()
    End Function
    Public Shared Function Tables(values As List(Of ResultTable), ids() As Integer) As String()
        Return RegressionWorkflowFixture.Canonical(New RegressionWorkflowFixture With {.Tables = values, .Ids = ids})
    End Function
    Public Shared Sub AddArray(lines As List(Of String), values As Array)
        If values Is Nothing Then lines.Add("NULL") : Return
        lines.Add("ARRAY|" & String.Join(",", Enumerable.Range(0, values.Rank).Select(Function(i) values.GetLength(i))))
        For Each v As Object In values
            If TypeOf v Is Double Then
                lines.Add("D:" & CDbl(v).ToString("R", CultureInfo.InvariantCulture))
            Else
                lines.Add(v.GetType().Name & ":" & Convert.ToBase64String(Encoding.UTF8.GetBytes(Convert.ToString(v, CultureInfo.InvariantCulture))))
            End If
        Next
    End Sub
    Public Shared Sub AddPlot(lines As List(Of String), p As KaplanMeierPlotData)
        AddArray(lines, p.GroupLabels) : AddArray(lines, p.MaximumTimeByGroup) : AddArray(lines, p.CensoredCountByGroup)
        AddArray(lines, p.SurvivalTime) : AddArray(lines, p.SurvivalProbability)
        AddArray(lines, p.LowerConfidenceLimit) : AddArray(lines, p.UpperConfidenceLimit)
        AddArray(lines, p.CensorMarkerTime) : AddArray(lines, p.CensorMarkerProbability)
    End Sub
    ' Preserve immutable observational bytes while asserting only independently proved
    ' termination/guard successors. Every other original typed clause and budget remains.
    Public Shared Sub AssertHistoricalCapture(expected() As String, actual() As String, key As String)
        If key = "Cox|Breslow|emptystratum" Then
            ' IF2 v1. The original observation ended before report construction. The
            ' successor evaluates all fitted tables, pooled-time PH scores and keyed
            ' residual projections from the informative stratum and the full cohort.
            CollectionAssert.AreEqual(New String() {"04A13-Core-NOT_GOLDEN", key,
                "CORE_FAILURE|System.ArgumentOutOfRangeException"}, expected)
            Dim path = IO.Path.Combine(RegressionWorkflowFixture.Root(), "BESHStat.Excel.Common.Tests", "TestData", "CoxPh", "cox-breslow-empty-stratum-v1.txt")
            Dim reference = File.ReadAllLines(path)
            LinearBinomialRegressionFixture.AssertCapture(reference, actual, key & " estimable stratum v1")
            Return
        End If
        If key = "KM|Logrank|events" Then
            AssertAllEventKmSuccessorV1(expected, actual, key)
            Return
        End If
        If key = "KM|Logrank|single" OrElse key = "KM|Logrank|mixed" Then
            AssertPostEventCensorSuccessor(expected, actual, key)
            Return
        End If
        If key.StartsWith("Cox|", StringComparison.Ordinal) Then
            CheckPhSuccessor(expected, actual, key)
            If key.StartsWith("Cox|Efron|", StringComparison.Ordinal) Then
                expected = EfronResidualSuccessorV1(expected, actual, key)
            End If
        End If
        If key <> "Cox|Breslow|limit" AndAlso key <> "Cox|Efron|limit" AndAlso key <> "Cox|Exact|limit" AndAlso key <> "Cox|Breslow|noevents" Then
            LinearBinomialRegressionFixture.AssertCapture(expected, actual, key)
            Return
        End If

        Assert.AreEqual(expected.Length, actual.Length, key & " retained capture topology")
        Dim successor = DirectCast(expected.Clone(), String())
        If key = "Cox|Breslow|noevents" Then
            Assert.AreEqual(3, expected.Length, "The original zero-event observation has no fitted tables.")
            Assert.AreEqual("04A13-Core-NOT_GOLDEN", expected(0))
            Assert.AreEqual(key, expected(1))
            Assert.AreEqual("CORE_FAILURE|System.ApplicationException", expected(2), "Authenticate the actual original exception, not an assumed NRE.")
            Assert.AreEqual("CORE_FAILURE|System.ArgumentException", actual(2), "The explicit zero-event guard refuses an unidentified coefficient fit.")
            successor(2) = "CORE_FAILURE|System.ArgumentException"
        Else
            Dim oldTables = ReadHistoricalTables(expected), currentTables = ReadHistoricalTables(actual)
            Dim oldInfo = RequireSingleHistoricalTable(oldTables, Function(t) t.RowCount = 10 AndAlso t.ColumnCount = 3 AndAlso
                t.Cell(0, 1) = EncodedHistoricalText("Model Info") AndAlso t.Cell(0, 2) = EncodedHistoricalText("p-value"), "original model information")
            Dim currentInfo = RequireSingleHistoricalTable(currentTables, Function(t) t.RowCount = 10 AndAlso t.ColumnCount = 3 AndAlso
                t.Cell(0, 1) = EncodedHistoricalText("Model Info") AndAlso t.Cell(0, 2) = EncodedHistoricalText("p-value"), "current model information")
            Assert.AreEqual(oldInfo.Metadata, currentInfo.Metadata)
            Dim countRows = Enumerable.Range(1, oldInfo.RowCount - 1).Where(Function(r) oldInfo.Cell(r, 0) = EncodedHistoricalText("Number of iterations")).ToArray()
            Assert.AreEqual(1, countRows.Length)
            Dim countRow = countRows(0)
            Assert.AreEqual(oldInfo.Cell(countRow, 0), currentInfo.Cell(countRow, 0))
            Assert.AreEqual("Int32:Mg==", oldInfo.Cell(countRow, 1), "Original For-loop counter observed two after one accepted step.")
            Assert.AreEqual("Int32:MQ==", currentInfo.Cell(countRow, 1), "MaximumIterations=1 admits exactly one recorded coefficient update.")
            successor(oldInfo.FirstCell + countRow * oldInfo.ColumnCount + 1) = "Int32:MQ=="

            Dim labels = New String() {"x1", "x2", "LogLikelihood", "LogLikelihood Change"}
            Dim isIteration As Func(Of HistoricalCaptureTable, Boolean) = Function(t) t.RowCount = 5 AndAlso t.ColumnCount = 2 AndAlso
                Enumerable.Range(0, labels.Length).All(Function(r) t.Cell(r + 1, 0) = EncodedHistoricalText(labels(r)))
            Dim oldIteration = RequireSingleHistoricalTable(oldTables, isIteration, "original accepted-step trace")
            Dim currentIteration = RequireSingleHistoricalTable(currentTables, isIteration, "current accepted-step trace")
            Assert.AreEqual(oldIteration.Metadata, currentIteration.Metadata, "No iteration body column or geometry is replaced.")
            Assert.AreEqual("TABLE 5 2 0 1 1 0  ", oldIteration.Metadata)
            Assert.AreEqual(EncodedHistoricalText("Iteration 1"), oldIteration.Cell(0, 0))
            Assert.AreEqual(EncodedHistoricalText("Iteration 2"), oldIteration.Cell(0, 1))
            Assert.AreEqual("NULL", currentIteration.Cell(0, 0), "The left row-label header is empty.")
            Assert.AreEqual(EncodedHistoricalText("Iteration 1"), currentIteration.Cell(0, 1), "The only actual coefficient column is the first accepted step.")
            successor(oldIteration.FirstCell) = "NULL"
            successor(oldIteration.FirstCell + 1) = EncodedHistoricalText("Iteration 1")
            If key = "Cox|Efron|limit" Then
                Assert.AreEqual(EncodedHistoricalText("Converged?"), currentInfo.Cell(countRow + 1, 0))
                Assert.AreEqual("Boolean:RmFsc2U=", currentInfo.Cell(countRow + 1, 1))
                Assert.AreEqual(0.3128913116754425R, PhNumber(currentIteration.Cell(1, 1)), 1.0E-12R)
                Assert.AreEqual(0.0052967129146058R, PhNumber(currentIteration.Cell(2, 1)), 1.0E-12R)
            End If
        End If
        LinearBinomialRegressionFixture.AssertCapture(successor, actual, key)
    End Sub

    ' The reviewed all-event fit retains the old report and completes its formerly missing plot.
    ' With no censoring the KM Kaplan–Meier product telescopes at each ordered death.
    Private Shared Sub AssertAllEventKmSuccessorV1(expected() As String, actual() As String, key As String)
        Assert.AreEqual("CORE_FAILURE|System.InvalidOperationException", expected.Last())
        Dim eventTimes = Enumerable.Range(0, 24).Select(Function(i) CDbl(1 + i * 7 Mod 11)).OrderBy(Function(t) t).ToArray()
        Dim records = SurvivalWorkflowFixture.Records(key)
        Assert.IsTrue(records.All(Function(record) record.Censorship = 1 AndAlso record.strGroup = "0"))
        Dim times(47), survival(47, 0), lower(47, 0), upper(47, 0) As Double
        Const z As Double = 1.959963984540054R
        For slot As Integer = 0 To 47
            times(slot) = eventTimes(slot \ 2)
            Dim deaths As Integer = (slot + 1) \ 2
            Dim remaining As Integer = eventTimes.Length - deaths
            Dim probability As Double = remaining / CDbl(eventTimes.Length)
            survival(slot, 0) = probability
            If deaths = 0 OrElse remaining = 0 Then
                lower(slot, 0) = probability
                upper(slot, 0) = probability
            Else
                Dim greenwood As Double = Math.Sqrt(deaths / (CDbl(eventTimes.Length) * remaining))
                Dim width As Double = z * greenwood / -Math.Log(probability)
                lower(slot, 0) = probability ^ Math.Exp(width)
                upper(slot, 0) = probability ^ Math.Exp(-width)
            End If
        Next
        Dim successor As New List(Of String)(expected.Take(expected.Length - 1))
        AddArray(successor, New String() {"0"})
        AddArray(successor, New Double() {11.0R})
        AddArray(successor, New Integer() {0})
        AddArray(successor, times)
        AddArray(successor, survival)
        AddArray(successor, lower)
        AddArray(successor, upper)
        ' A rectangular transport placeholder is present. The zero censor count means no plotted markers.
        AddArray(successor, New Double(,) {{0.0R}})
        AddArray(successor, New Double(,) {{0.0R}})
        Dim tables = ReadHistoricalTables(actual)
        Assert.AreEqual(2, tables.Count, "A single cohort has no between-group log-rank report.")
        Dim median = tables(0)
        Assert.AreEqual(EncodedHistoricalText("Median Survival Time"), median.Cell(0, 0))
        Assert.AreEqual(6.0R, PhNumber(median.Cell(2, 1)))
        Dim curve = tables(1), atRisk As Integer = eventTimes.Length
        For Each stepGroup In eventTimes.GroupBy(Function(t) t)
            Dim reportRow As Integer = CInt(stepGroup.Key) + 1
            Assert.AreEqual(stepGroup.Key, PhNumber(curve.Cell(reportRow, 0)))
            Assert.AreEqual("Int32:" & Convert.ToBase64String(Encoding.UTF8.GetBytes(atRisk.ToString(CultureInfo.InvariantCulture))), curve.Cell(reportRow, 2))
            atRisk -= stepGroup.Count()
            Assert.AreEqual(atRisk / CDbl(eventTimes.Length), PhNumber(curve.Cell(reportRow, 3)), 1.0E-12R)
        Next
        LinearBinomialRegressionFixture.AssertCapture(successor.ToArray(), actual, key & " all-event plot v1")
    End Sub

    ' The reference is calculated from independent fractional risk sets. Preserve each unmodified
    ' report, baseline and residual clause under the original comparator and original tolerance.
    Private Shared Function EfronResidualSuccessorV1(expected() As String, actual() As String, key As String) As String()
        Assert.AreEqual(expected.Length, actual.Length, key)
        Dim scenario = key.Split("|"c)(2)
        Dim file = Path.Combine(RegressionWorkflowFixture.Root(), "BESHStat.Excel.Common.Tests", "TestData", "CoxPh", "cox-efron-successor-v1.csv")
        Dim reference = IO.File.ReadAllLines(file).Skip(1).Select(Function(line) line.Split(","c)).
            Where(Function(fields) fields(0) = scenario).
            ToDictionary(Function(fields) fields(1) & "|" & fields(2) & "|" & fields(3), Function(fields) fields(4), StringComparer.Ordinal)
        Dim successor = DirectCast(expected.Clone(), String())
        Dim roles = {"Score Residuals", "Martingale Residuals", "Deviance Residuals", "Likelihood Displacement",
                     "Schoenfeld Residuals", "Scaled Schoenfeld Residuals", "Scaled Score Residuals (delta-betas)",
                     "Standardized (delta-betas) Residuals"}
        Dim rowIds = Records(key).Select(Function(record) record.Index).ToArray()
        For Each role In roles
            Dim title = Enumerable.Range(0, expected.Length).Single(Function(i) expected(i) = EncodedHistoricalText(role))
            Dim keyed As Boolean = role = "Score Residuals"
            Dim width As Integer = If(keyed, 3, If(role = "Martingale Residuals" OrElse role = "Deviance Residuals" OrElse role = "Likelihood Displacement", 1, 2))
            Dim first = title - If(width = 1, 1, 0)
            Assert.AreEqual("RESIDUAL", expected(first - 2))
            Assert.AreEqual((rowIds.Length + 2).ToString(CultureInfo.InvariantCulture) & " " & width.ToString(CultureInfo.InvariantCulture), expected(first - 1))
            Assert.AreEqual(expected(first - 1), actual(first - 1))
            For row As Integer = 0 To rowIds.Length - 1
                Dim cell = first + (row + 2) * width
                Dim rowKey = rowIds(row).ToString(CultureInfo.InvariantCulture)
                If keyed Then
                    Assert.AreEqual("Int32:" & Convert.ToBase64String(Encoding.UTF8.GetBytes(rowKey)), actual(cell))
                End If
                For column As Integer = 0 To width - 1 - If(keyed, 1, 0)
                    Dim value = reference(role & "|" & rowKey & "|" & column.ToString(CultureInfo.InvariantCulture))
                    Dim position = cell + column + If(keyed, 1, 0)
                    Dim token = If(value.Length = 0, EncodedHistoricalText(""), "D:" & value)
                    LinearBinomialRegressionFixture.AssertCapture({token}, {actual(position)}, key & " " & role & " source row " & rowKey)
                    If role <> "Martingale Residuals" AndAlso role <> "Deviance Residuals" Then successor(position) = token
                Next
            Next
        Next
        If scenario = "robust" Then
            Dim tables = ReadHistoricalTables(expected)
            Dim coefficients = RequireSingleHistoricalTable(tables, Function(t) t.ColumnCount = 8 AndAlso t.Cell(0, 0) = EncodedHistoricalText("Variable"), "Cox coefficient table")
            Dim covariance = RequireSingleHistoricalTable(tables, Function(t) t.ColumnCount = 3 AndAlso t.Cell(0, 1) = EncodedHistoricalText("Covariance matrix of parameters"), "Cox covariance table")
            For row As Integer = 0 To 1
                For Each column As Integer In {2, 3, 4, 6, 7}
                    successor(coefficients.FirstCell + (row + 1) * coefficients.ColumnCount + column) = "D:" &
                        reference("Robust coefficients|" & row.ToString(CultureInfo.InvariantCulture) & "|" & column.ToString(CultureInfo.InvariantCulture))
                Next
                For column As Integer = 0 To 1
                    successor(covariance.FirstCell + (row + 2) * covariance.ColumnCount + column + 1) = "D:" &
                        reference("Robust covariance|" & row.ToString(CultureInfo.InvariantCulture) & "|" & column.ToString(CultureInfo.InvariantCulture))
                Next
            Next
        End If
        Return successor
    End Function

    ' The captured residuals, fit and report cells still use the original comparator.
    ' Only the authenticated PH table bounds are replaced by the independent successor.
    Private Shared Sub CheckPhSuccessor(ByRef original() As String, ByRef current() As String, key As String)
        Dim title = EncodedHistoricalText("Score Test of Proportionality Assumption")
        Dim prior = ReadHistoricalTables(original).Where(Function(t) t.ColumnCount >= 2 AndAlso t.Cell(0, 1) = title).ToArray()
        Dim successor = ReadHistoricalTables(current).Where(Function(t) t.ColumnCount >= 2 AndAlso t.Cell(0, 1) = title).ToArray()
        If prior.Length = 0 Then
            Assert.AreEqual(0, successor.Length, key & " PH table topology for an original fit failure")
            Return
        End If
        Assert.AreEqual(1, prior.Length)
        Assert.AreEqual(1, successor.Length)
        Dim oldPh = prior(0), newPh = successor(0)
        Assert.AreEqual("TABLE 6 7 0 3 1 0 2,4,6 ", oldPh.Metadata)
        Assert.AreEqual("TABLE 7 12 0 3 1 1 2,4,6,8 ", newPh.Metadata)
        Assert.AreEqual(EncodedHistoricalText("Global Test"), oldPh.Cell(5, 0))
        Assert.AreEqual(EncodedHistoricalText("GLOBAL"), newPh.Cell(5, 0))
        Assert.AreEqual(EncodedHistoricalText("KM"), newPh.Cell(1, 7))
        Assert.AreEqual(EncodedHistoricalText("df"), newPh.Cell(2, 9))
        Assert.AreEqual(EncodedHistoricalText("Scope"), newPh.Cell(2, 10))
        Assert.AreEqual(EncodedHistoricalText("Unavailable"), newPh.Cell(2, 11))

        Dim file = Path.Combine(RegressionWorkflowFixture.Root(), "BESHStat.Excel.Common.Tests", "TestData", "CoxPh",
                                "historical-ph-score-information-v1.csv")
        Dim expected = IO.File.ReadAllLines(file).Skip(1).Select(Function(line) line.Split(","c)).
            Where(Function(fields) fields(0) = key).ToArray()
        If key.EndsWith("|limit", StringComparison.Ordinal) Then
            Assert.AreEqual(0, expected.Length)
            For row = 3 To 5
                For column = 1 To 9
                    Assert.AreEqual("NULL", newPh.Cell(row, column))
                Next
                Assert.AreEqual(EncodedHistoricalText("identity, log, rank, km"), newPh.Cell(row, 11))
            Next
            StringAssert.Contains(DecodePhText(newPh.Cell(6, 0)), "A converged coefficient fit is required.")
        Else
            Assert.AreEqual(12, expected.Length, key)
            Dim transforms = {"identity", "log", "rank", "km"}
            Dim labels = {"x1", "x2", "GLOBAL"}
            For i = 0 To labels.Length - 1
                Dim row = 3 + i
                Assert.AreEqual(EncodedHistoricalText(labels(i)), newPh.Cell(row, 0))
                Assert.AreEqual(EncodedHistoricalText(If(i = 2, "Global", "Coefficient")), newPh.Cell(row, 10))
                Assert.AreEqual("NULL", newPh.Cell(row, 11))
                For j = 0 To transforms.Length - 1
                    Dim transform = transforms(j), label = labels(i)
                    Dim fields = expected.Single(Function(ref) ref(1) = transform AndAlso ref(2) = label)
                    Dim expectedChi = Double.Parse(fields(3), CultureInfo.InvariantCulture)
                    Dim expectedP = Double.Parse(fields(5), CultureInfo.InvariantCulture)
                    Dim degrees = Integer.Parse(fields(4), CultureInfo.InvariantCulture)
                    Assert.AreEqual("Int32:" & Convert.ToBase64String(Encoding.UTF8.GetBytes(fields(4))), newPh.Cell(row, 9))
                    Assert.IsTrue(degrees = If(i = 2, 2, 1))
                    Assert.AreEqual(expectedChi, PhNumber(newPh.Cell(row, 1 + 2 * j)),
                                    2.0E-10R * (1 + Math.Abs(expectedChi)), key & " " & label & " " & transform)
                    Assert.AreEqual(Math.Log(expectedP), Math.Log(PhNumber(newPh.Cell(row, 2 + 2 * j))),
                                    2.0E-10R * (1 + Math.Abs(Math.Log(expectedP))), key & " " & label & " " & transform)
                Next
            Next
        End If
        original = RemovePhTable(original, oldPh)
        current = RemovePhTable(current, newPh)
    End Sub

    Private Shared Function RemovePhTable(lines As String(), table As HistoricalCaptureTable) As String()
        Return lines.Take(table.FirstCell - 2).
            Concat(lines.Skip(table.FirstCell + table.RowCount * table.ColumnCount)).ToArray()
    End Function

    Private Shared Function DecodePhText(cell As String) As String
        Assert.IsTrue(cell.StartsWith("String:", StringComparison.Ordinal))
        Return Encoding.UTF8.GetString(Convert.FromBase64String(cell.Substring("String:".Length)))
    End Function

    Private Shared Function PhNumber(cell As String) As Double
        Assert.IsTrue(cell.StartsWith("D:", StringComparison.Ordinal))
        Return Double.Parse(cell.Substring(2), CultureInfo.InvariantCulture)
    End Function

    Private Shared Sub AssertPostEventCensorSuccessor(expected() As String, actual() As String, key As String)
        Assert.AreEqual(expected.Length, actual.Length, "Retain complete original report/plot topology.")
        Dim oldArrays = Enumerable.Range(0, expected.Length).Where(Function(i) expected(i).StartsWith("ARRAY|", StringComparison.Ordinal)).ToArray()
        Dim newArrays = Enumerable.Range(0, actual.Length).Where(Function(i) actual(i).StartsWith("ARRAY|", StringComparison.Ordinal)).ToArray()
        Assert.AreEqual(9, oldArrays.Length, "Labels, maxima, counts, time, S, lower/upper CI, censor time/probability.")
        CollectionAssert.AreEqual(oldArrays, newArrays)
        Dim start = oldArrays(8) + 1, successor = DirectCast(expected.Clone(), String())
        Dim slots As Integer(), oldValues As Double(), reference As Double()
        If key = "KM|Logrank|single" Then
            Assert.AreEqual("ARRAY|6,1", expected(oldArrays(8)))
            slots = {0, 1, 2, 3, 4, 5}
            oldValues = {1, 0.9166666666666667, 0.873015873015873, 0.5351614329942505, 0.48651039363113674, 0.37839697282421747}
            'Independent exact risk-set products at censor times 1,2,3,7,8,9.
            reference = {11.0 / 12.0, 55.0 / 63.0, 110.0 / 133.0, 1100.0 / 2261.0, 1100.0 / 2907.0, 2750.0 / 8721.0}
        Else
            Assert.AreEqual("ARRAY|8,2", expected(oldArrays(8)))
            slots = {1, 3} : oldValues = {0.875, 0.8125}
            'Group A only, censor times 2 and3; the all-censored b column is unchanged.
            reference = {13.0 / 16.0, 143.0 / 192.0}
        End If
        For i = 0 To slots.Length - 1
            Dim line = start + slots(i)
            Assert.IsTrue(expected(line).StartsWith("D:", StringComparison.Ordinal))
            Assert.IsTrue(actual(line).StartsWith("D:", StringComparison.Ordinal))
            Assert.AreEqual(oldValues(i), Double.Parse(expected(line).Substring(2), CultureInfo.InvariantCulture), 0.000000000000001, "Authenticate the named old pre-event censor observation.")
            Assert.AreEqual(reference(i), Double.Parse(actual(line).Substring(2), CultureInfo.InvariantCulture), 0.000000000001, "Independent post-event censor risk-set value; inherited85 budget.")
            successor(line) = "D:" & reference(i).ToString("R", CultureInfo.InvariantCulture)
        Next
        LinearBinomialRegressionFixture.AssertCapture(successor, actual, key)
    End Sub

    Private NotInheritable Class HistoricalCaptureTable
        Public Metadata As String
        Public FirstCell As Integer
        Public RowCount As Integer
        Public ColumnCount As Integer
        Public Values As String()
        Public Function Cell(row As Integer, column As Integer) As String
            Return Values(row * ColumnCount + column)
        End Function
    End Class

    Private Shared Function ReadHistoricalTables(lines() As String) As List(Of HistoricalCaptureTable)
        Dim result As New List(Of HistoricalCaptureTable)
        Dim index As Integer = 0
        While index < lines.Length
            If Not lines(index).StartsWith("TABLE ", StringComparison.Ordinal) Then
                index += 1
                Continue While
            End If
            Dim metadata = lines(index).Split(" "c), dimensions = lines(index + 1).Split(" "c)
            Dim rows = Integer.Parse(metadata(1), CultureInfo.InvariantCulture), columns = Integer.Parse(metadata(2), CultureInfo.InvariantCulture)
            Assert.AreEqual(rows, Integer.Parse(dimensions(0), CultureInfo.InvariantCulture))
            Assert.AreEqual(columns, Integer.Parse(dimensions(1), CultureInfo.InvariantCulture))
            Assert.IsTrue(rows > 0 AndAlso columns > 0 AndAlso index + 2 + rows * columns <= lines.Length)
            result.Add(New HistoricalCaptureTable With {.Metadata = lines(index), .FirstCell = index + 2, .RowCount = rows,
                .ColumnCount = columns, .Values = lines.Skip(index + 2).Take(rows * columns).ToArray()})
            index += 2 + rows * columns
        End While
        Return result
    End Function

    Private Shared Function RequireSingleHistoricalTable(tables As List(Of HistoricalCaptureTable), matches As Func(Of HistoricalCaptureTable, Boolean), context As String) As HistoricalCaptureTable
        Dim selected = tables.Where(matches).ToArray()
        Assert.AreEqual(1, selected.Length, context)
        Return selected(0)
    End Function

    Private Shared Function EncodedHistoricalText(value As String) As String
        Return "String:" & Convert.ToBase64String(Encoding.UTF8.GetBytes(value))
    End Function

    Public Shared Function FileName(key As String, culture As String) As String
        Return key.Replace("|", "-").Replace(" ", "") & "-" & If(culture = "", "iv", culture) & If(Environment.Version.Major < 5, "-net48", "") & ".txt"
    End Function
End Class

<TestClass>
Public Class SurvivalWorkflowBaselines
    <TestMethod>
    Public Sub BreslowEventEmptyStratumHonoursPhOffAndDetectsProtectedChanges()
        Const key As String = "Cox|Breslow|emptystratum"
        Dim fromArchive = IO.Path.Combine(RegressionWorkflowFixture.Root(), "evidence", "04A13", "baselines", SurvivalWorkflowFixture.FileName(key, ""))
        Dim old = File.ReadAllLines(fromArchive)
        Dim fit = SurvivalWorkflowFixture.Cox(key, SurvivalWorkflowFixture.Records(key))
        fit.Fit(TieMethod.Breslow)
        Dim capture = SurvivalWorkflowFixture.Snapshot(key, coxModel:=fit)
        SurvivalWorkflowFixture.AssertHistoricalCapture(old, capture, key)
        Dim strata = Array.IndexOf(capture, "STRATUM|S z")
        Assert.IsTrue(strata > 0)
        Dim wrong = DirectCast(capture.Clone(), String())
        wrong(strata + 4) = "D:0.01"
        Assert.ThrowsException(Of AssertFailedException)(Sub() SurvivalWorkflowFixture.AssertHistoricalCapture(old, wrong, key))
        wrong = DirectCast(capture.Clone(), String())
        wrong(3) = wrong(3).Replace("101,104", "104,101")
        Assert.ThrowsException(Of AssertFailedException)(Sub() SurvivalWorkflowFixture.AssertHistoricalCapture(old, wrong, key))
        fit.bComputePHScoreTest = False
        Dim off = fit.wrapResults("stratum", 0.05)
        Assert.AreEqual(4, off.Count, "The informative fit still publishes coefficients, model information, covariance and trace.")
        Dim absent = SurvivalWorkflowFixture.Snapshot(key, coxModel:=fit, projectedTables:=off)
        Assert.ThrowsException(Of AssertFailedException)(Sub() SurvivalWorkflowFixture.AssertHistoricalCapture(old, absent, key))
    End Sub

    <DataTestMethod><DynamicData(NameOf(WeightedLogrankWorkflowReference.UnchangedCases), GetType(WeightedLogrankWorkflowReference), DynamicDataSourceType.Method)>
    Public Sub FrozenCoreTablesCurvesResidualsAndFaults(key As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            For Each culture In {"", "sk-SK"}
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
                Dim actual = SurvivalWorkflowFixture.Snapshot(key)
                Dim folder = Path.Combine(RegressionWorkflowFixture.Root(), "evidence", "04A13", "baselines")
                Dim file = Path.Combine(folder, SurvivalWorkflowFixture.FileName(key, culture))
                If Environment.GetEnvironmentVariable("BESHSTAT_04A13_CAPTURE") = "PRECHANGE-f7d1c69" Then
                    Directory.CreateDirectory(folder)
                    Using stream As New FileStream(file, FileMode.CreateNew)
                        Using writer As New StreamWriter(stream, New UTF8Encoding(False)) With {.NewLine = ChrW(10)}
                            For Each line In actual : writer.WriteLine(line) : Next
                        End Using
                    End Using
                End If
                SurvivalWorkflowFixture.AssertHistoricalCapture(IO.File.ReadAllLines(file), actual, key)
            Next
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub
End Class
