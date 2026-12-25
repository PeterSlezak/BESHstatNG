Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

' Pre-edit merged Core, original GUI request semantics; reference candidates only.
Public NotInheritable Class MixedModelWorkflowFixture
    Public Y, Visit As Double()
    Public X, Z As Double(,)
    Public Subjects As Object()
    Public Rows As Integer()
    Public FixedNames As String() = {"Intercept", "visit"}
    Public RandomNames As String()
    Public Shared Function Cases() As IEnumerable(Of Object())
        Dim keys As New List(Of String)
        For Each cov In {"Identity", "CS", "AR1", "UN", "CSH", "TOEP"}
            keys.Add("MMRM|" & cov & "|Large-sample normal|REML|toy")
        Next
        For Each inf In {"Residual DF", "Between-within DF", "Satterthwaite", "Kenward-Roger", "unknown"}
            keys.Add("MMRM|CS|" & inf & "|REML|toy")
        Next
        keys.AddRange({"MMRM|CS|Kenward-Roger|ML|toy", "MMRM|CS|Large-sample normal|ML|toy",
            "MMRM|AR1|Satterthwaite|REML|missing", "MMRM|CS|Kenward-Roger|REML|orthodont",
            "LMM|Random Intercept|Large-sample normal|REML|toy", "LMM|Random Intercept|Residual DF|ML|toy",
            "LMM|Random Intercept|Satterthwaite|REML|toy", "LMM|Random Intercept|Kenward-Roger|ML|toy",
            "LMM|Random Intercept + Slope|Kenward-Roger|REML|toy", "LMM|Variance Components (VC/Diag)|Large-sample normal|REML|toy",
            "LMM|Random Intercept|unknown|REML|novisit", "LMM|Random Intercept + Slope|Satterthwaite|REML|sleep-unbalanced",
            "LMM|Random Intercept + Slope|Large-sample normal|REML|sleep", "LMM|Random Intercept|Large-sample normal|REML|limit"})
        Return keys.Select(Function(k) New Object() {k})
    End Function
    Public Shared Function Load(key As String) As MixedModelWorkflowFixture
        Dim p = key.Split("|"c), mmrm = p(0) = "MMRM", f As New MixedModelWorkflowFixture
        Dim ys As New List(Of Double), vs As New List(Of Double), subjects As New List(Of Object), rows As New List(Of Integer)
        If p(4) = "orthodont" OrElse p(4).StartsWith("sleep", StringComparison.Ordinal) Then
            Dim csv = If(p(4) = "orthodont", "mmrm_orthodont_potthoffroy_long.csv", If(p(4) = "sleep", "mixedmodel_lmm_sleepstudy_random_slope_data.csv", "mixedmodel_lmm_sleepstudy_random_slope_unbalanced_data.csv"))
            Dim lines = File.ReadAllLines(Path.Combine(RegressionWorkflowFixture.Root(), "BESHStatNG.Test", "TestData", csv))
            For i = 1 To lines.Length - 1
                Dim cells = lines(i).Split(","c)
                ys.Add(Double.Parse(cells(If(p(4) = "orthodont", 6, 0)), CultureInfo.InvariantCulture))
                vs.Add(Double.Parse(cells(If(p(4) = "orthodont", 4, 1)), CultureInfo.InvariantCulture))
                subjects.Add(cells(If(p(4) = "orthodont", 0, 2))) : rows.Add(101 + i * 3)
            Next
        Else
            For i = 0 To 35
                Dim subject = i Mod 12, v = 2 - i \ 12
                If p(4) = "missing" AndAlso (i = 5 OrElse i = 21 OrElse i = 30) Then Continue For
                ys.Add(8 + 0.7 * v + 0.3 * Math.Sin(subject) + 0.18 * Math.Cos(i * 1.7) + 0.08 * (subject Mod 3) * v)
                vs.Add(CDbl(v)) : subjects.Add("S" & (11 - subject).ToString("D2", CultureInfo.InvariantCulture)) : rows.Add(101 + i * 3)
            Next
        End If
        f.Y = ys.ToArray() : f.Visit = If(p(4) = "novisit", Nothing, vs.ToArray())
        f.Subjects = subjects.ToArray() : f.Rows = rows.ToArray()
        ReDim f.X(f.Y.Length - 1, 1)
        Dim q = If(mmrm, 0, If(p(1) = "Random Intercept", 1, 2))
        If q > 0 Then ReDim f.Z(f.Y.Length - 1, q - 1)
        f.RandomNames = If(q = 1, New String() {"Intercept"}, If(q = 2, New String() {"Intercept", "visit"}, Nothing))
        For i = 0 To f.Y.Length - 1
            f.X(i, 0) = 1 : f.X(i, 1) = vs(i)
            If q > 0 Then f.Z(i, 0) = 1
            If q > 1 Then f.Z(i, 1) = vs(i)
        Next
        Return f
    End Function
    Public Shared Function LegacyRequest(key As String, f As MixedModelWorkflowFixture) As MixedModelFitRequest
        Dim p = key.Split("|"c), mmrm = p(0) = "MMRM"
        Dim blocks = MixedModelBlockData.FromArrays(f.Y, f.X, f.Subjects, f.Z, f.Visit, mmrm OrElse f.Visit IsNot Nothing, f.Rows)
        Dim method = If(p(3) = "ML", MixedModelFitMethod.ML, MixedModelFitMethod.REML)
        If String.Equals(p(2), "Kenward-Roger", StringComparison.OrdinalIgnoreCase) Then method = MixedModelFitMethod.REML
        Dim req = If(mmrm, MixedModelFitRequest.CreateMMRM(blocks, MixedModelRStructUtils.createMixedModelRStruct(p(1)), method),
            MixedModelFitRequest.CreateLMM(blocks, New IdentityR(), MixedModelGStructUtils.createMixedModelGStruct(p(1)), method))
        req.ResponseVarName = "response" : req.SubjectVarName = "subject" : req.VisitVarName = If(f.Visit Is Nothing, "", "visit")
        req.FixedEffectNames = f.FixedNames : req.RandomEffectNames = f.RandomNames
        req.FixedFormulaText = "visit" : req.RandomFormulaText = If(mmrm, "", If(f.RandomNames.Length = 1, "Random intercept only", "visit"))
        req.RequestLabel = p(0)
        Select Case p(2)
            Case "Large-sample normal" : req.FixedInferenceMethod = MixedModelFixedInferenceMethod.WaldNormal
            Case "Residual DF" : req.FixedInferenceMethod = MixedModelFixedInferenceMethod.ResidualDF
            Case "Satterthwaite" : req.FixedInferenceMethod = MixedModelFixedInferenceMethod.Satterthwaite : req.UseSatterthwaite = True
            Case "Kenward-Roger"
                If mmrm Then req.EnableFullKenwardRogerForMmrm() Else req.EnableFullKenwardRogerForLmm()
            Case Else : req.FixedInferenceMethod = If(mmrm, MixedModelFixedInferenceMethod.BetweenWithin, MixedModelFixedInferenceMethod.WaldNormal)
        End Select
        Dim ctl = req.Control
        ctl.MaxIter = If(p(4) = "limit", 1, 50) : ctl.Epsilon = 0.000001 : ctl.StepTolerance = ctl.Epsilon : ctl.FunctionTolerance = ctl.Epsilon
        ctl.CovarianceOptimizerMode = MixedModelCovarianceOptimizerMode.AverageInformationReml
        ctl.CovarianceGradientMode = MixedModelCovarianceGradientMode.Auto : ctl.Trace = True : req.Control = ctl
        Return req
    End Function
    Public Shared Function Fit(key As String, req As MixedModelFitRequest) As MixedModelResult
        Return If(key.StartsWith("MMRM|", StringComparison.Ordinal), New MMRM(req).Fit(), New LMM(req).Fit())
    End Function
    Public Shared Function Capture(key As String, Optional req As MixedModelFitRequest = Nothing, Optional result As MixedModelResult = Nothing,
                                   Optional tables As List(Of ResultTable) = Nothing) As String()
        Dim lines As New List(Of String) From {"04A14-Core-NOT_GOLDEN", key}
        Try
            Dim f = Load(key) : req = If(req, LegacyRequest(key, f))
            For Each block In req.Data.Blocks
                lines.Add("SUBJECT|" & block.SubjectKey) : AddArray(lines, block.RowIndices)
                AddArray(lines, block.Y) : AddArray(lines, block.X) : AddArray(lines, block.Z) : AddArray(lines, block.Visit)
            Next
            result = If(result, Fit(key, req))
            lines.Add("STATUS|" & result.Converged.ToString() & "|" & result.Cancelled.ToString() & "|" & result.Interrupted.ToString())
            lines.Add("INFERENCE|" & result.FixedInferenceMethod.ToString())
            AddArray(lines, result.Beta) : AddArray(lines, result.VarBeta) : AddArray(lines, result.BetaDF)
            AddArray(lines, result.BetaP) : AddArray(lines, result.Theta) : AddArray(lines, result.FittedMarginal) : AddArray(lines, result.ResidualRaw)
            lines.AddRange(CanonicalTables(If(tables, result.wrapResults(0.05, True, key.StartsWith("LMM|", StringComparison.Ordinal), False))))
        Catch ex As OperationCanceledException
            Throw
        Catch ex As Exception
            lines.Add("CORE_FAILURE|" & ex.GetType().FullName)
        End Try
        Return lines.ToArray()
    End Function
    Public Shared Sub AddArray(lines As List(Of String), array As Array)
        If array Is Nothing Then lines.Add("NULL") : Return
        lines.Add("ARRAY|" & String.Join(",", Enumerable.Range(0, array.Rank).Select(Function(i) array.GetLength(i))))
        For Each v As Object In array
            lines.Add(If(TypeOf v Is Double, "D:" & CDbl(v).ToString("R", CultureInfo.InvariantCulture), v.GetType().Name & ":" & Convert.ToBase64String(Encoding.UTF8.GetBytes(Convert.ToString(v, CultureInfo.InvariantCulture)))))
        Next
    End Sub
    Public Shared Function CanonicalTables(tables As List(Of ResultTable)) As String()
        Dim lines As New List(Of String)
        For Each t In tables
            Dim m = t.ToOutputModel(), cells = m.Values
            lines.Add($"TABLE {m.RowCount} {m.ColumnCount} {m.TitleRows} {m.HeaderTopRows} {m.HeaderLeftColumns} {m.FooterRows} {String.Join(",", m.PvalueColumns)} {String.Join(";", m.PvalueCells.Select(Function(c) c.BodyRow.ToString() & "," & c.BodyColumn.ToString()))}")
            For r = 0 To m.RowCount - 1
                For col = 0 To m.ColumnCount - 1
                    Dim v = cells(r, col)
                    If col > 0 AndAlso TypeOf cells(r, col - 1) Is String Then
                        Dim label = CStr(cells(r, col - 1))
                        If label = "Execution time" OrElse label.EndsWith("time ms", StringComparison.Ordinal) Then v = "<elapsed>"
                    End If
                    If v Is Nothing Then
                        lines.Add("NULL")
                    ElseIf TypeOf v Is Double Then
                        lines.Add("D:" & CDbl(v).ToString("R", CultureInfo.InvariantCulture))
                    Else
                        lines.Add(v.GetType().Name & ":" & Convert.ToBase64String(Encoding.UTF8.GetBytes(Convert.ToString(v, CultureInfo.InvariantCulture))))
                    End If
                Next
            Next
        Next
        Return lines.ToArray()
    End Function
    Public Shared Function Name(key As String, culture As String) As String
        Return String.Join("-", key.Split("|"c)).Replace(" ", "").Replace("/", "_") & "-" & If(culture = "", "iv", culture) & If(Environment.Version.Major < 5, "-net48", "") & ".txt"
    End Function

    Friend Shared Sub AssertReviewedFitCapture(historical As String(), actual As String(), key As String)
        If key <> "MMRM|TOEP|Large-sample normal|REML|toy" Then
            LinearBinomialRegressionFixture.AssertCapture(ReviewedRemlInferenceExpectations(key, historical), actual, key)
            Return
        End If
        ' IF4 v1. Independent marginal REML, score and Average Information trajectory.
        ' Keep all nonqualified cells under the immutable 04A14 comparison and budget.
        Dim referencePath = Path.Combine(RegressionWorkflowFixture.Root(), "BESHStat.Excel.Common.Tests", "TestData", "MixedModels", "toeplitz-reml-successor-v1.tsv")
        Dim reference = File.ReadAllLines(referencePath).Skip(1).Select(Function(line) line.Split(ChrW(9))).ToArray()
        Dim normalized = DirectCast(actual.Clone(), String())
        Dim histTrace = ToeplitzTable(historical, "Optimizer trace")
        Dim currentTrace = ToeplitzTable(actual, "Optimizer trace")
        Assert.AreEqual(histTrace, currentTrace, "All report sections precede the optimizer trace in their original order.")
        Dim steps As Integer = reference.Count(Function(row) row(0) = "Optimizer trace" AndAlso row(2) = "Iteration")
        Assert.AreEqual("TABLE " & (steps + 2).ToString(CultureInfo.InvariantCulture) & " 6 1 1 0 0  ", actual(currentTrace))
        Assert.AreEqual(currentTrace + 1 + (steps + 2) * 6, actual.Length)
        CollectionAssert.AreEqual(historical.Skip(histTrace + 1).Take(12).ToArray(), actual.Skip(currentTrace + 1).Take(12).ToArray())
        Dim sourceIds As New List(Of String)
        For line As Integer = 0 To Array.IndexOf(historical, "STATUS|True|False|False") - 1
            If historical(line).StartsWith("SUBJECT|", StringComparison.Ordinal) Then
                Assert.AreEqual("ARRAY|3", historical(line + 1))
                For row As Integer = 0 To 2
                    sourceIds.Add(ReadToeplitzToken(historical(line + 2 + row), "Int32:"))
                Next
            End If
        Next
        Assert.AreEqual(36, sourceIds.Count)
        Assert.AreEqual(36, sourceIds.Distinct().Count())
        Dim status = Array.IndexOf(historical, "INFERENCE|WaldNormal")
        Assert.AreEqual("INFERENCE|WaldNormal", actual(status))
        For Each row In reference
            Dim section = row(0), rowKey = row(1), colKey = row(2)
            Dim expected = Double.Parse(row(3), CultureInfo.InvariantCulture), budget = Double.Parse(row(4), CultureInfo.InvariantCulture)
            Dim position As Integer
            Dim term As Integer = If(rowKey = "Intercept", 0, 1)
            Select Case section
                Case "Beta", "VarBeta", "BetaP", "LogBetaP", "Theta", "Fitted", "Residual"
                    Dim arrayOffset As Integer
                    Dim arrayIndex As Integer
                    Select Case section
                        Case "Beta" : arrayOffset = 1 : arrayIndex = term
                        Case "VarBeta" : arrayOffset = 4 : arrayIndex = term * 2 + If(colKey = "Intercept", 0, 1)
                        Case "BetaP", "LogBetaP" : arrayOffset = 12 : arrayIndex = term
                        Case "Theta"
                            arrayOffset = 15
                            arrayIndex = Array.IndexOf({"log_sigma2", "atanhPartialCorr_lag1", "atanhPartialCorr_lag2"}, rowKey)
                        Case "Fitted", "Residual"
                            arrayOffset = If(section = "Fitted", 19, 56)
                            arrayIndex = sourceIds.IndexOf(rowKey)
                    End Select
                    Assert.IsTrue(arrayIndex >= 0 AndAlso historical(status + arrayOffset).StartsWith("ARRAY|", StringComparison.Ordinal), section)
                    position = status + arrayOffset + 1 + arrayIndex
                Case "Optimizer trace"
                    Dim column = Array.IndexOf({"Iteration", "Objective", "Gradient norm", "Step norm", "Step size", "New objective"}, colKey)
                    Assert.IsTrue(column >= 0)
                    position = currentTrace + 13 + (Integer.Parse(rowKey, CultureInfo.InvariantCulture) - 1) * 6 + column
                Case Else
                    Dim table = ToeplitzTable(actual, section)
                    Dim dimensions = actual(table).Split(" "c)
                    Dim columns = Integer.Parse(dimensions(2), CultureInfo.InvariantCulture)
                    Assert.AreEqual(historical(table), actual(table), section)
                    Dim firstCol = If(section = "Covariance parameters", 1, 0)
                    Dim heading = Enumerable.Range(0, columns).Single(Function(col) actual(table + 1 + columns + col) = LinearBinomialRegressionFixture.HistoricalText(colKey))
                    Dim matchingRow = Enumerable.Range(2, Integer.Parse(dimensions(1), CultureInfo.InvariantCulture) - 2).
                        Single(Function(r) actual(table + 1 + r * columns + firstCol) = LinearBinomialRegressionFixture.HistoricalText(rowKey))
                    position = table + 1 + matchingRow * columns + heading
            End Select
            Dim numeric As Double
            If section = "Convergence" AndAlso rowKey = "Iterations" Then
                numeric = Integer.Parse(ReadToeplitzToken(actual(position), "Int32:"), CultureInfo.InvariantCulture)
            Else
                numeric = LinearBinomialRegressionFixture.HistoricalDouble(actual(position))
            End If
            If section = "LogBetaP" Then numeric = Math.Log(numeric)
            Assert.AreEqual(expected, numeric, budget, section & " / " & rowKey & " / " & colKey)
            If section <> "Optimizer trace" Then normalized(position) = historical(position)
        Next
        Dim convergence = ToeplitzTable(actual, "Convergence")
        Dim messagePosition = Enumerable.Range(convergence + 1, currentTrace - convergence - 1).
            Single(Function(i) actual(i) = LinearBinomialRegressionFixture.HistoricalText("Message")) + 1
        Dim message = ReadToeplitzToken(actual(messagePosition), "String:")
        Const prefix As String = "Converged: Toeplitz REML information-scaled score "
        StringAssert.StartsWith(message, prefix)
        Dim scaledScore = Double.Parse(message.Substring(prefix.Length).Split(" "c)(0), CultureInfo.InvariantCulture)
        Assert.AreEqual(9.048327698208187E-7R, scaledScore, 1.0E-9R)
        normalized(messagePosition) = historical(messagePosition)
        LinearBinomialRegressionFixture.AssertCapture(historical.Take(histTrace).ToArray(), normalized.Take(currentTrace).ToArray(), key)
    End Sub

    Private Shared Function ToeplitzTable(capture As String(), title As String) As Integer
        Dim field = LinearBinomialRegressionFixture.HistoricalText(title)
        Return Enumerable.Range(0, capture.Length - 1).Single(Function(i) capture(i).StartsWith("TABLE ", StringComparison.Ordinal) AndAlso capture(i + 1) = field)
    End Function

    Private Shared Function ReadToeplitzToken(token As String, prefix As String) As String
        StringAssert.StartsWith(token, prefix)
        Return Encoding.UTF8.GetString(Convert.FromBase64String(token.Substring(prefix.Length)))
    End Function

    Friend Shared Function ReviewedRemlInferenceExpectations(key As String, historical As String()) As String()
        Const revisedKey As String = "MMRM|AR1|Satterthwaite|REML|missing"
        If key <> revisedKey Then Return historical

        ' Successor v1, approved 2026-12-20. The archived p records use the original
        ' tail implementation. The review's before values use the integrated tail
        ' implementation at the same old df. Validate the archived records here.
        Assert.AreEqual(revisedKey, historical(1))
        Assert.AreEqual("ARRAY|2", historical(249))
        Assert.AreEqual("ARRAY|2", historical(252))
        Assert.AreEqual("String:SW50ZXJjZXB0", historical(343))
        Assert.AreEqual("String:dmlzaXQ=", historical(351))
        Assert.AreEqual("String:REY=", historical(338))
        Assert.AreEqual("String:UHIoPnx0fCk=", historical(340))
        Assert.AreEqual("String:TG93ZXIgOTUlIENJ", historical(341))
        Assert.AreEqual("String:VXBwZXIgOTUlIENJ", historical(342))

        Dim positions = {250, 251, 253, 254, 346, 348, 349, 350, 354, 356, 357, 358}
        Dim archived = {17.35053922882937R, 24.787022287605414R, 0.0R, 2.220446049250313E-16R,
                        17.35053922882937R, 0.0R, 7.82156165784266R, 8.158300747536966R,
                        24.787022287605414R, 2.220446049250313E-16R, 0.7138253103542124R, 0.88229062105027R}
        Dim successor = {17.349773551206827R, 24.78662299848315R, 2.106323271748092E-25R, 1.463633287475208E-16R,
                         17.349773551206827R, 2.106323271748092E-25R, 7.821561103994635R, 8.158301301384991R,
                         24.78662299848315R, 1.463633287475208E-16R, 0.7138252409328218R, 0.8822906904716605R}
        Dim result = DirectCast(historical.Clone(), String())
        For i = 0 To positions.Length - 1
            Dim position = positions(i)
            Dim record = historical(position)
            Assert.IsTrue(record.StartsWith("D:", StringComparison.Ordinal), "Historical capture cell " & position)
            Dim value = Double.Parse(record.Substring(2), CultureInfo.InvariantCulture)
            Assert.AreEqual(archived(i), value, 4.0E-16R * Math.Abs(archived(i)), "Historical capture cell " & position)
            result(position) = "D:" & successor(i).ToString("R", CultureInfo.InvariantCulture)
        Next
        CollectionAssert.AreEqual(positions,
            Enumerable.Range(0, historical.Length).Where(Function(i) result(i) <> historical(i)).ToArray())
        Return result
    End Function
End Class

<TestClass>
Public Class MixedModelWorkflowBaselines
    <TestMethod>
    Public Sub ToeplitzRemlPreservesEstimationAcrossStartsUnitsOrderingAndInference()
        Const key As String = "MMRM|TOEP|Large-sample normal|REML|toy"
        Dim sample = MixedModelWorkflowFixture.Load(key)
        Dim baseline = MixedModelWorkflowFixture.Fit(key, MixedModelWorkflowFixture.LegacyRequest(key, sample))
        Assert.IsTrue(baseline.Converged)
        Dim reordered = MixedModelWorkflowFixture.Load(key)
        Dim order = Enumerable.Range(0, sample.Y.Length).Reverse().ToArray()
        reordered.Y = order.Select(Function(i) 5.0R * sample.Y(i)).ToArray()
        reordered.Visit = order.Select(Function(i) sample.Visit(i)).ToArray()
        reordered.Rows = order.Select(Function(i) sample.Rows(i)).ToArray()
        reordered.Subjects = order.Select(Function(i) sample.Subjects(i)).ToArray()
        For i As Integer = 0 To order.Length - 1
            reordered.X(i, 0) = sample.X(order(i), 0)
            reordered.X(i, 1) = sample.X(order(i), 1)
        Next
        Dim request = MixedModelWorkflowFixture.LegacyRequest(key, reordered)
        request.FixedInferenceMethod = MixedModelFixedInferenceMethod.ResidualDF
        request.StartThetaR = {Math.Log(25.0R * 0.08R), 0.95R, -0.20R}
        Dim changed = MixedModelWorkflowFixture.Fit(key, request)
        Assert.IsTrue(changed.Converged, changed.Message)
        For lag As Integer = 0 To 2
            Assert.AreEqual(baseline.ResidualCovarianceUserScale(0, lag), changed.ResidualCovarianceUserScale(0, lag) / 25.0R, 3.0E-8R)
        Next
        For col As Integer = 0 To 1
            Assert.AreEqual(baseline.Beta(col), changed.Beta(col) / 5.0R, 3.0E-9R)
        Next
        Dim incompleteKey = key.Replace("|toy", "|missing")
        Dim incomplete = MixedModelWorkflowFixture.Fit(incompleteKey,
            MixedModelWorkflowFixture.LegacyRequest(incompleteKey, MixedModelWorkflowFixture.Load(incompleteKey)))
        Assert.IsTrue(incomplete.Converged, incomplete.Message)
        Dim reference = {0.07630510194800821R, 0.055374955124819596R, 0.03317898270855958R}
        For lag As Integer = 0 To 2
            Assert.AreEqual(reference(lag), incomplete.ResidualCovarianceUserScale(0, lag), 3.0E-8R)
        Next
        Dim control = request.Control
        control.MaxIter = 1
        request.Control = control
        Dim exhausted = MixedModelWorkflowFixture.Fit(key, request)
        Assert.IsFalse(exhausted.Converged, "An exhausted Average Information route cannot borrow convergence from a fallback.")
    End Sub

    <DataTestMethod><DynamicData(NameOf(MixedModelWorkflowFixture.Cases), GetType(MixedModelWorkflowFixture), DynamicDataSourceType.Method)>
    Public Sub FrozenOriginalCoreRequestsFitsAndReports(key As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            For Each culture In {"", "sk-SK"}
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
                Dim actual = MixedModelWorkflowFixture.Capture(key), folder = IO.Path.Combine(RegressionWorkflowFixture.Root(), "evidence", "04A14", "baselines")
                Dim path = IO.Path.Combine(folder, MixedModelWorkflowFixture.Name(key, culture))
                If Environment.GetEnvironmentVariable("BESHSTAT_04A14_CAPTURE") = "PRECHANGE-b02480a" Then
                    Directory.CreateDirectory(folder)
                    Using stream As New FileStream(path, FileMode.CreateNew)
                        Using writer As New StreamWriter(stream, New UTF8Encoding(False)) With {.NewLine = ChrW(10)}
                            For Each line In actual : writer.WriteLine(line) : Next
                        End Using
                    End Using
                End If
                MixedModelWorkflowFixture.AssertReviewedFitCapture(File.ReadAllLines(path), actual, key)
            Next
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub
End Class
