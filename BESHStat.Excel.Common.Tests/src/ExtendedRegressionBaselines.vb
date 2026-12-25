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

Public NotInheritable Class ExtendedRegressionFixture
    Public Shared Function Root() As String
        Return Path.Combine(RegressionWorkflowFixture.Root(), "evidence", "04A11", "baselines")
    End Function
    Public Shared Function DefectObservations() As String()
        Dim lines As New List(Of String) From {"04A11-prechange-defects-NOT_GOLDEN"}
        For Each alpha In {0.05, 0.1}
            Dim f = RegressionWorkflowFixture.Load("glm_gaussian_full.csv"), lm As New LinearModel With {.bReturnCov = True, .bComputeResiduals = True}
            lm.Data(f.Data, f.Names, f.Ids) : lm.Fit(True, Nothing, TermSumOfSquaresType.TypeIII)
            lines.Add("LM requested=" & alpha.ToString("R", CultureInfo.InvariantCulture) & " actual=" & lm.Alpha.ToString("R", CultureInfo.InvariantCulture))
            f.Tables = lm.wrapResults() : f.Fitted = RegressionWorkflowFixture.Column(lm.Fitted) : f.Residual = lm.AllResiduals_toPrint
            lines.AddRange(RegressionWorkflowFixture.Canonical(f))
        Next
        For Each intercept As Boolean In {False, True}
            For Each cov In {False, True}
                Dim f = RegressionWorkflowFixture.Load("glm_gaussian_full.csv"), names = DirectCast(f.Names.Clone(), String())
                Dim glm As New GLM(New Gaussian(), New Identity()) With {.bReturnCov = cov}
                glm.data(f.Data, f.Ids) : glm.setVarNames(names) : glm.settingInputs(0.05, 100, 0.000001) : glm.Fit(If(intercept, 1, 0), False)
                Dim before = String.Join("|", names)
                glm.wrapResults(Nothing, Nothing) : glm.wrapResults(Nothing, Nothing)
                lines.Add($"COV intercept={intercept} enabled={cov} before={before} after={String.Join("|", names)}")
            Next
        Next
        For Each response In {0.0, 1.0}
            For Each interceptOnly In {False, True}
                For Each hl In {False, True}
                    For Each sections In {False, True}
                        Dim data(23, If(interceptOnly, 0, 1)) As Double
                        For i = 0 To 23
                            data(i, 0) = response
                            If Not interceptOnly Then data(i, 1) = i - 11.5
                        Next
                        Dim glm As New GLM(New Binomial(), New Logit()) With {.bHosmerLemeshow = hl, .bReturnCov = sections, .bIterationDetails = sections, .bComputeResiduals = sections}
                        glm.data(data) : glm.setVarNames(If(interceptOnly, {"y"}, {"y", "x"})) : glm.settingInputs(0.05, 1, 0.00000000000001)
                        Dim status As String
                        Try
                            glm.Fit(1, False)
                            Dim tables = glm.wrapResults(Nothing, Nothing)
                            status = "tables=" & tables.Count.ToString(CultureInfo.InvariantCulture)
                        Catch ex As Exception
                            status = ex.GetType().FullName
                        End Try
                        lines.Add($"CONSTANT y={response} interceptOnly={interceptOnly} hl={hl} sections={sections} converged={glm.Converged} outcome={status}")
                    Next
                Next
            Next
        Next
        Return lines.ToArray()
    End Function
    ' IF2 version 1. This successor covers only the original eighty-row weighted-offset
    ' NB2 requests. Its joint score, mean information and published diagnostics are
    ' evaluated independently. All preserved fields still use the frozen comparator.
    Friend Shared Sub AssertIntendedOffsetNb2V1(historical As String(), actual As String(), alternate As Boolean)
        Dim referencePath = Path.Combine(RegressionWorkflowFixture.Root(), "BESHStat.Excel.Common.Tests", "TestData", "GlmSuccessors", "Nb2-intended-offset-v1.tsv")
        Dim entries = File.ReadAllLines(referencePath).Skip(1).Select(Function(line) line.Split(ChrW(9))).ToArray()
        Dim checks = entries.ToDictionary(Function(row) String.Join("|", row.Take(3)), Function(row) row, StringComparer.Ordinal)
        Dim previous = LinearBinomialRegressionFixture.ReadGlmCaptureTables(historical), selected = LinearBinomialRegressionFixture.ReadGlmCaptureTables(actual)
        Dim terms = {"Intercept", "x1", "x2"}
        Assert.AreEqual(If(alternate, 4, 3), previous.Count)
        Assert.AreEqual(previous.Count, selected.Count)
        CollectionAssert.AreEqual(historical.Take(3).ToArray(), actual.Take(3).ToArray())
        Dim ids = historical(1).Split(","c)
        Assert.AreEqual(80, ids.Length)
        Dim coefficient = selected(0), oldCoefficients = previous(0)
        Assert.AreEqual(oldCoefficients.Metadata, coefficient.Metadata)
        Dim coefficientCells = DirectCast(coefficient.Cells.Clone(), String())
        For row As Integer = 1 To terms.Length
            For col As Integer = 1 To coefficient.Columns - 1
                Dim label = LinearBinomialRegressionFixture.DecodeHistoricalText(oldCoefficients.Cell(0, col))
                VerifyNb2Field(checks, "Coefficient", terms(row - 1), label, coefficient.Cell(row, col))
                coefficientCells(row * coefficient.Columns + col) = oldCoefficients.Cell(row, col)
            Next
        Next
        LinearBinomialRegressionFixture.AssertCapture(oldCoefficients.Cells, coefficientCells, "NB2 coefficients v1")

        Dim oldModel = previous(1), model = selected(1)
        Assert.AreEqual("TABLE 20 4 0 1 1 0 3 ", oldModel.Metadata)
        Assert.AreEqual("TABLE 22 4 0 1 1 0 3 ", model.Metadata)
        CollectionAssert.AreEqual(oldModel.Cells.Take(12).ToArray(), model.Cells.Take(12).ToArray())
        Dim labels = {"Null deviance", "Residual deviance", "Weighted log likelihood (sum w log full NB2 mass)", "# observations",
                      "Legacy fixed-alpha unweighted deviance difference (LR inference unavailable)", "Legacy unweighted deviance goodness of fit",
                      "Legacy Pearson diagnostic", "Legacy unweighted pseudo R²", "AIC (unit positive weights only)",
                      "AICc unavailable (NB2 correction unestablished)", "BIC (unit positive weights only)", "Scale", "Dispersion", "Variance function V(u)=",
                      "NB9 profile evaluations", "NB9 maximum normalized joint score", "NB9 qualified local candidate?", "Coefficient uncertainty convention",
                      "Joint inference and dispersion uncertainty"}
        Dim scoreToken As String = Nothing
        For i As Integer = 0 To labels.Length - 1
            Dim label = labels(i), row = i + 3, value = model.Cell(row, 1)
            Assert.AreEqual(LinearBinomialRegressionFixture.HistoricalText(label), model.Cell(row, 0), "NB2 model row " & row)
            Dim oldCount = If(row < oldModel.Rows, oldModel.Cell(row, 2), LinearBinomialRegressionFixture.HistoricalText(""))
            Assert.AreEqual(oldCount, model.Cell(row, 2), label & " parameter or degree count")
            If row >= 7 AndAlso row <= 9 Then
                Assert.AreEqual("D:NaN", model.Cell(row, 3), label & " has no calibrated probability")
            Else
                Dim original = If(row < oldModel.Rows, oldModel.Cell(row, 3), LinearBinomialRegressionFixture.HistoricalText(""))
                Assert.AreEqual(original, model.Cell(row, 3), label & " probability role")
            End If
            If checks.ContainsKey("Model|" & label & "|Value") Then
                VerifyNb2Field(checks, "Model", label, "Value", value)
                Continue For
            End If
            Select Case label
                Case "# observations" : Assert.AreEqual(oldModel.Cell(row, 1), value)
                Case "AIC (unit positive weights only)", "AICc unavailable (NB2 correction unestablished)", "BIC (unit positive weights only)"
                    Assert.AreEqual("D:NaN", value)
                Case "Variance function V(u)="
                    ' The report displays a Single in the current culture. .NET Framework
                    ' and modern .NET use different default digit counts for that value.
                    Dim displayedAlpha = CSng(1.219107886176984R).ToString(CultureInfo.CurrentCulture)
                    Assert.AreEqual(LinearBinomialRegressionFixture.HistoricalText($"u+({displayedAlpha})u^2"), value)
                Case "NB9 profile evaluations"
                    Assert.IsTrue(Integer.Parse(LinearBinomialRegressionFixture.DecodeToken(value, "Int32:"), CultureInfo.InvariantCulture) > 0)
                Case "NB9 maximum normalized joint score"
                    scoreToken = value
                    Dim score = LinearBinomialRegressionFixture.HistoricalDouble(value)
                    Assert.IsTrue(score >= 0.0R AndAlso score <= 1.0E-10R, label)
                Case "NB9 qualified local candidate?" : Assert.AreEqual(LinearBinomialRegressionFixture.HistoricalText("True"), value)
                Case "Coefficient uncertainty convention"
                    Assert.AreEqual(LinearBinomialRegressionFixture.HistoricalText("Conditional expected Fisher; alpha plug-in; weight-model calibration unqualified"), value)
                Case "Joint inference and dispersion uncertainty"
                    Assert.AreEqual(LinearBinomialRegressionFixture.HistoricalText("See INFERENCE_V1 joint observed-information report; no boundary inference"), value)
                Case Else : Assert.Fail(label)
            End Select
        Next

        If alternate Then
            Assert.AreEqual("TABLE 7 2 0 1 1 0  ", selected(2).Metadata)
            Assert.AreEqual("TABLE 7 4 0 1 1 0  ", previous(2).Metadata)
            Dim profile = selected(2)
            Assert.AreEqual("NULL", profile.Cell(0, 0))
            Assert.AreEqual(LinearBinomialRegressionFixture.HistoricalText("Selected profile"), profile.Cell(0, 1))
            Dim profileRows = terms.Concat({"Dispersion alpha", "Unweighted log likelihood at selected profile", "Maximum normalized joint score"}).ToArray()
            For row As Integer = 0 To profileRows.Length - 2
                Assert.AreEqual(LinearBinomialRegressionFixture.HistoricalText(profileRows(row)), profile.Cell(row + 1, 0))
                VerifyNb2Field(checks, "Profile", profileRows(row), "Selected profile", profile.Cell(row + 1, 1))
            Next
            Assert.AreEqual(LinearBinomialRegressionFixture.HistoricalText(profileRows.Last()), profile.Cell(6, 0))
            Assert.AreEqual(scoreToken, profile.Cell(6, 1))
        End If
        Dim covariance = selected.Last(), formerCovariance = previous.Last()
        Assert.AreEqual(formerCovariance.Metadata, covariance.Metadata)
        Dim covarianceCells = DirectCast(covariance.Cells.Clone(), String())
        For row As Integer = 0 To terms.Length - 1
            For col As Integer = 0 To terms.Length - 1
                VerifyNb2Field(checks, "Covariance", terms(row), terms(col), covariance.Cell(row + 2, col + 1))
                covarianceCells((row + 2) * covariance.Columns + col + 1) = formerCovariance.Cell(row + 2, col + 1)
            Next
        Next
        LinearBinomialRegressionFixture.AssertCapture(formerCovariance.Cells, covarianceCells, "NB2 conditional covariance v1")
        Dim fitted = Array.IndexOf(actual, "FITTED"), residual = Array.IndexOf(actual, "RESIDUAL")
        Dim oldResidual = Array.IndexOf(historical, "RESIDUAL")
        Assert.AreEqual("80 1", actual(fitted + 1))
        Assert.AreEqual(fitted + 82, residual)
        For row As Integer = 0 To ids.Length - 1
            VerifyNb2Field(checks, "Fitted", ids(row), "Value", actual(fitted + 2 + row))
        Next
        If alternate Then
            Assert.AreEqual("NULL", actual(residual + 1))
            Assert.AreEqual(residual + 2, actual.Length)
        Else
            Assert.AreEqual("81 7", actual(residual + 1))
            Assert.AreEqual(historical(oldResidual + 1), actual(residual + 1))
            Dim headlines = historical.Skip(oldResidual + 2).Take(7).ToArray()
            CollectionAssert.AreEqual(headlines, actual.Skip(residual + 2).Take(7).ToArray())
            For row As Integer = 0 To ids.Length - 1
                For col As Integer = 0 To headlines.Length - 1
                    VerifyNb2Field(checks, "Residual", ids(row), LinearBinomialRegressionFixture.DecodeHistoricalText(headlines(col)), actual(residual + 9 + row * 7 + col))
                Next
            Next
            Assert.AreEqual(residual + 9 + ids.Length * 7, actual.Length)
        End If
        Assert.IsTrue(checks.Values.All(Function(row) row(0) = If(alternate, "Residual", "Profile")), "Every field in the requested report is checked.")
    End Sub

    Private Shared Sub VerifyNb2Field(checks As Dictionary(Of String, String()), section As String, row As String, col As String, token As String)
        LinearBinomialRegressionFixture.VerifyGlmField(checks, section, row, col, token)
    End Sub

    Public Shared Sub Capture(name As String, lines() As String)
        Directory.CreateDirectory(Root())
        Using stream As New FileStream(Path.Combine(Root(), name), FileMode.CreateNew)
            Using writer As New StreamWriter(stream, New UTF8Encoding(False)) With {.NewLine = ChrW(10)}
                For Each line In lines : writer.WriteLine(line) : Next
            End Using
        End Using
    End Sub
End Class

<TestClass>
Public Class ExtendedRegressionBaselines
    <DataTestMethod><DataRow("NB2", False)><DataRow("NB2", True)><DataRow("ZIP", False)><DataRow("ZIP", True)><DataRow("Ordinal", False)><DataRow("Ordinal", True)><DataRow("Multinomial", False)><DataRow("Multinomial", True)>
    Public Sub FrozenFourFamilyTablesAndVectors(kind As String, alternate As Boolean)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.InvariantCulture
            Dim actual = RegressionWorkflowFixture.Canonical(RegressionWorkflowFixture.Fit(kind, alternate))
            Dim name = kind & If(alternate, "-alternate", "-ordinary") & If(Environment.Version.Major < 5, "-net48", "") & ".txt"
            If Environment.GetEnvironmentVariable("BESHSTAT_04A11_CAPTURE") = "PRECHANGE-463aaa1" Then ExtendedRegressionFixture.Capture(name, actual)
            Dim expected = File.ReadAllLines(Path.Combine(ExtendedRegressionFixture.Root(), name))
            If kind = "NB2" Then
                ExtendedRegressionFixture.AssertIntendedOffsetNb2V1(expected, actual, alternate)
            Else
                LinearBinomialRegressionFixture.AssertCapture(expected, actual, name)
            End If
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub
    <TestMethod>
    Public Sub PreservedExecutablePrechangeDefectObservation()
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.InvariantCulture
            Dim name = "defects-before" & If(Environment.Version.Major < 5, "-net48", "") & ".txt"
            If Environment.GetEnvironmentVariable("BESHSTAT_04A11_CAPTURE") = "PRECHANGE-463aaa1" Then ExtendedRegressionFixture.Capture(name, ExtendedRegressionFixture.DefectObservations())
            Dim before = File.ReadAllLines(Path.Combine(ExtendedRegressionFixture.Root(), name))
            Assert.IsTrue(before.Any(Function(s) s.Contains("LM requested=0.1 actual=0.05")))
            Assert.IsTrue(before.Any(Function(s) s.Contains("after=Intercept|x1|x2")))
            Assert.IsTrue(before.Any(Function(s) s.Contains("System.NullReferenceException")))
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub
End Class
