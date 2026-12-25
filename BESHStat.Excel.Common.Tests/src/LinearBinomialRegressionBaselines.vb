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

' Source-derived real Core observations on unedited 49fcc30. NOT_GOLDEN.
Public NotInheritable Class LinearBinomialRegressionFixture
    Public Shared Function Fit(name As String) As RegressionWorkflowFixture
        Dim linear = name.StartsWith("LM", StringComparison.Ordinal)
        Dim binomial = name.StartsWith("Binomial", StringComparison.Ordinal)
        Dim alternate = name.EndsWith("alternate", StringComparison.Ordinal)
        Dim f = RegressionWorkflowFixture.Load(If(binomial, "glm_binomial_full.csv", "glm_gaussian_full.csv"))
        ' Preserve physical identities in deliberately reversed order; never sort the fit.
        Array.Reverse(f.Ids)
        If linear Then
            Dim lm As New LinearModel With {.bReturnCov = True, .bComputeResiduals = True}
            lm.Data(f.Data, f.Names, f.Ids, If(alternate, f.Weights, Nothing))
            lm.SetPredictorCodingFootnotes(New List(Of String) From {"Coding note first", "Coding note second"})
            lm.Fit(Not alternate, Nothing, If(alternate, TermSumOfSquaresType.TypeI, TermSumOfSquaresType.TypeIII))
            f.Tables = lm.wrapResults() : f.Fitted = RegressionWorkflowFixture.Column(lm.Fitted) : f.Residual = lm.AllResiduals_toPrint
        Else
            Dim family As Family = If(binomial, CType(New Binomial(), Family), New Gaussian())
            Dim link As Link = If(binomial, If(alternate, CType(New Probit(), Link), New Logit()), If(alternate, CType(New Log(), Link), New Identity()))
            Dim glm As New GLM(family, link) With {.bReturnCov = True, .bComputeResiduals = True, .bIterationDetails = True}
            glm.data(f.Data, f.Ids, f.Offset, f.Weights) : glm.setVarNames(DirectCast(f.Names.Clone(), String()))
            glm.settingInputs(0.05, 100, 0.000001)
            glm.Fit(1, False)
            f.Tables = glm.wrapResults("offset", "weight") : f.Fitted = RegressionWorkflowFixture.Column(glm.PredictedResponses)
            f.Residual = glm.AllResiduals : f.Converged = glm.Converged
        End If
        Return f
    End Function

    ' IF2 successor v1. The ordinary identity fit retains every unchanged 04A10 field.
    ' The displayed deviance ratio is descriptive, while the convergence decrement uses prior weights.
    Public Shared Function GaussianIdentitySuccessorV1(historical As String()) As String()
        Dim successor = DirectCast(historical.Clone(), String())
        Dim traceLabel = HistoricalText("LogLikelihood Change")
        Dim trace = Array.IndexOf(historical, traceLabel)
        Assert.IsTrue(trace > 0)
        Assert.AreEqual(HistoricalText("LogLikelihood"), historical(trace - 4))
        Dim first = {HistoricalDouble(historical(trace - 15)), HistoricalDouble(historical(trace - 11)), HistoricalDouble(historical(trace - 7))}
        Dim second = {HistoricalDouble(historical(trace - 14)), HistoricalDouble(historical(trace - 10)), HistoricalDouble(historical(trace - 6))}
        Dim fixture = RegressionWorkflowFixture.Load("glm_gaussian_full.csv")
        Dim objectiveChange As Double = 0.0, oldChange As Double = 0.0
        For row As Integer = 0 To fixture.Ids.Length - 1
            Dim response = fixture.Data(row, 0), offset = fixture.Offset(row)
            Dim a = response - (first(0) + first(1) * fixture.Data(row, 1) + first(2) * fixture.Data(row, 2) + offset)
            Dim b = response - (second(0) + second(1) * fixture.Data(row, 1) + second(2) * fixture.Data(row, 2) + offset)
            oldChange += a * a - b * b
            objectiveChange += fixture.Weights(row) * (a * a - b * b)
        Next
        Assert.AreEqual(oldChange, HistoricalDouble(historical(trace + 2)), 1.0E-9R)
        successor(trace + 2) = "D:" & objectiveChange.ToString("R", CultureInfo.InvariantCulture)
        ReplaceHistoricalLabel(successor, "Pseudo(McFadden) R²", "Pseudo R² (deviance ratio)")
        ReplaceHistoricalLabel(successor, "Relative Log - Likelihood Change", "Absolute objective deviance change")
        ReplaceHistoricalLabel(successor, "LogLikelihood", "Unweighted deviance")
        ReplaceHistoricalLabel(successor, "LogLikelihood Change", "Absolute objective deviance change")
        Return successor
    End Function

    Friend Shared Function HistoricalText(value As String) As String
        Return "String:" & Convert.ToBase64String(Encoding.UTF8.GetBytes(value))
    End Function

    Friend Shared Function HistoricalDouble(token As String) As Double
        Assert.IsTrue(token.StartsWith("D:", StringComparison.Ordinal), token)
        Return Double.Parse(token.Substring(2), CultureInfo.InvariantCulture)
    End Function

    Friend Shared Sub ReplaceHistoricalLabel(capture As String(), original As String, successor As String)
        Dim positions = Enumerable.Range(0, capture.Length).Where(Function(i) capture(i) = HistoricalText(original)).ToArray()
        Assert.AreEqual(1, positions.Length, original)
        capture(positions(0)) = HistoricalText(successor)
    End Sub

    Friend Shared Function UsesQualifiedGlmSuccessor(name As String) As Boolean
        Return name = "Gaussian-alternate" OrElse name = "Binomial-ordinary" OrElse name = "Binomial-alternate"
    End Function

    ' IF2/IF5 v1. The score roots and every changed numerical projection are derived
    ' independently from the inputs, prior weights and offset. Historic topology and
    ' unchanged cells remain checked within the existing comparison path.
    Friend Shared Sub AssertQualifiedGlmCapture(historical As String(), actual As String(), name As String)
        Dim referencePath = Path.Combine(RegressionWorkflowFixture.Root(), "BESHStat.Excel.Common.Tests", "TestData", "GlmSuccessors", name & "-successor-v1.tsv")
        Dim entries = File.ReadAllLines(referencePath).Skip(1).Select(Function(line) line.Split(ChrW(9))).ToArray()
        Dim checks = entries.ToDictionary(Function(row) String.Join("|", row.Take(3)), Function(row) row, StringComparer.Ordinal)
        Dim oldTables = ReadGlmCaptureTables(historical), tables = ReadGlmCaptureTables(actual)
        Dim workflow = name = "GLM-workflow-alternate"
        Dim binomial = workflow OrElse name.StartsWith("Binomial-", StringComparison.Ordinal), probit = name = "Binomial-alternate"
        Dim fitTableCount = If(binomial, 7, 4)
        Dim terms = {"Intercept", "x1", "x2"}
        Dim modelLabels As New Dictionary(Of String, String)(StringComparer.Ordinal) From {
            {"Pseudo R² (deviance ratio)", "Pseudo(McFadden) R²"},
            {"Absolute objective deviance change", "Relative Log - Likelihood Change"}}
        CollectionAssert.AreEqual(historical.Take(2).ToArray(), actual.Take(2).ToArray(), "Original input row IDs")
        Assert.AreEqual("True", actual(2), name & " fit availability")
        Assert.AreEqual(fitTableCount + If(workflow, 5, 0), tables.Count, name)
        Assert.AreEqual(tables.Count, oldTables.Count, name)

        For index As Integer = 0 To tables.Count - 1
            Dim current = tables(index), prior = oldTables(index)
            Dim normalized = DirectCast(current.Cells.Clone(), String())
            If index >= fitTableCount Then
                AssertClassificationSuccessorV1(prior, current, checks, index - fitTableCount)
                Continue For
            ElseIf index = 0 Then
                Assert.AreEqual(prior.Metadata, current.Metadata)
                Dim fields = {"Coefficient", "Std. Error", "Z", "P-value", "95% CI Lower", "95% CI Upper"}
                For row As Integer = 0 To terms.Length - 1
                    For column As Integer = 0 To fields.Length - 1
                        VerifyGlmField(checks, "Coefficient", terms(row), fields(column), current.Cell(row + 1, column + 1))
                        normalized((row + 1) * current.Columns + column + 1) = prior.Cell(row + 1, column + 1)
                    Next
                Next
            ElseIf index = 1 Then
                Assert.AreEqual(prior.Metadata, current.Metadata)
                For row As Integer = 1 To current.Rows - 1
                    Dim label = DecodeHistoricalText(current.Cell(row, 0))
                    Dim key = "Model|" & label & "|Value"
                    If Not checks.ContainsKey(key) Then
                        If label = "Converged?" Then
                            Assert.AreEqual(HistoricalText("True"), current.Cell(row, 1))
                            normalized(row * current.Columns + 1) = prior.Cell(row, 1)
                        End If
                        Continue For
                    End If
                    If modelLabels.ContainsKey(label) Then
                        Assert.AreEqual(HistoricalText(modelLabels(label)), prior.Cell(row, 0))
                        normalized(row * current.Columns) = prior.Cell(row, 0)
                    End If
                    VerifyGlmField(checks, "Model", label, "Value", current.Cell(row, 1), label = "Number of Iterations")
                    normalized(row * current.Columns + 1) = prior.Cell(row, 1)
                    If checks.ContainsKey("Model|" & label & "|p-value") Then
                        VerifyGlmField(checks, "Model", label, "p-value", current.Cell(row, 3))
                        normalized(row * current.Columns + 3) = prior.Cell(row, 3)
                    End If
                Next
            ElseIf index = fitTableCount - 1 Then
                Assert.AreEqual(prior.Metadata, current.Metadata)
                For row As Integer = 0 To terms.Length - 1
                    For column As Integer = 0 To terms.Length - 1
                        VerifyGlmField(checks, "Covariance", terms(row), terms(column), current.Cell(row + 2, column + 1))
                        normalized((row + 2) * current.Columns + column + 1) = prior.Cell(row + 2, column + 1)
                    Next
                Next
            ElseIf index = fitTableCount - 2 Then
                Dim iterationCount = entries.Count(Function(entry) entry(0) = "Iteration" AndAlso entry(1) = "Intercept")
                Assert.AreEqual("TABLE 6 " & (iterationCount + 1).ToString(CultureInfo.InvariantCulture) & " 0 1 1 0  ", current.Metadata)
                Assert.AreEqual("NULL", current.Cell(0, 0))
                Dim rows = {"Intercept", "x1", "x2", "Unweighted deviance", "Absolute objective deviance change"}
                For column As Integer = 1 To iterationCount
                    Dim ordinal = column.ToString(CultureInfo.InvariantCulture)
                    Assert.AreEqual(HistoricalText("Iteration " & ordinal), current.Cell(0, column))
                    For row As Integer = 0 To rows.Length - 1
                        Assert.AreEqual(HistoricalText(rows(row)), current.Cell(row + 1, 0))
                        VerifyGlmField(checks, "Iteration", rows(row), ordinal, current.Cell(row + 1, column))
                    Next
                Next
                Continue For
            ElseIf index = 3 AndAlso binomial Then
                Assert.AreEqual(If(probit, "TABLE 4 6 0 1 1 1  ", prior.Metadata), current.Metadata)
                Assert.AreEqual("TABLE 3 6 0 1 1 0  ", prior.Metadata)
                Dim fields = {"Effect", "Wald Chi2", "P-value", "95% CI Lower", "95% CI Upper"}
                For row As Integer = 1 To 2
                    For column As Integer = 1 To fields.Length
                        VerifyGlmField(checks, "Exponentiated", terms(row), fields(column - 1), current.Cell(row, column))
                        normalized(row * current.Columns + column) = prior.Cell(row, column)
                    Next
                Next
                If probit Then
                    Assert.AreEqual(HistoricalText("exp(coefficient)"), current.Cell(0, 1))
                    Assert.AreEqual(HistoricalText("For the Probit link, exp(coefficient) is not an odds ratio; interpret coefficients on the link scale."), current.Cell(3, 0))
                    Assert.IsTrue(Enumerable.Range(1, 5).All(Function(col) current.Cell(3, col) = "NULL"))
                    normalized(1) = prior.Cell(0, 1)
                    normalized = normalized.Take(prior.Cells.Length).ToArray()
                End If
            ElseIf index = 4 AndAlso binomial Then
                Assert.AreEqual(prior.Metadata, current.Metadata)
                For row As Integer = 2 To current.Rows - 2
                    For col As Integer = 0 To current.Columns - 1
                        Dim label = DecodeHistoricalText(prior.Cell(1, col))
                        VerifyGlmField(checks, "Hosmer-Lemeshow", (row - 1).ToString(CultureInfo.InvariantCulture), label, current.Cell(row, col))
                        normalized(row * current.Columns + col) = prior.Cell(row, col)
                    Next
                Next
                Dim footer = current.Rows - 1
                Dim parts = DecodeHistoricalText(current.Cell(footer, 0)).Split(New String() {", DF=", ", P-value="}, StringSplitOptions.None)
                Assert.AreEqual(3, parts.Length)
                StringAssert.StartsWith(parts(0), "Chi2=")
                Assert.AreEqual("8", parts(1))
                VerifyGlmField(checks, "Hosmer-Lemeshow", "Summary", "Chi2", "D:" & Double.Parse(parts(0).Substring(5), CultureInfo.CurrentCulture).ToString("R", CultureInfo.InvariantCulture))
                VerifyGlmField(checks, "Hosmer-Lemeshow", "Summary", "P-value", "D:" & Double.Parse(parts(2), CultureInfo.CurrentCulture).ToString("R", CultureInfo.InvariantCulture))
                normalized(footer * current.Columns) = prior.Cell(footer, 0)
            Else
                Assert.AreEqual(prior.Metadata, current.Metadata)
            End If
            AssertCapture(prior.Cells, normalized, name & " table " & index.ToString(CultureInfo.InvariantCulture))
        Next

        Dim fitted = Array.IndexOf(actual, "FITTED"), residual = Array.IndexOf(actual, "RESIDUAL")
        Dim originalResidual = Array.IndexOf(historical, "RESIDUAL")
        Dim ids = historical(1).Split(","c)
        Assert.AreEqual(ids.Length.ToString(CultureInfo.InvariantCulture) & " 1", actual(fitted + 1))
        Assert.AreEqual(fitted + 2 + ids.Length, residual)
        Assert.AreEqual(historical(originalResidual + 1), actual(residual + 1))
        Dim residualHeaders = historical.Skip(originalResidual + 2).Take(7).ToArray()
        CollectionAssert.AreEqual(residualHeaders, actual.Skip(residual + 2).Take(7).ToArray())
        For row As Integer = 0 To ids.Length - 1
            VerifyGlmField(checks, "Fitted", ids(row), "Value", actual(fitted + 2 + row))
            For col As Integer = 0 To residualHeaders.Length - 1
                VerifyGlmField(checks, "Residual", ids(row), DecodeHistoricalText(residualHeaders(col)), actual(residual + 9 + row * 7 + col))
            Next
        Next
        Assert.AreEqual(residual + 9 + ids.Length * 7, actual.Length)
        Assert.AreEqual(0, checks.Count, "Every independently authored field must be checked once.")
    End Sub

    Private Shared Sub AssertClassificationSuccessorV1(prior As GlmCaptureTable, current As GlmCaptureTable,
                                                         checks As Dictionary(Of String, String()), ordinal As Integer)
        Dim sections = {"Confusion Matrix", "Summary", "Calibration", "Brier Score", "Threshold Performance"}
        Dim title = sections(ordinal)
        Assert.AreEqual(prior.Metadata, current.Metadata, title)
        Assert.AreEqual(HistoricalText("GLM Binary Classification - " & title), current.Cell(0, 0))
        Dim normalized = DirectCast(current.Cells.Clone(), String())
        Dim firstRow = If(ordinal = 1 OrElse ordinal = 3, 1, 2)
        Dim finalRow = current.Rows - If(ordinal = 0 OrElse ordinal = 2, 2, 1)
        Dim labelsInFirstColumn = ordinal = 0 OrElse ordinal = 1 OrElse ordinal = 3
        For row As Integer = firstRow To finalRow
            Dim rowKey = If(labelsInFirstColumn, DecodeHistoricalText(prior.Cell(row, 0)),
                            (row - firstRow + 1).ToString(CultureInfo.InvariantCulture))
            For col As Integer = If(labelsInFirstColumn, 1, 0) To current.Columns - 1
                Dim label = If(ordinal = 1 OrElse ordinal = 3, "Value", DecodeHistoricalText(prior.Cell(1, col)))
                VerifyGlmField(checks, "Class " & title, rowKey, label, current.Cell(row, col), ordinal = 2 AndAlso col = 0)
                normalized(row * current.Columns + col) = prior.Cell(row, col)
            Next
        Next
        AssertCapture(prior.Cells, normalized, title & " labels and layout")
    End Sub

    Friend Shared Sub VerifyGlmField(checks As Dictionary(Of String, String()), section As String, row As String, col As String, token As String, Optional isInteger As Boolean = False)
        Dim key = section & "|" & row & "|" & col
        Assert.IsTrue(checks.ContainsKey(key), key)
        Dim fields = checks(key)
        Assert.IsTrue(checks.Remove(key), key)
        If fields(3) = "nan" Then
            Assert.AreEqual(HistoricalText("N/A"), token, key & " availability")
            Return
        End If
        Dim number = If(isInteger, Double.Parse(DecodeToken(token, "Int32:"), CultureInfo.InvariantCulture), HistoricalDouble(token))
        Assert.AreEqual(Double.Parse(fields(3), CultureInfo.InvariantCulture), number,
                        Double.Parse(fields(4), CultureInfo.InvariantCulture), key)
    End Sub

    Friend Shared Function DecodeHistoricalText(token As String) As String
        Return DecodeToken(token, "String:")
    End Function

    Friend Shared Function DecodeToken(token As String, prefix As String) As String
        StringAssert.StartsWith(token, prefix)
        Return Encoding.UTF8.GetString(Convert.FromBase64String(token.Substring(prefix.Length)))
    End Function

    Friend NotInheritable Class GlmCaptureTable
        Public Metadata As String
        Public Rows As Integer
        Public Columns As Integer
        Public Cells As String()
        Public Function Cell(row As Integer, column As Integer) As String
            Return Cells(row * Columns + column)
        End Function
    End Class

    Friend Shared Function ReadGlmCaptureTables(lines As String()) As List(Of GlmCaptureTable)
        Dim tables As New List(Of GlmCaptureTable)
        Dim position As Integer = 3
        While lines(position) <> "FITTED"
            StringAssert.StartsWith(lines(position), "TABLE ")
            Dim dimensions = lines(position).Split(" "c)
            Dim rows = Integer.Parse(dimensions(1), CultureInfo.InvariantCulture), cols = Integer.Parse(dimensions(2), CultureInfo.InvariantCulture)
            Assert.AreEqual(dimensions(1) & " " & dimensions(2), lines(position + 1))
            tables.Add(New GlmCaptureTable With {.Metadata = lines(position), .Rows = rows, .Columns = cols, .Cells = lines.Skip(position + 2).Take(rows * cols).ToArray()})
            position += 2 + rows * cols
        End While
        Return tables
    End Function

    Public Shared Sub AssertCapture(expected() As String, actual() As String, name As String)
        Assert.AreEqual(expected.Length, actual.Length, name)
        For i = 0 To expected.Length - 1
            If expected(i).StartsWith("D:", StringComparison.Ordinal) AndAlso actual(i).StartsWith("D:", StringComparison.Ordinal) Then
                Dim e = Double.Parse(expected(i).Substring(2), CultureInfo.InvariantCulture), a = Double.Parse(actual(i).Substring(2), CultureInfo.InvariantCulture)
                If Double.IsNaN(e) Then
                    Assert.IsTrue(Double.IsNaN(a), name & " cell " & i)
                Else
                    Assert.AreEqual(e, a, Math.Max(0.000000001, Math.Abs(e) * 0.000000001), name & " cell " & i)
                End If
            Else
                Assert.AreEqual(expected(i), actual(i), name & " cell " & i)
            End If
        Next
    End Sub
End Class

<TestClass>
Public Class LinearBinomialRegressionBaselines
    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub QualifiedLinksRetainTheirRootAcrossStartsWeightsAndPredictorUnits(probit As Boolean)
        Dim sample = RegressionWorkflowFixture.Load(If(probit, "glm_binomial_full.csv", "glm_gaussian_full.csv"))
        Dim family As Family = If(probit, DirectCast(New Binomial(), Family), New Gaussian())
        Dim link As Link = If(probit, DirectCast(New Probit(), Link), New Log())
        For Each weighted In {False, True}
            Dim expected As Double()
            If probit Then
                expected = If(weighted, {-0.3207701058863444R, 0.7296544855451818R, -0.34485755495191145R},
                                        {-0.2687271963834654R, 0.6964350207879452R, -0.32698140472235665R})
            Else
                expected = If(weighted, {0.5706045588236909R, 0.546840496025131R, 0.20191975783752433R},
                                        {0.5596740049671567R, 0.5504116597906101R, 0.19389118295580884R})
            End If
            Dim data = DirectCast(sample.Data.Clone(), Double(,))
            For row As Integer = 0 To sample.Ids.Length - 1
                data(row, 1) *= 32.0R
                data(row, 2) /= 8.0R
            Next
            Dim model As New GLM(family, link) With {.startParams = If(probit, {-0.24R, 0.6R / 32.0R, -0.3R * 8.0R}, {0.5R, 0.5R / 32.0R, 0.15R * 8.0R})}
            model.data(data, sample.Ids, sample.Offset, If(weighted, sample.Weights, Nothing))
            model.setVarNames(sample.Names)
            model.settingInputs(0.05R, 100, 1.0E-6R)
            model.Fit(1, True)
            Assert.IsTrue(model.Converged, "The independently qualified root must be retained.")
            Dim beta = model.results.Coeffs_est
            Assert.AreEqual(expected(0), beta(0), 2.0E-9R)
            Assert.AreEqual(expected(1), beta(1) * 32.0R, 2.0E-9R)
            Assert.AreEqual(expected(2), beta(2) / 8.0R, 2.0E-9R)
            model.settingInputs(0.05R, 1, 1.0E-6R)
            model.Fit(1, True)
            Assert.IsFalse(model.Converged, "The iteration limit cannot establish a stationary fit.")
            Assert.AreEqual(2, DirectCast(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Number of Iterations"), 0), Integer))
        Next
    End Sub

    <TestMethod>
    Public Sub QualifiedGlmSuccessorDetectsCoefficientRoleAndProbabilityTypeChanges()
        Const name As String = "Binomial-alternate"
        Dim culture = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.InvariantCulture
            Dim folder = Path.Combine(RegressionWorkflowFixture.Root(), "evidence", "04A10", "baselines")
            Dim historical = File.ReadAllLines(Path.Combine(folder, name & If(Environment.Version.Major < 5, "-net48", "") & ".txt"))
            Dim actual = RegressionWorkflowFixture.Canonical(LinearBinomialRegressionFixture.Fit(name))
            LinearBinomialRegressionFixture.AssertQualifiedGlmCapture(historical, actual, name)
            Dim changed = DirectCast(actual.Clone(), String())
            changed(13) = "D:0.1"
            Assert.ThrowsException(Of AssertFailedException)(Sub() LinearBinomialRegressionFixture.AssertQualifiedGlmCapture(historical, changed, name))
            changed = DirectCast(actual.Clone(), String())
            changed(16) = LinearBinomialRegressionFixture.HistoricalText("0.00001")
            Assert.ThrowsException(Of AssertFailedException)(Sub() LinearBinomialRegressionFixture.AssertQualifiedGlmCapture(historical, changed, name))
        Finally
            CultureInfo.CurrentCulture = culture
        End Try
    End Sub

    <DataTestMethod>
    <DataRow("LM-ordinary")><DataRow("LM-alternate")>
    <DataRow("Gaussian-ordinary")><DataRow("Gaussian-alternate")>
    <DataRow("Binomial-ordinary")><DataRow("Binomial-alternate")>
    Public Sub FrozenPrechangeCoreTablesAndVectors(name As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.InvariantCulture
            Dim actual = RegressionWorkflowFixture.Canonical(LinearBinomialRegressionFixture.Fit(name))
            Dim path = IO.Path.Combine(RegressionWorkflowFixture.Root(), "evidence", "04A10", "baselines", name & If(Environment.Version.Major < 5, "-net48", "") & ".txt")
            If Environment.GetEnvironmentVariable("BESHSTAT_04A10_CAPTURE") = "PRECHANGE-49fcc30" Then
                Directory.CreateDirectory(IO.Path.GetDirectoryName(path))
                Using stream As New FileStream(path, FileMode.CreateNew)
                    Using writer As New StreamWriter(stream, New UTF8Encoding(False))
                        For Each line In actual : writer.WriteLine(line) : Next
                    End Using
                End Using
            End If
            Dim expected = File.ReadAllLines(path)
            If name = "Gaussian-ordinary" Then expected = LinearBinomialRegressionFixture.GaussianIdentitySuccessorV1(expected)
            If LinearBinomialRegressionFixture.UsesQualifiedGlmSuccessor(name) Then
                LinearBinomialRegressionFixture.AssertQualifiedGlmCapture(expected, actual, name)
            Else
                LinearBinomialRegressionFixture.AssertCapture(expected, actual, name)
            End If
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub
End Class
