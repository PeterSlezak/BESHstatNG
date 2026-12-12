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

''' <summary>Pre-edit real Core execution, with the unchanged geeData import/sort.
''' Sanitized deterministic synthetic rows; no reimplementation of GEE equations.</summary>
Public NotInheritable Class GeeWorkflowFixture
    Private Const IterationLimitKey As String = "Gaussian|Identity|Independence|Robust|limit"
    Public Shared Function Cases() As IEnumerable(Of Object())
        Dim keys As New List(Of String)
        For Each cov In GEEcovStruct.CovStructsList
            For Each se In {"Robust", "Naive", "Bias Reduced"}
                keys.Add("Gaussian|Identity|" & cov & "|" & se & "|time")
            Next
            keys.Add("Gaussian|Identity|" & cov & "|Robust|irregular")
        Next
        keys.AddRange({"Gaussian|Identity|Independence|Robust|notime", "Gaussian|Identity|Independence|Robust|intercept",
            "Gaussian|Identity|Independence|Robust|start", "Gaussian|Identity|Independence|Robust|limit",
            "Gaussian|Power|Independence|Robust|time", "Binomial|Logit|Independence|Robust|time",
            "Binomial|Probit|Independence|Naive|time", "Poisson|Log|Independence|Robust|time",
            "NegativeBinomial|Log|Independence|Robust|time", "Gamma|Log|Independence|Robust|time"})
        Return keys.Select(Function(k) New Object() {k})
    End Function

    Public Shared Function Raw(key As String) As geeData
        Dim parts = key.Split("|"c), hasTime = parts(4) <> "notime", interceptOnly = parts(4) = "intercept"
        Dim columns As New List(Of String) From {"y"}
        If Not interceptOnly Then columns.Add("x")
        columns.Add("cluster")
        If hasTime Then columns.Add("visit")
        columns.AddRange({"offset", "weight"})
        Dim input(50, columns.Count - 1) As Object
        Dim valid As Integer = 0
        For row = 0 To 50
            Dim g = valid Mod 12, visit = valid \ 12
            Dim x = (g - 5.5) / 7.0 + visit * 0.5
            Dim y = 2.0 + 0.3 * x + 0.15 * Math.Sin(2.0 * g + visit) + 0.07 * (g Mod 3)
            Select Case parts(0)
                Case "Binomial" : y = If((g * 7 + visit * 3) Mod 11 < 5, 1.0, 0.0)
                Case "Poisson", "NegativeBinomial" : y = 1 + (g Mod 4) + ((g + visit * 3) Mod 3)
            End Select
            input(row, 0) = If(row = 5 OrElse row = 18 OrElse row = 34, Nothing, CType(y, Object))
            Dim c = 1
            If Not interceptOnly Then input(row, c) = x : c += 1
            input(row, c) = CDbl((g * 5) Mod 12) : c += 1
            If hasTime Then
                input(row, c) = If(parts(4) = "irregular", New Double() {0, 2, 7, 11}(visit), CDbl(visit))
                c += 1
            End If
            input(row, c) = 0.02 * (visit - 1.5) : input(row, c + 1) = CDbl(1 + ((g + visit) Mod 3))
            If input(row, 0) IsNot Nothing Then valid += 1
        Next
        Dim imported As New geeData With {.bTime = hasTime, .bOffset = True, .bWeights = True}
        imported.DataImportRawMatrix(input, columns.ToArray(), firstSourceRow:=17)
        Return imported
    End Function

    Public Shared Function Matrix(raw As geeData) As Double(,)
        Dim values(raw.nRows - 1, raw.nCols - 1) As Double
        For i = 0 To raw.nRows - 1
            For j = 0 To raw.nCols - 1 : values(i, j) = CDbl(raw.FinalData(i, j)) : Next
        Next
        Return values
    End Function

    Public Shared Function Model(key As String, raw As geeData) As GEE
        Dim parts = key.Split("|"c), family = FamilyUtils.createFamily(parts(0))
        family.pdAlpha = 0.8
        Dim link = If(parts(1) = "Power", LinkUtils.createLink(parts(1), 0.5), LinkUtils.createLink(parts(1)))
        Dim fit As New GEE(family, link, GEEcovStructUtils.createGEEcovMat(parts(2)), parts(3))
        fit.data(Matrix(raw), raw.ClusterIdData, raw.RowIds, raw.OffsetData, raw.WeightData, If(raw.bTime, raw.TimeData, Nothing))
        fit.setVarNames(raw.varNames, raw.ClusterIdVarName, raw.OffsetVarName, raw.WeightVarName, If(raw.bTime, raw.TimeVarName, Nothing))
        fit.bComputeResiduals = True : fit.bIterationDetails = True
        fit.settingInputs(0.1, If(parts(4) = "limit", 0, 50), 0.000001, False)
        If parts(4) = "start" Then fit.startParams = {2.0, 0.3}
        Return fit
    End Function

    Public Shared Function Execute(key As String, Optional model As GEE = Nothing, Optional raw As geeData = Nothing) As String()
        raw = If(raw, GeeWorkflowFixture.Raw(key))
        Dim lines As New List(Of String) From {"04A12-real-Core-NOT_GOLDEN", key,
            "IDS|" & String.Join(",", raw.RowIds), "CLUSTERS|" & String.Join(",", raw.ClusterIdData),
            "TIME|" & If(raw.bTime, String.Join(",", raw.TimeData.Select(Function(t) t.ToString("R", CultureInfo.InvariantCulture))), "ABSENT")}
        Dim fit As GEE = Nothing
        Try
            fit = If(model, GeeWorkflowFixture.Model(key, raw))
            fit.Fit(key.EndsWith("|start", StringComparison.Ordinal))
            lines.AddRange(Snapshot(raw, fit))
        Catch ex As OperationCanceledException
            Throw
        Catch ex As Exception
            If String.Equals(key, IterationLimitKey, StringComparison.Ordinal) Then AssertExpectedIterationLimitFailure(fit, ex)
            lines.Add("CORE_FAILURE|" & ex.GetType().FullName)
        End Try
        Return lines.ToArray()
    End Function

    Public Shared Function Snapshot(raw As geeData, fit As GEE) As String()
        Dim f As New RegressionWorkflowFixture With {.Data = Matrix(raw), .Names = raw.varNames, .Ids = raw.RowIds,
            .Tables = fit.wrapResults(), .Fitted = RegressionWorkflowFixture.Column(fit.PredictedResponses),
            .Residual = If(fit.bComputeResiduals, fit.AllResiduals, Nothing)}
        Dim lines As New List(Of String)(RegressionWorkflowFixture.Canonical(f))
        For Each name In {"Robust", "Naive", "Bias Reduced"}
            Dim cov = fit.GetParameterCovarianceMatrix(name)
            lines.Add("COVARIANCE|" & name)
            AddMatrix(lines, cov)
        Next
        lines.Add("WORKING_CORRELATION") : AddMatrix(lines, fit.WorkingCorrelationMatrix)
        lines.Add("OBSERVED|" & String.Join(",", fit.ObservedResponses.Select(Function(v) v.ToString("R", CultureInfo.InvariantCulture))))
        lines.Add("LINEAR|" & String.Join(",", fit.LinearPredictors.Select(Function(v) v.ToString("R", CultureInfo.InvariantCulture))))
        lines.Add("WEIGHTS|" & String.Join(",", fit.ObservationWeights.Select(Function(v) v.ToString("R", CultureInfo.InvariantCulture))))
        Return lines.ToArray()
    End Function

    Private Shared Sub AddMatrix(lines As List(Of String), matrix(,) As Double)
        If matrix Is Nothing Then lines.Add("NOT_AVAILABLE") : Return
        lines.Add($"AXIS|{matrix.GetLength(0)}|{matrix.GetLength(1)}")
        For i = 0 To matrix.GetLength(0) - 1
            Dim row = i
            lines.Add(String.Join(",", Enumerable.Range(0, matrix.GetLength(1)).Select(Function(j) matrix(row, j).ToString("R", CultureInfo.InvariantCulture))))
        Next
    End Sub

    Public Shared Function FileName(key As String, culture As String) As String
        Return key.Replace("|", "-").Replace(" ", "") & "-" & If(culture = "", "iv", culture) & If(Environment.Version.Major < 5, "-net48", "") & ".txt"
    End Function

    ' The limit successor is not an allowance for arbitrary fitting failures.
    ' Require the exact initialization-budget outcome and no published fit state.
    Private Shared Sub AssertExpectedIterationLimitFailure(fit As GEE, failure As Exception)
        Assert.AreEqual(GetType(InvalidOperationException), failure.GetType(), IterationLimitKey & " unexpected exception: " & failure.ToString())
        Assert.AreEqual("GEE independence estimating equations did not establish a stationary reference within the existing iteration limit; QIC is unavailable.", failure.Message, IterationLimitKey & " termination reason")
        Assert.IsNotNull(fit, IterationLimitKey & " model construction must have succeeded")
        Assert.IsTrue(fit.Diagnostics.Any(Function(d) d.StartsWith("Weighted Independence reference unavailable: reference shared iteration budget exhausted; attempted steps: 1;", StringComparison.Ordinal)), IterationLimitKey & " exhausted initialization budget")
        Assert.IsTrue(fit.Diagnostics.Contains("GEE initialization did not establish an accepted mean-model state; reference trial predictions are unavailable."), IterationLimitKey & " initialization state")
        Assert.IsNull(fit.PredictedResponses, IterationLimitKey & " unpublished fitted means")
        Assert.IsNull(fit.PredictedResponsesInInputOrder, IterationLimitKey & " unpublished input-order fitted means")
        Assert.IsNull(fit.LinearPredictors, IterationLimitKey & " unpublished linear predictors")
        Assert.IsNull(fit.AllResiduals, IterationLimitKey & " unpublished residuals")
        For Each name In {"Robust", "Naive", "Bias Reduced"}
            Assert.IsNull(fit.GetParameterCovarianceMatrix(name), IterationLimitKey & " unpublished " & name & " covariance")
        Next
    End Sub

    ' Explicit successor registry. New cases require independently reviewed expectations;
    ' unknown keys always use their original historical reference, never an automatic capture.
    ' A successful report uses the named numeric sections rather than hard-coded cell indices.
    Public Shared Sub AssertExpectedCapture(actual() As String, key As String, culture As String)
        Dim successorFolder As String, expectedLength As Integer, successfulReport As Boolean = True
        Select Case key
            Case "Gaussian|Identity|Independence|Robust|start"
                successorFolder = "GaussianIdentityIndependenceRobustStart" : expectedLength = 562
            Case "Gaussian|Identity|Independence|Robust|time", "Gaussian|Identity|Independence|Robust|notime"
                successorFolder = "GaussianIdentityIndependenceRobustDefaultStart" : expectedLength = 551
            Case "Gaussian|Identity|Independence|Naive|time"
                successorFolder = "GaussianIdentityIndependenceCovarianceVariants" : expectedLength = 551
            Case "Gaussian|Identity|Independence|Bias Reduced|time"
                successorFolder = "GaussianIdentityIndependenceCovarianceVariants" : expectedLength = 565
            Case "Gaussian|Identity|Independence|Robust|intercept"
                successorFolder = "IndependenceAdditionalVariants" : expectedLength = 533
            Case "Gaussian|Identity|Independence|Robust|irregular", "Binomial|Logit|Independence|Robust|time", "Binomial|Probit|Independence|Naive|time"
                successorFolder = "IndependenceAdditionalVariants" : expectedLength = 551
            Case "Gaussian|Identity|Exchangable|Robust|time", "Gaussian|Identity|Exchangable|Robust|irregular", "Gaussian|Identity|Exchangable|Naive|time"
                successorFolder = "ExchangeableGaussianVariants" : expectedLength = 655
            Case "Gaussian|Identity|Exchangable|Bias Reduced|time"
                successorFolder = "ExchangeableGaussianVariants" : expectedLength = 669
            Case "Gaussian|Identity|Autoregressive|Robust|time", "Gaussian|Identity|Autoregressive|Robust|irregular", "Gaussian|Identity|Autoregressive|Naive|time"
                successorFolder = "AutoregressiveGaussianVariants" : expectedLength = 569
            Case "Gaussian|Identity|Autoregressive|Bias Reduced|time"
                successorFolder = "AutoregressiveGaussianVariants" : expectedLength = 583
            Case "Gaussian|Identity|Toeplitz|Robust|time", "Gaussian|Identity|Toeplitz|Robust|irregular", "Gaussian|Identity|Toeplitz|Naive|time"
                successorFolder = "ToeplitzGaussianVariants" : expectedLength = 563
            Case "Gaussian|Identity|Toeplitz|Bias Reduced|time"
                successorFolder = "ToeplitzGaussianVariants" : expectedLength = 577
            Case "Gaussian|Identity|Unstructured|Robust|time", "Gaussian|Identity|Unstructured|Robust|irregular", "Gaussian|Identity|Unstructured|Naive|time"
                successorFolder = "UnstructuredGaussianVariants" : expectedLength = 563
            Case "Gaussian|Identity|Unstructured|Bias Reduced|time"
                successorFolder = "UnstructuredGaussianVariants" : expectedLength = 577
            Case "Gamma|Log|Independence|Robust|time", "NegativeBinomial|Log|Independence|Robust|time", "Gaussian|Power|Independence|Robust|time", "Poisson|Log|Independence|Robust|time"
                successorFolder = "IndependenceRemainingFamilies" : expectedLength = 551
            Case IterationLimitKey
                successorFolder = "GaussianIdentityIndependenceRobustLimit" : expectedLength = 6 : successfulReport = False
            Case Else
                ' Preserve the historical comparison, but expose a captured failure type
                ' in length-mismatch diagnostics for the remaining scenarios.
                Dim comparisonName As String = key
                If actual.Length > 0 AndAlso actual(actual.Length - 1).StartsWith("CORE_FAILURE|", StringComparison.Ordinal) Then
                    comparisonName &= " [" & actual(actual.Length - 1) & "]"
                End If
                LinearBinomialRegressionFixture.AssertCapture(File.ReadAllLines(Path.Combine(BaselineRoot(), FileName(key, culture))), actual, comparisonName)
                Return
        End Select

        Dim successorPath As String = IO.Path.Combine(RegressionWorkflowFixture.Root(), "BESHStat.Excel.Common.Tests", "TestData", "GeeWorkflow", successorFolder, FileName(key, culture))
        Assert.IsTrue(File.Exists(successorPath), "Required GEE successor reference is missing: " & successorPath)
        Dim expected = File.ReadAllLines(successorPath)
        Assert.AreEqual(expectedLength, expected.Length, key & " successor length")
        Assert.AreEqual(expected.Length, actual.Length, key)
        If Not successfulReport Then
            LinearBinomialRegressionFixture.AssertCapture(expected, actual, key)
            Return
        End If
        Dim comparable = DirectCast(actual.Clone(), String())
        CompareSuccessorNumericTail(expected, actual, comparable, key)
        ' Input identities/ordering, table structure, labels, working correlation,
        ' observed responses, weights and all other entries keep the original comparator.
        LinearBinomialRegressionFixture.AssertCapture(expected, comparable, key)
    End Sub

    Private Shared Sub CompareSuccessorNumericTail(expected() As String, actual() As String, comparable() As String, key As String)
        Dim index As Integer = Array.IndexOf(expected, "COVARIANCE|Robust")
        Assert.IsTrue(index >= 5, key & " covariance section missing")
        Assert.AreEqual(index, Array.LastIndexOf(expected, "COVARIANCE|Robust"), key & " duplicate covariance marker")
        For Each name In {"Robust", "Naive", "Bias Reduced"}
            AssertExpectedMarker(expected, actual, index, "COVARIANCE|" & name, key)
            index = CompareSuccessorMatrix(expected, actual, comparable, index + 1, key, True)
        Next
        AssertExpectedMarker(expected, actual, index, "WORKING_CORRELATION", key)
        ' Independence working matrices remain exact. For reviewed Exchangeable,
        ' positional Autoregressive, Toeplitz and Unstructured successors, association is estimated
        ' numerically; use the same scalar tolerance and exact matrix dimensions.
        Dim compareWorkingNumerically As Boolean = key.StartsWith("Gaussian|Identity|Exchangable|", StringComparison.Ordinal) OrElse
                                                   key.StartsWith("Gaussian|Identity|Autoregressive|", StringComparison.Ordinal) OrElse
                                                   key.StartsWith("Gaussian|Identity|Toeplitz|", StringComparison.Ordinal) OrElse
                                                   key.StartsWith("Gaussian|Identity|Unstructured|", StringComparison.Ordinal)
        index = CompareSuccessorMatrix(expected, actual, comparable, index + 1, key, compareWorkingNumerically)
        Assert.AreEqual(expected.Length - 3, index, key & " observed/linear/weights tail length")
        Assert.IsTrue(expected(index).StartsWith("OBSERVED|", StringComparison.Ordinal), key & " observed prefix")
        Assert.IsTrue(expected(index + 2).StartsWith("WEIGHTS|", StringComparison.Ordinal), key & " weights prefix")
        Dim observations As Integer = expected(index).Substring("OBSERVED|".Length).Split(","c).Length
        Assert.IsTrue(expected(2).StartsWith("IDS|", StringComparison.Ordinal), key & " IDs prefix")
        Assert.AreEqual(expected(2).Substring("IDS|".Length).Split(","c).Length, observations, key & " observation count")
        Assert.AreEqual(observations, expected(index + 2).Substring("WEIGHTS|".Length).Split(","c).Length, key & " weight count")
        CompareSuccessorNumericalLine(expected, actual, comparable, index + 1, "LINEAR|", observations, key)
    End Sub

    Private Shared Sub AssertExpectedMarker(expected() As String, actual() As String, index As Integer, marker As String, key As String)
        Assert.IsTrue(index >= 0 AndAlso index < expected.Length, key & " marker position: " & marker)
        Assert.AreEqual(marker, expected(index), key & " expected section marker")
        Assert.AreEqual(marker, actual(index), key & " actual section marker")
    End Sub

    ' Returns the first position after the matrix. Shape and availability are exact;
    ' only the elected numeric rows use the existing scalar tolerance elementwise.
    Private Shared Function CompareSuccessorMatrix(expected() As String, actual() As String, comparable() As String, index As Integer, key As String, compareNumerically As Boolean) As Integer
        Assert.IsTrue(index >= 0 AndAlso index < expected.Length, key & " matrix descriptor position")
        Assert.AreEqual(expected(index), actual(index), key & " matrix descriptor at " & index)
        If String.Equals(expected(index), "NOT_AVAILABLE", StringComparison.Ordinal) Then Return index + 1
        Dim shape = expected(index).Split("|"c)
        Dim rows As Integer, columns As Integer
        Assert.AreEqual(3, shape.Length, key & " matrix descriptor fields")
        Assert.AreEqual("AXIS", shape(0), key & " matrix descriptor prefix")
        Assert.IsTrue(Integer.TryParse(shape(1), NumberStyles.None, CultureInfo.InvariantCulture, rows), key & " matrix row count")
        Assert.IsTrue(Integer.TryParse(shape(2), NumberStyles.None, CultureInfo.InvariantCulture, columns), key & " matrix column count")
        Assert.IsTrue(rows > 0 AndAlso rows = columns AndAlso rows < expected.Length - index, key & " square matrix dimensions")
        If compareNumerically Then
            For row As Integer = 1 To rows
                CompareSuccessorNumericalLine(expected, actual, comparable, index + row, String.Empty, columns, key)
            Next
End If
        Return index + rows + 1
    End Function

    Private Shared Sub CompareSuccessorNumericalLine(expected() As String, actual() As String, comparable() As String, index As Integer, prefix As String, count As Integer, key As String)
        Assert.IsTrue(expected(index).StartsWith(prefix, StringComparison.Ordinal), key & " expected vector prefix")
        Assert.IsTrue(actual(index).StartsWith(prefix, StringComparison.Ordinal), key & " actual vector prefix")
        Dim expectedParts = expected(index).Substring(prefix.Length).Split(","c)
        Dim actualParts = actual(index).Substring(prefix.Length).Split(","c)
        Assert.AreEqual(count, expectedParts.Length, key & " expected vector length")
        Assert.AreEqual(count, actualParts.Length, key & " actual vector length")
        For j As Integer = 0 To count - 1
            Dim e As Double, a As Double
            Assert.IsTrue(Double.TryParse(expectedParts(j), NumberStyles.Float, CultureInfo.InvariantCulture, e), $"{key} cell {index} element {j} expected")
            Assert.IsTrue(Double.TryParse(actualParts(j), NumberStyles.Float, CultureInfo.InvariantCulture, a), $"{key} cell {index} element {j} actual")
            Assert.IsFalse(Double.IsNaN(e) OrElse Double.IsInfinity(e) OrElse Double.IsNaN(a) OrElse Double.IsInfinity(a), $"{key} cell {index} element {j} finite")
            Assert.AreEqual(e, a, Math.Max(0.000000001R, Math.Abs(e) * 0.000000001R), $"{key} cell {index} element {j}")
        Next
        ' Mark the line comparable only after checking every ordered numeric element.
        comparable(index) = expected(index)
    End Sub

    Public Shared Function BaselineRoot() As String
        Return Path.Combine(RegressionWorkflowFixture.Root(), "evidence", "04A12", "baselines")
    End Function
End Class

<TestClass>
Public Class GeeWorkflowBaselines
    <DataTestMethod><DynamicData(NameOf(GeeWorkflowFixture.Cases), GetType(GeeWorkflowFixture), DynamicDataSourceType.Method)>
    Public Sub FrozenCoreImportFitTablesAndAllVectors(key As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            For Each culture In {"", "sk-SK"}
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
                Dim lines = GeeWorkflowFixture.Execute(key), path = IO.Path.Combine(GeeWorkflowFixture.BaselineRoot(), GeeWorkflowFixture.FileName(key, culture))
                If Environment.GetEnvironmentVariable("BESHSTAT_04A12_CAPTURE") = "PRECHANGE-90d990c" Then
                    Directory.CreateDirectory(GeeWorkflowFixture.BaselineRoot())
                    Using stream As New FileStream(path, FileMode.CreateNew)
                        Using writer As New StreamWriter(stream, New UTF8Encoding(False)) With {.NewLine = ChrW(10)}
                            For Each line In lines : writer.WriteLine(line) : Next
                        End Using
                    End Using
                End If
                GeeWorkflowFixture.AssertExpectedCapture(lines, key, culture)
            Next
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub
End Class
