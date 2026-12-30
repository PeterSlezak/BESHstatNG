Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

Friend NotInheritable Partial Class AncovaReport
    Private ReadOnly model As AncovaModel
    Private ReadOnly input As AncovaInput
    Private ReadOnly options As AncovaOptions
    Private ReadOnly fit As LinearModelProjectionFit
    Private ReadOnly token As CancellationToken
    Private ReadOnly artifacts As New List(Of OutputArtifact)
    Private ReadOnly critical As Double
    Private ReadOnly twoWay As Boolean
    Private ReadOnly covariateNames As String()
    Private ReadOnly groups As (A As Integer, B As Integer)()
    Private auxiliaryBudget As Decimal
    Private ReadOnly availableFamilies As New HashSet(Of String)(StringComparer.Ordinal)
    Private includeResiduals As Boolean
    Private charts As AncovaOutput

    Private Function T(message As String, ParamArray values As Object()) As String
        Return input.Language.Text(message, values)
    End Function

    Friend Sub New(model As AncovaModel, token As CancellationToken)
        Me.model = model
        Me.token = token
        input = model.Input
        options = model.Options
        fit = model.Fit
        twoWay = options.Design <> AncovaDesign.OneWay
        critical = Distributions.T_Inv_2T(options.Alpha, fit.ResidualDf)
        covariateNames = options.Covariates.Select(Function(col) input.ColumnNames(col)).ToArray()
        auxiliaryBudget = model.ReportBudget
        groups = If(model.HasCellGrid,
            (From a In Enumerable.Range(0, input.A.Count)
             From b In Enumerable.Range(0, input.B.Count)
             Select (a, b)).ToArray(),
            input.Cells.Select(Function(cell) cell.Key).ToArray())
    End Sub

    Friend Function Build(validateOnly As Boolean) As OutputDocument
        Table("model", T("Analysis of Covariance (ANCOVA)"), {T("Model and sample"), T("Value")}, {
            New Object() {T("Source"), input.Source},
            New Object() {T("Design"), If(twoWay, If(options.Design = AncovaDesign.Crossed, T("Two-way crossed"), T("Two-way additive")), T("One-way"))},
            New Object() {T("Slopes"), If(options.Heterogeneous, T("Factor-dependent"), T("Common"))},
            New Object() {T("Formula"), model.Formula},
            New Object() {T("Selected observations"), input.SourceCount},
            New Object() {T("Retained observations"), input.Rows.Count},
            New Object() {T("Omitted observations"), input.Omissions.Count},
            New Object() {T("Design rank"), fit.Rank},
            New Object() {T("Residual df"), fit.ResidualDf},
            New Object() {"Alpha", options.Alpha},
            New Object() {T("Sums of squares"), T(options.SS.ToString())},
            New Object() {T("Term order"), String.Join(", ", model.SelectedTerms.Select(Function(t) t.Caption))}
        })
        For Each issue In input.Issues
            Warn(issue.Code, issue.Message)
        Next
        Table("reference", T("Covariate adjustment values"), {T("Covariate"), T("Reference"), T("Source"), T("Observed minimum"), T("Observed maximum")},
            covariateNames.Select(Function(name, i) New Object() {name, input.Reference(i),
            If(options.Reference(i).HasValue, T("Fixed value"), T("Pooled mean")),
            input.Rows.Min(Function(r) r.X(i)), input.Rows.Max(Function(r) r.X(i))}))
        Dim counts = groups.Select(Function(g) New Object() {input.A(g.A), input.B(g.B), input.Cells(g).Count()})
        If twoWay Then
            Table("counts", T("Retained counts by factor combination"), {input.ColumnNames(options.FactorA), input.ColumnNames(options.FactorB), "n"}, counts)
        Else
            Table("counts", T("Retained counts by factor level"), {input.ColumnNames(options.FactorA), "n"},
                counts.Select(Function(row) New Object() {row(0), row(2)}))
        End If
        Dim rangeCount = CLng(input.Cells.Count) * covariateNames.Length
        If model.HasCellGrid OrElse ReserveReport(rangeCount, CDec(rangeCount) * 320,
            "range-capacity", T("Observed covariate ranges by group")) Then
            Table("ranges", T("Observed covariate ranges by group"), {T("Group"), T("Covariate"), T("Minimum"), T("Maximum")},
                From g In groups Where input.Cells.Contains(g)
                From i In Enumerable.Range(0, covariateNames.Length)
                Select New Object() {GroupLabel(g.A, g.B), covariateNames(i), input.Cells(g).Min(Function(r) r.X(i)),
                    input.Cells(g).Max(Function(r) r.X(i))})
        End If
        If input.Omissions.Count > 0 Then Table("omissions", T("Omitted observations"), {T("Source row"), T("Row label"), T("Reason")}, input.Omissions)
        PlanComparisonFamilies()
        includeResiduals = (options.Output.HasFlag(AncovaOutput.Residuals) OrElse options.Output.HasFlag(AncovaOutput.ResidualChart)) AndAlso
            ReserveReport(input.Rows.Count, CDec(input.Rows.Count) * 400, "residual-capacity", T("Fitted responses and residuals"))
        PlanCharts()
        If validateOnly Then
            Table("feasibility", T("Slope check feasibility"), {T("Model"), T("Design rank"), T("Residual df"), T("Status")}, {
                New Object() {T("Common slopes"), model.CommonFit.Rank, model.CommonFit.ResidualDf, T("Estimable")},
                New Object() {T("Factor-dependent slopes"), If(model.VaryingFit Is Nothing, Nothing, CObj(model.VaryingFit.Rank)),
                    If(model.VaryingFit Is Nothing, Nothing, CObj(model.VaryingFit.ResidualDf)), If(model.SlopeUnavailable, T("Estimable"))}
            })
            Return New OutputDocument(artifacts)
        End If
        SlopesTest()
        Dim overall = Test(model.Projection.Increment({0}, Nothing, fit), fit.Rank - 1, fit)
        Dim rSquared As Object = If(fit.TotalSS > 0, CObj(1 - fit.SSE / fit.TotalSS), Nothing)
        Dim adjusted As Object = If(fit.TotalSS > 0, CObj(1 - fit.MSE / (fit.TotalSS / (input.Rows.Count - 1))), Nothing)
        Table("fit", T("Model fit"), {"n", T("Rank"), T("Residual df"), "SSE", "MSE", "RMSE", "R²", T("Adjusted R²"), T("Overall F"), "p"},
            {New Object() {input.Rows.Count, fit.Rank, fit.ResidualDf, fit.SSE, fit.MSE, Math.Sqrt(fit.MSE), rSquared, adjusted,
             overall(3), overall(4)}}, {10})
        Dim termRows As New List(Of Object())
        For Each term In model.SelectedTerms
            token.ThrowIfCancellationRequested()
            termRows.Add({term.Caption}.Cast(Of Object)().Concat(Test(model.TermSS(term), term.Columns.Length, fit)).ToArray())
        Next
        termRows.Add({T("Residuals"), fit.ResidualDf, fit.SSE, fit.MSE, Nothing, Nothing, Nothing})
        Dim convention As String
        Select Case options.SS
            Case LinearModelSumOfSquares.TypeI
                convention = T("Sequential tests in the displayed term order.")
            Case LinearModelSumOfSquares.TypeII
                convention = T("Each term follows all other terms except its strict supersets.")
            Case Else
                convention = T("Partial tests with sum-to-zero contrasts. Factor tests use equal-level margins at the declared reference; covariate tests use marginal slopes.")
        End Select
        Table("terms", "ANCOVA " & T(options.SS.ToString()), {T("Term"), "df", "SS", "MS", "F", "p", T("Partial η²")},
            termRows, {6}, convention & T(" All tests use the selected fit's residual MSE."))
        If options.Design = AncovaDesign.Crossed Then Warn("ancova.interaction-interpretation",
            T("Interpret the included interaction using adjusted cell means and simple effects at the displayed reference."))
        Table("raw", T("Observed response by group"), {T("Group"), "n", T("Raw mean")},
            groups.Select(Function(g) New Object() {GroupLabel(g.A, g.B), input.Cells(g).Count(),
                If(input.Cells.Contains(g), CObj(AncovaInput.Mean(input.Cells(g).Select(Function(row) row.Y))), Nothing)}))
        Dim grid As GridPoint() = Nothing
        If model.HasCellGrid Then
            grid = groups.Select(Function(g) New GridPoint(GroupLabel(g.A, g.B), model.Grid(g.A, g.B))).ToArray()
            Means(grid)
            If options.Heterogeneous Then Slopes()
        End If
        If options.Output.HasFlag(AncovaOutput.JohnsonNeyman) Then JohnsonNeyman()
        If options.Output.HasFlag(AncovaOutput.Coefficients) Then Coefficients()
        Dim residuals As Double() = Nothing
        If includeResiduals Then
            residuals = fit.Residuals()
            Table("residuals", T("Fitted responses and residuals"), {T("Source row"), T("Row label"), T("Observed"), T("Fitted"), T("Residual")},
                input.Rows.Select(Function(r, i) New Object() {r.Row, r.Label, r.Y, r.Y - residuals(i), residuals(i)}))
        End If
        AppendCharts(grid, residuals)
        Return New OutputDocument(artifacts)
    End Function

    Private Sub SlopesTest()
        Dim larger = model.VaryingFit
        Dim row As Object() = {T("Common vs factor-dependent"), model.CommonFit.Rank,
            If(larger Is Nothing, Nothing, CObj(larger.Rank)), model.CommonFit.SSE,
            If(larger Is Nothing, Nothing, CObj(larger.SSE)), Nothing, Nothing, Nothing, Nothing}
        Dim explanation = If(options.Design = AncovaDesign.Additive,
            T("Tests additive slope modifications. Choose the crossed design for the full cell-specific check."),
            T("Tests the joint contribution of the slope interactions."))
        If larger IsNot Nothing Then
            Dim q = larger.Rank - model.CommonFit.Rank
            Dim ss = model.Projection.Increment(Enumerable.Range(0, model.CommonFit.Rank).ToArray(), Nothing, larger)
            Dim values = Test(ss, q, larger)
            row(5) = q
            row(6) = larger.ResidualDf
            row(7) = values(3)
            row(8) = values(4)
            If Not larger.HasErrorVariance Then Warn("ancova.slope-variance", T("The larger model has no resolvable residual variance for the joint slope test."))
            If Not options.Heterogeneous AndAlso TypeOf values(4) Is Double AndAlso CDbl(values(4)) <= options.Alpha Then
                Warn("ancova.nonparallel", T("The slope check suggests nonparallel slopes. The fitted model remains common slopes."))
            End If
        Else
            Warn("ancova.slope-unavailable", model.SlopeUnavailable)
        End If
        Table("slope-check", T("Joint slope homogeneity test"),
            {T("Comparison"), T("Common rank"), T("Larger rank"), T("Common SSE"), T("Larger SSE"), T("Numerator df"), T("Larger residual df"), "F", "p"},
            {row}, {9}, explanation & T(" The larger model supplies the residual MSE. Non-rejection does not establish parallel slopes."))
        If larger IsNot Nothing AndAlso Not options.Heterogeneous AndAlso larger.HasErrorVariance Then
            Dim rows As New List(Of Object())
            For Each term In model.Terms.Where(Function(t) t.Columns(0) >= model.CommonWidth)
                Dim ss = larger.HypothesisSumOfSquares(term.Columns.Select(Function(col) AncovaModel.Unit(larger.Rank, col)).ToArray())
                rows.Add({term.Caption}.Cast(Of Object)().Concat(Test(ss, term.Columns.Length, larger)).ToArray())
            Next
            Table("slope-terms", T("Partial slope terms in the larger model"), {T("Term"), "df", "SS", "MS", "F", "p", T("Partial η²")}, rows, {6})
        End If
    End Sub

    Private Sub Means(grid As GridPoint())
        Dim aFamily = Enumerable.Range(0, input.A.Count).Select(
            Function(a) Average(input.A(a), grid.Skip(a * input.B.Count).Take(input.B.Count))).ToArray()
        If twoWay Then MeansTable("cell-means", T("Adjusted cell means"), grid)
        MeansTable("a-means", If(twoWay, T("Adjusted A margins (equal weight across B)"), T("Adjusted means")), aFamily)
        Dim bFamily As GridPoint() = Nothing
        If twoWay Then
            bFamily = Enumerable.Range(0, input.B.Count).Select(
                Function(b) Average(input.B(b), grid.Where(Function(g, index) index Mod input.B.Count = b))).ToArray()
            MeansTable("b-means", T("Adjusted B margins (equal weight across A)"), bFamily)
        End If
        If options.Output.HasFlag(AncovaOutput.MarginalComparisons) Then
            Compare("a-pairs", T("A marginal means"), aFamily)
            If twoWay Then Compare("b-pairs", T("B marginal means"), bFamily)
        End If
        If options.Output.HasFlag(AncovaOutput.CellComparisons) Then Compare("cell-pairs", T("All adjusted cell means"), grid)
        If options.Output.HasFlag(AncovaOutput.SimpleComparisons) Then
            For b = 0 To input.B.Count - 1
                Dim level = b
                Dim slice = Enumerable.Range(0, input.A.Count).Select(Function(a) New GridPoint(input.A(a), model.Grid(a, level))).ToArray()
                SimpleEffect($"a-within-{b + 1}", T("A within B = ") & input.B(b), slice)
            Next
            For a = 0 To input.A.Count - 1
                Dim level = a
                Dim slice = Enumerable.Range(0, input.B.Count).Select(Function(b) New GridPoint(input.B(b), model.Grid(level, b))).ToArray()
                SimpleEffect($"b-within-{a + 1}", T("B within A = ") & input.A(a), slice)
            Next
        End If
    End Sub

    Private Sub SimpleEffect(id As String, label As String, slice As GridPoint())
        Dim contrasts = slice.Skip(1).Select(Function(g) AncovaModel.Difference(g.Vector, slice(0).Vector)).ToArray()
        Table(id, T("Simple effect: ") & label, {"df", "SS", "MS", "F", "p", T("Partial η²")},
            {Test(fit.HypothesisSumOfSquares(contrasts), contrasts.Length, fit)}, {5})
        Compare(id & "-pairs", label, slice)
    End Sub

    Private Sub Slopes()
        For x = 0 To covariateNames.Length - 1
            Dim index = x
            Dim slopes = groups.Select(Function(g) New GridPoint(GroupLabel(g.A, g.B), model.Slope(g.A, g.B, index))).ToArray()
            MeansTable($"slopes-{x + 1}", T("Estimated slopes for ") & covariateNames(x), slopes)
            If options.Output.HasFlag(AncovaOutput.SlopeComparisons) Then Compare($"slope-pairs-{x + 1}", T("Slopes for ") & covariateNames(x), slopes)
        Next
    End Sub

    Private Sub Coefficients()
        Dim rows As New List(Of Object()) From {Estimate(T("Intercept"), model.CoefficientContrast(0, Nothing), critical)}
        For Each term In model.SelectedTerms
            For i = 0 To term.Columns.Length - 1
                rows.Add(Estimate(term.Caption & If(term.Columns.Length > 1, $" ({i + 1})", ""), model.CoefficientContrast(term.Columns(i), term), critical))
            Next
        Next
        Table("coefficients", T("Coefficients (sum-to-zero coding)"), {T("Coefficient"), T("Estimate"), "SE", "df", T("Pointwise lower"), T("Pointwise upper")}, rows)
    End Sub

    Private Sub MeansTable(id As String, title As String, grid As GridPoint())
        Table(id, title, {T("Level"), T("Estimate"), "SE", "df", T("Pointwise lower"), T("Pointwise upper")},
            grid.Select(Function(g) Estimate(g.Label, g.Vector, critical)),
            note:=T("Pointwise confidence level: {0}.", (1 - options.Alpha).ToString("P2", CultureInfo.InvariantCulture)))
    End Sub

    Private Function Estimate(label As String, vector As Double(), t As Double) As Object()
        Dim value = fit.Estimate(vector)
        If Not fit.HasErrorVariance Then Return {label, value, Nothing, fit.ResidualDf, Nothing, Nothing}
        Dim se = Math.Sqrt(fit.Covariance(vector, vector))
        Return {label, value, se, fit.ResidualDf, value - t * se, value + t * se}
    End Function

    Private Sub Compare(id As String, family As String, points As GridPoint())
        If Not availableFamilies.Contains(id) Then Return
        Dim count = PairCount(points.Length)
        Dim comparisonCritical = If(options.Adjustment = AncovaAdjustment.Bonferroni,
            Distributions.T_Inv_2T(options.Alpha / count, fit.ResidualDf), critical)
        Dim rows As New List(Of Object())
        For i = 0 To points.Length - 2
            For j = i + 1 To points.Length - 1
                token.ThrowIfCancellationRequested()
                Dim difference = AncovaModel.Difference(points(j).Vector, points(i).Vector)
                Dim values = Estimate(points(j).Label & " − " & points(i).Label, difference, comparisonCritical)
                Dim stat As Double? = Nothing, p As Double? = Nothing
                If TypeOf values(2) Is Double AndAlso CDbl(values(2)) > 0 AndAlso AncovaInput.Finite(CDbl(values(2))) Then
                    Dim statistic = CDbl(values(1)) / CDbl(values(2))
                    If AncovaInput.Finite(statistic) Then
                        Dim probability = 2 * Distributions.T_RT(Math.Abs(statistic), fit.ResidualDf)
                        stat = statistic
                        If AncovaInput.Finite(probability) Then p = probability
                    End If
                End If
                rows.Add({points(j).Label, points(i).Label, values(1), values(2), values(3), stat, p,
                          Nothing, values(4), values(5), T("Unavailable")})
            Next
        Next
        If rows.All(Function(row) TypeOf row(6) Is Double) Then
            Dim ordered = rows.OrderBy(Function(row) CDbl(row(6))).ToArray()
            Dim running = 0.0
            For i = 0 To ordered.Length - 1
                Dim p = CDbl(ordered(i)(6))
                Dim factor = If(options.Adjustment = AncovaAdjustment.Holm, count - i,
                    If(options.Adjustment = AncovaAdjustment.Bonferroni, count, 1))
                running = Math.Min(1, Math.Max(running, p * factor))
                ordered(i)(7) = Probability(running)
                ordered(i)(10) = If(running <= options.Alpha, T("Reject"), T("Do not reject"))
            Next
        End If
        For Each row In rows
            If TypeOf row(6) Is Double Then row(6) = Probability(CDbl(row(6)))
        Next
        Dim simultaneous = options.Adjustment = AncovaAdjustment.Bonferroni
        Table(id, T("Pairwise differences: ") & family,
            {T("From"), T("Subtract"), T("Difference"), "SE", "df", "t", T("Raw p"), T("Adjusted p"), If(simultaneous, T("Simultaneous Bonferroni lower"), T("Pointwise lower")),
                If(simultaneous, T("Simultaneous Bonferroni upper"), T("Pointwise upper")), T("Decision")},
            rows, {7, 8}, T("Family: {0}. Comparisons: {1}. Adjustment: {2}. Alpha: {3}.", family, count, T(options.Adjustment.ToString()), options.Alpha.ToString("R", CultureInfo.InvariantCulture)))
    End Sub

    Private Sub PlanComparisonFamilies()
        If Not model.HasCellGrid Then Return
        If options.Output.HasFlag(AncovaOutput.MarginalComparisons) Then
            PlanFamily("a-pairs", T("A marginal means"), input.A.Count)
            If twoWay Then PlanFamily("b-pairs", T("B marginal means"), input.B.Count)
        End If
        If options.Output.HasFlag(AncovaOutput.CellComparisons) Then PlanFamily("cell-pairs", T("All adjusted cell means"), groups.Length)
        If options.Output.HasFlag(AncovaOutput.SimpleComparisons) Then
            For b = 0 To input.B.Count - 1
                PlanFamily($"a-within-{b + 1}-pairs", T("A within B = ") & input.B(b), input.A.Count)
            Next
            For a = 0 To input.A.Count - 1
                PlanFamily($"b-within-{a + 1}-pairs", T("B within A = ") & input.A(a), input.B.Count)
            Next
        End If
        If options.Heterogeneous AndAlso options.Output.HasFlag(AncovaOutput.SlopeComparisons) Then
            For x = 0 To covariateNames.Length - 1
                PlanFamily($"slope-pairs-{x + 1}", T("Slopes for ") & covariateNames(x), groups.Length)
            Next
        End If
    End Sub

    Private Sub PlanFamily(id As String, label As String, levels As Integer)
        Dim count = PairCount(levels)
        If count > 0 AndAlso ReserveReport(count, AncovaCapacity.ComparisonBytes(count),
            "comparison-capacity", T("{0} ({1} comparisons)", label, count)) Then availableFamilies.Add(id)
    End Sub

    Private Shared Function PairCount(levels As Integer) As Long
        Return CLng(levels) * (levels - 1) \ 2
    End Function

    Private Function ReserveReport(rows As Long, bytes As Decimal, code As String, label As String) As Boolean
        If rows > SpreadsheetRangeAddress.ExcelMaxRows - 3 OrElse bytes > auxiliaryBudget Then
            Warn("ancova." & code, T("{0} is unavailable because the complete output exceeds the available report capacity.", label))
            Return False
        End If
        auxiliaryBudget -= bytes
        Return True
    End Function

    Private Function GroupLabel(a As Integer, b As Integer) As String
        Return If(twoWay, $"A{a + 1} {input.A(a)} | B{b + 1} {input.B(b)}", input.A(a))
    End Function

    Private Shared Function Average(label As String, points As IEnumerable(Of GridPoint)) As GridPoint
        Dim rows = points.ToArray()
        Return New GridPoint(label, rows(0).Vector.Select(Function(v, i) rows.Average(Function(row) row.Vector(i))).ToArray())
    End Function

    Private Function Test(ss As Double, df As Integer, denominator As LinearModelProjectionFit) As Object()
        Dim ms = ss / df
        Dim f As Object = Nothing, p As Object = Nothing
        If denominator.HasErrorVariance Then
            Dim statistic = ms / denominator.MSE
            f = FiniteValue(statistic)
            If statistic >= 0 Then p = Probability(Distributions.F_RT(statistic, df, denominator.ResidualDf))
        End If
        Dim eta = If(ss > 0, CObj(1 / (1 + denominator.SSE / ss)), If(denominator.SSE > 0, CObj(0.0), Nothing))
        Return {df, FiniteValue(ss), FiniteValue(ms), f, p, eta}
    End Function

    Private Function Probability(p As Double) As Object
        If p >= 0 AndAlso p < WorksheetOutputPrefix.MinimumExcelProbability Then Return T("Below worksheet numeric range")
        Return FiniteValue(p)
    End Function

    Private Shared Function FiniteValue(value As Double) As Object
        Return If(AncovaInput.Finite(value), CObj(value), Nothing)
    End Function

    Private Sub Table(id As String, title As String, headers As String(), rows As IEnumerable(Of Object()),
                      Optional pColumns As Integer() = Nothing, Optional note As String = Nothing)
        Dim materialized = rows.ToArray()
        Dim cells(materialized.Length - 1, headers.Length - 1) As Object
        For row = 0 To materialized.Length - 1
            token.ThrowIfCancellationRequested()
            For col = 0 To headers.Length - 1
                Dim item = materialized(row)(col)
                cells(row, col) = If(TypeOf item Is Double, FiniteValue(CDbl(item)), item)
            Next
        Next
        Dim result As New ResultTable
        result.AddTitle(title)
        result.AddHeaderTopRow(headers)
        result.SetBody(cells)
        If note IsNot Nothing Then result.AddFootnote(note)
        For Each col In If(pColumns, Array.Empty(Of Integer)())
            result.AddPvalueToFormat(col)
        Next
        artifacts.Add(OutputTableArtifact.FromTable("table-ancova-" & id, result, title))
    End Sub

    Private Sub Warn(code As String, message As String)
        artifacts.Add(New OutputDiagnosticArtifact($"ancova-warning-{artifacts.Count}", OutputDiagnosticSeverity.Warning, code, message))
    End Sub

    Private NotInheritable Class GridPoint
        Friend Sub New(label As String, vector As Double())
            Me.Label = label
            Me.Vector = vector
        End Sub
        Friend ReadOnly Label As String
        Friend ReadOnly Vector As Double()
    End Class
End Class
