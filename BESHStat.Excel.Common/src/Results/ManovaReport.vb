Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

Friend NotInheritable Partial Class ManovaReport
    Private ReadOnly input As ManovaInput
    Private ReadOnly fit As ManovaFit
    Private ReadOnly options As ManovaOptions
    Private ReadOnly planned As ManovaContrast()
    Private ReadOnly token As CancellationToken
    Private ReadOnly artifacts As New List(Of OutputArtifact)
    Private ReadOnly names As String()
    Private ReadOnly bCount As Integer
    Private ReadOnly cellCounts As Integer()
    Private ReadOnly critical As Double

    Friend Sub New(input As ManovaInput, fit As ManovaFit, options As ManovaOptions, planned As ManovaContrast(), token As CancellationToken)
        Me.input = input
        Me.fit = fit
        Me.options = options
        Me.planned = planned
        Me.token = token
        names = options.Responses.Select(Function(col) input.ColumnNames(col)).ToArray()
        bCount = input.B.Count
        cellCounts = input.Counts
        critical = If(fit Is Nothing, Double.NaN, Distributions.T_Inv_2T(options.Alpha, input.ResidualDf))
    End Sub

    Private Function T(en As String, sk As String) As String
        Return If(options.Culture.StartsWith("sk", StringComparison.OrdinalIgnoreCase), sk, en)
    End Function

    Friend Function Build() As OutputDocument
        Dim effects = If(fit Is Nothing, Array.Empty(Of ManovaEffect)(), fit.Effects(options.SS, options.Repeated, token).ToArray())
        If fit IsNot Nothing Then
            EffectTable("primary", T("Primary omnibus tests", "Primárne omnibusové testy"), effects, True)
        End If
        Dim formula = If(bCount > 1, If(options.Design = ManovaDesign.Crossed, "A + B + A×B", "A + B"), "A")
        Dim order = If(input.Counts.Min() = input.Counts.Max(), T("Balanced", "Vyvážené"), T("Unequal sizes", "Nerovnaké veľkosti"))
        Table("model", T("MANOVA model and sample", "Model a vzorka MANOVA"), {T("Item", "Položka"), T("Value", "Hodnota")}, {
            New Object() {T("Source", "Zdroj"), input.Source},
            New Object() {T("Mode", "Režim"), If(options.Repeated, T("Repeated columns", "Opakované merania v stĺpcoch"), T("Multivariate responses", "Viacrozmerné odozvy"))},
            New Object() {T("Formula", "Vzorec"), "Y ~ " & formula},
            New Object() {T("Factor A", "Faktor A"), input.ColumnNames(options.FactorA)},
            New Object() {T("Factor B", "Faktor B"), If(bCount > 1, input.ColumnNames(options.FactorB), Nothing)},
            New Object() {T("Selected rows", "Vybraté riadky"), input.SourceCount},
            New Object() {T("Admitted rows", "Zahrnuté riadky"), input.Rows.Count},
            New Object() {T("Excluded rows", "Vynechané riadky"), input.Omissions.Count},
            New Object() {T("Design rank", "Hodnosť návrhu"), input.Rows.Count - input.ResidualDf},
            New Object() {T("Residual df", "Reziduálne stupne voľnosti"), input.ResidualDf},
            New Object() {T("Response order", "Poradie odoziev"), String.Join(", ", names)},
            New Object() {T("Cell balance", "Vyváženosť kombinácií"), order},
            New Object() {T("Hypothesis", "Hypotéza"), options.SS.ToString().Replace("Type", "Type ")},
            New Object() {T("Marginal mean weights", "Váhy marginálnych priemerov"),
                         If(options.Output.HasFlag(ManovaOutput.ObservedMargins), T("Observed cell proportions", "Pozorované podiely"),
                         T("Equal levels", "Rovnaké váhy úrovní"))},
            New Object() {T("Primary criterion", "Primárne kritérium"), CriterionName(options.Primary)},
            New Object() {"α", options.Alpha}
        }, note:=T("Type I tests enter A, then B, then the interaction. Type II tests main effects in the additive numerator. Type III tests equal-weight means and interaction contrasts. All use the full model error.",
                    "Pri type I vstupuje A, potom B a interakcia. Typ II testuje hlavné efekty v aditívnom modeli. Typ III testuje rovnako vážené priemery a kontrasty interakcie. Všetky používajú chybu úplného modelu."))
        Table("counts", T("Admitted cell counts", "Počty zahrnutých pozorovaní"), {T("Cell", "Kombinácia"), "n"},
              input.FactorKeys.Select(Function(key, i) New Object() {key, cellCounts(i)}))
        For Each issue In input.Issues
            Warn(issue.Code, issue.Message)
        Next
        If input.Omissions.Count > 0 Then Table("omissions", T("Excluded observations", "Vynechané pozorovania"),
            {T("Source row", "Riadok hárka"), T("Label", "Označenie"), T("Reason", "Dôvod")}, input.Omissions)
        If fit Is Nothing Then
            PlannedContrasts()
            Return New OutputDocument(artifacts)
        End If
        EffectTable("omnibus", T("Four omnibus criteria", "Štyri omnibusové kritériá"), effects, False)
        Table("roots", T("Generalized roots", "Zovšeobecnené vlastné čísla"),
            {T("Effect", "Efekt"), T("Coordinate", "Súradnica"), "λ", "λ / (1 + λ)"},
            effects.SelectMany(Function(effect) effect.Roots.Select(Function(root, i) New Object() {EffectName(effect.Key), i + 1, root, root / (1 + root)})))
        For Each effect In effects
            If effect.Qualification IsNot Nothing Then Warn("manova." & effect.Qualification, EffectName(effect.Key) & " · " &
                T("Joint inference unavailable. Check residual rank and response collinearity.",
                  "Spoločný test nie je dostupný. Skontrolujte hodnosť rezíduí a kolinearitu odoziev."))
        Next
        If options.Design = ManovaDesign.Crossed Then Warn("manova.interaction", T(
            "Interpret the interaction and simple effects before reading marginal comparisons.",
            "Pred marginálnymi porovnaniami posúďte interakciu a jednoduché efekty."))
        If options.Repeated Then
            Table("occasion-transform", T("Adjacent occasion differences", "Rozdiely susedných meraní"),
                {T("Coordinate", "Súradnica"), T("Positive weight", "Kladná váha"), T("Negative weight", "Záporná váha")},
                Enumerable.Range(1, names.Length - 1).Select(Function(i) New Object() {i, names(i) & " (+1)", names(i - 1) & " (−1)"}),
                note:=T("Between-subject tests use subject averages. Occasion tests use differences and equal-weight fitted margins.",
                        "Medzisubjektové testy používajú priemery subjektov. Testy merania používajú rozdiely a rovnako vážené marginálne priemery."))
        End If
        If options.Output.HasFlag(ManovaOutput.ResponseTests) Then ResponseTests(effects)
        FollowUps()
        Means()
        If options.Output.HasFlag(ManovaOutput.Covariance) Then Matrices(effects)
        If options.Output.HasFlag(ManovaOutput.SourceRows) Then SourceRows()
        If (options.Output And (ManovaOutput.Diagnostics Or ManovaOutput.DiagnosticCharts)) <> 0 Then Diagnostics()
        If options.Output.HasFlag(ManovaOutput.MeanCharts) Then MeansCharts()
        If options.Output.HasFlag(ManovaOutput.CanonicalChart) OrElse options.Output.HasFlag(ManovaOutput.HypothesisErrorChart) Then
            EffectCharts(effects)
        End If
        Return New OutputDocument(artifacts)
    End Function

    Private Sub EffectTable(id As String, caption As String, effects As IEnumerable(Of ManovaEffect), primary As Boolean)
        Dim rows As New List(Of Object())
        For Each effect In effects
            Dim tests = effect.Criteria.Where(Function(item) Not primary OrElse item.Criterion = options.Primary).ToArray()
            If tests.Length = 0 Then
                rows.Add({EffectName(effect.Key), Nothing, input.Rows.Count, effect.Rank, Nothing, Nothing, Nothing,
                         Nothing, Nothing, Nothing, effect.Qualification})
            End If
            For Each criterionResult As ManovaCriterionResult In tests
                rows.Add({EffectName(effect.Key), CriterionName(criterionResult.Criterion), input.Rows.Count, effect.Rank,
                          criterionResult.Statistic, criterionResult.F, criterionResult.Df1, criterionResult.Df2, Probability(criterionResult.P), criterionResult.PartialEtaSquared,
                          If(criterionResult.IsBound, T("F upper bound / p lower bound", "Horná hranica F / dolná hranica p"), Decision(criterionResult.P))})
            Next
        Next
        Table(id, caption, {T("Effect", "Efekt"), T("Criterion", "Kritérium"), "n", "q",
              T("Statistic", "Štatistika"), "F", "df1", "df2", "p", "η²(F)", T("Decision", "Rozhodnutie")}, rows, {9},
              T("F approximations follow R summary.manova. For one response coordinate use the scalar F. η²(F) is an F-derived summary.",
                "Aproximácie F vychádzajú zo summary.manova v R. Pre jednu súradnicu sa používa skalárne F. η²(F) je odvodené z F."))
    End Sub

    Private Shared Function CriterionName(criterion As ManovaCriterion) As String
        Select Case criterion
            Case ManovaCriterion.Pillai
                Return "Pillai"
            Case ManovaCriterion.Wilks
                Return "Wilks"
            Case ManovaCriterion.HotellingLawley
                Return "Hotelling–Lawley"
            Case Else
                Return "Roy θ"
        End Select
    End Function

    Private Function EffectName(key As String) As String
        Return key.Replace("A:B", "A×B").Replace("Occasion", T("Occasion", "Meranie")).Replace("Average:", T("Subject average · ", "Priemer subjektu · "))
    End Function

    Private Sub ResponseTests(effects As IEnumerable(Of ManovaEffect))
        Dim rows As New List(Of Object())
        For Each effect In effects
            Dim p = effect.Hypothesis.GetLength(0)
            Dim group(p - 1)() As Object
            Dim raw(p - 1) As Double
            For j = 0 To p - 1
                Dim h = effect.Hypothesis(j, j), e = effect.ErrorSscp(j, j)
                Dim ms = h / effect.Rank
                Dim f = If(e > 0, ms / (e / fit.ResidualDf), Double.NaN)
                raw(j) = If(AncovaInput.Finite(f), Distributions.F_RT(f, effect.Rank, fit.ResidualDf), Double.NaN)
                Dim response = If(Not options.Repeated, names(j), If(effect.Key.StartsWith("Average:", StringComparison.Ordinal),
                    T("Subject average", "Priemer subjektu"), names(Math.Min(j + 1, names.Length - 1)) & " − " & names(j)))
                group(j) = {EffectName(effect.Key), response, h, effect.Rank, ms, f, Probability(raw(j)), Nothing,
                    If(h + e > 0, h / (h + e), Double.NaN), Nothing}
            Next
            Dim adjusted = ManovaFit.Adjust(raw, options.Adjustment)
            For j = 0 To p - 1
                group(j)(7) = Probability(adjusted(j))
                group(j)(9) = Decision(adjusted(j))
                rows.Add(group(j))
            Next
        Next
        Table("response-tests", T("Response-wise ANOVAs", "ANOVA pre jednotlivé odozvy"),
            {T("Effect", "Efekt"), T("Response", "Odozva"), "SS", "df", "MS", "F", "p", "p (" & options.Adjustment.ToString() & ")",
             "η²", T("Decision", "Rozhodnutie")}, rows, {7, 8}, T("One response family per effect.", "Jedna rodina odoziev pre každý efekt."))
    End Sub

    Private Sub Means()
        Dim raw As New List(Of Object()), estimates As New List(Of Object()), margins As New List(Of Object())
        For i = 0 To cellCounts.Length - 1
            Dim estimate = fit.Estimate(fit.CellWeights(i))
            Dim ss = fit.CellWithinSscp(i)
            For j = 0 To names.Length - 1
                raw.Add({input.FactorKeys(i), names(j), cellCounts(i), fit.RawMean(i, j),
                         If(cellCounts(i) > 1, Math.Sqrt(ss(j, j) / (cellCounts(i) - 1)), Double.NaN)})
                estimates.Add(MeanRow(input.FactorKeys(i), names(j), estimate, j))
            Next
        Next
        Table("raw", T("Observed cell summaries", "Pozorované súhrny kombinácií"), {T("Cell", "Kombinácia"), T("Response", "Odozva"),
              "n", T("Raw mean", "Pozorovaný priemer"), "SD"}, raw)
        Dim header = {T("Group", "Skupina"), T("Response", "Odozva"), T("Fitted mean", "Vyrovnaný priemer"),
            "SE", T("Pointwise lower", "Bodová dolná hranica"), T("Pointwise upper", "Bodová horná hranica")}
        Table("means", T("Fitted cell means", "Vyrovnané priemery kombinácií"), header, estimates)
        If bCount < 2 Then Return
        For Each factorA In {True, False}
            Dim levels = If(factorA, input.A, input.B)
            For i = 0 To levels.Count - 1
                Dim estimate = fit.Estimate(fit.MarginalWeights(factorA, i, options.Output.HasFlag(ManovaOutput.ObservedMargins)))
                For j = 0 To names.Length - 1
                    margins.Add(MeanRow(If(factorA, "A · ", "B · ") & levels(i), names(j), estimate, j))
                Next
            Next
        Next
        Table("margins", T("Fitted marginal means", "Vyrovnané marginálne priemery"), header, margins)
    End Sub

    Private Function MeanRow(label As String, response As String, mean As ManovaMean, j As Integer) As Object()
        Return {label, response, mean.Estimate(j), mean.StandardError(j),
                mean.Estimate(j) - critical * mean.StandardError(j), mean.Estimate(j) + critical * mean.StandardError(j)}
    End Function

    Private Sub Matrices(effects As IEnumerable(Of ManovaEffect))
        MatrixTable("total", "T", fit.TotalSscp, names)
        MatrixTable("error", "E", fit.ErrorSscp, names)
        MatrixTable("model-sscp", T("Fitted model SSCP", "SSCP vyrovnaného modelu"), fit.FittedSscp, names)
        MatrixTable("residual-covariance", T("Residual covariance", "Reziduálna kovariancia"), Divide(fit.ErrorSscp, fit.ResidualDf), names)
        MatrixTable("total-covariance", T("Total covariance", "Celková kovariancia"), Divide(fit.TotalSscp, fit.SampleSize - 1), names)
        Dim total = fit.TotalSscp
        Dim correlation(names.Length - 1, names.Length - 1) As Double
        For i = 0 To names.Length - 1
            For j = 0 To names.Length - 1
                correlation(i, j) = If(total(i, i) > 0 AndAlso total(j, j) > 0,
                    total(i, j) / Math.Sqrt(total(i, i)) / Math.Sqrt(total(j, j)), Double.NaN)
            Next
        Next
        MatrixTable("total-correlation", T("Total correlation", "Celková korelácia"), correlation, names)
        MatrixTable("pooled-cells", T("Pooled within-cell covariance", "Spoločná kovariancia v kombináciách"),
                    Divide(fit.WithinCellSscp, fit.SampleSize - cellCounts.Count(Function(n) n > 0)), names)
        For i = 0 To cellCounts.Length - 1
            MatrixTable("cell-cov-" & i.ToString(CultureInfo.InvariantCulture), input.FactorKeys(i) & " · " &
                        T("Covariance", "Kovariancia"), Divide(fit.CellWithinSscp(i), cellCounts(i) - 1), names)
        Next
        For Each effect In effects
            Dim coordinates = names
            If options.Repeated Then
                coordinates = If(effect.Key.StartsWith("Average:", StringComparison.Ordinal),
                    {T("Subject average", "Priemer subjektu")}, names.Skip(1).Select(Function(name, i) name & " − " & names(i)).ToArray())
            End If
            Dim id = effect.Key.Replace(":", "-").ToLowerInvariant()
            MatrixTable("h-" & id, "H · " & EffectName(effect.Key), effect.Hypothesis, coordinates)
            If options.Repeated Then MatrixTable("e-" & id, "E · " & EffectName(effect.Key), effect.ErrorSscp, coordinates)
        Next
    End Sub

    Private Shared Function Divide(matrix As Double(,), divisor As Integer) As Double(,)
        Dim result(matrix.GetUpperBound(0), matrix.GetUpperBound(1)) As Double
        For i = 0 To result.GetUpperBound(0)
            For j = 0 To result.GetUpperBound(1)
                result(i, j) = If(divisor > 0, matrix(i, j) / divisor, Double.NaN)
            Next
        Next
        Return result
    End Function

    Private Sub MatrixTable(id As String, caption As String, matrix As Double(,), labels As String())
        Dim rows As New List(Of Object())
        For i = 0 To labels.Length - 1
            Dim row(labels.Length) As Object
            row(0) = labels(i)
            For j = 0 To labels.Length - 1
                row(j + 1) = matrix(i, j)
            Next
            rows.Add(row)
        Next
        Table(id, caption, {""}.Concat(labels).ToArray(), rows)
    End Sub

    Private Sub SourceRows()
        Dim rows As New List(Of Object())
        For i = 0 To input.Rows.Count - 1
            token.ThrowIfCancellationRequested()
            Dim row = input.Rows(i)
            For j = 0 To names.Length - 1
                rows.Add({row.Row, row.Label, input.FactorKeys(row.A * bCount + row.B), names(j), row.Values(j),
                          fit.FittedValue(i, j), fit.Residual(i, j)})
            Next
        Next
        Table("source-rows", T("Observed values, fitted values and residuals", "Pozorované hodnoty, vyrovnané hodnoty a rezíduá"),
              {T("Source row", "Riadok hárka"), T("Label", "Označenie"), T("Cell", "Kombinácia"), T("Response", "Odozva"),
               T("Observed", "Pozorovaná"), T("Fitted", "Vyrovnaná"), T("Residual", "Rezíduum")},
              rows.OrderBy(Function(row) CStr(row(2)), StringComparer.Ordinal).ThenBy(Function(row) CInt(row(0))))
    End Sub

    Private Function Probability(p As Double) As Object
        If p >= 0 AndAlso p < WorksheetOutputPrefix.MinimumExcelProbability Then
            Return T("Below worksheet numeric range", "Pod číselným rozsahom hárka")
        End If
        Return p
    End Function

    Private Function Decision(p As Double) As String
        If Not AncovaInput.Finite(p) Then Return T("Unavailable", "Nedostupné")
        Return If(p <= options.Alpha, T("Reject", "Zamietnuť"), T("Do not reject", "Nezamietnuť"))
    End Function

    Private Sub Warn(code As String, message As String, Optional fault As Boolean = False)
        artifacts.Add(New OutputDiagnosticArtifact($"manova-note-{artifacts.Count}", If(fault, OutputDiagnosticSeverity.Fault, OutputDiagnosticSeverity.Warning),
                     code, message))
    End Sub

    Private Sub Table(id As String, title As String, headers As String(), rows As IEnumerable(Of Object()),
                      Optional pColumns As Integer() = Nothing, Optional note As String = Nothing)
        Dim materialized = rows.ToArray()
        Dim cells(materialized.Length - 1, headers.Length - 1) As Object
        For i = 0 To materialized.Length - 1
            token.ThrowIfCancellationRequested()
            For j = 0 To headers.Length - 1
                Dim value = materialized(i)(j)
                cells(i, j) = If(TypeOf value Is Double AndAlso Not AncovaInput.Finite(CDbl(value)), Nothing, value)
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
        artifacts.Add(OutputTableArtifact.FromTable("table-manova-" & id, result, title))
    End Sub
End Class
