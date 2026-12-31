Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core

Partial Friend NotInheritable Class ManovaReport
    Private Sub FollowUps()
        If options.Repeated Then
            If options.Output.HasFlag(ManovaOutput.DefaultPairs) Then OccasionPairs()
            Return
        End If
        Dim flags = options.Output
        Dim exploratory = ManovaOutput.DefaultPairs Or ManovaOutput.MarginalPairs Or ManovaOutput.CellPairs Or ManovaOutput.Tukey
        If (flags And exploratory) = ManovaOutput.None Then
            Dim requested = PlannedContrasts()
            If requested.Length > 0 Then PairTable("planned", requested, True)
            Return
        End If
        Dim k = cellCounts.Length
        Dim pairCount = CDec(k) * (k - 1) / 2
        Dim maximumFamily = If(flags.HasFlag(ManovaOutput.CellPairs) OrElse flags.HasFlag(ManovaOutput.Tukey) OrElse bCount = 1,
            pairCount, Math.Max(CDec(input.A.Count) * (input.A.Count - 1) * bCount / 2,
                                CDec(bCount) * (bCount - 1) * input.A.Count / 2))
        If 8D * maximumFamily * (k + 32D * names.Length + 24D) > ManovaFit.MaximumWorkspaceBytes Then
            Warn("manova.comparison-workspace", T("Exploratory pair families exceed the report workspace. Use planned contrasts for the comparisons of interest.",
                "Exploratívne rodiny dvojíc presahujú kapacitu výstupu. Použite plánované kontrasty pre vybraté porovnania."))
            Dim requested = PlannedContrasts()
            If requested.Length > 0 Then PairTable("planned", requested, True)
            Return
        End If
        Dim cells = Enumerable.Range(0, cellCounts.Length).Select(Function(i) (Label:=input.FactorKeys(i), Weight:=fit.CellWeights(i))).ToArray()
        If flags.HasFlag(ManovaOutput.DefaultPairs) AndAlso options.Design = ManovaDesign.Crossed Then
            For Each compareA In {True, False}
                Dim family = If(compareA, "simple-a", "simple-b")
                Dim tests As New List(Of (Label As String, Fit As ManovaEffect))
                Dim pairs As New List(Of ManovaContrast)
                For stratum = 0 To If(compareA, bCount, input.A.Count) - 1
                    Dim level = stratum
                    Dim label = If(compareA, "A | " & input.B(level), "B | " & input.A(level))
                    tests.Add((label, fit.SimpleEffect(compareA, level, token)))
                    pairs.AddRange(PairGrid(cells.Where(Function(c, i) If(compareA, i Mod bCount, i \ bCount) = level)))
                Next
                Dim selected = tests.Select(Function(item) item.Fit.Criteria.FirstOrDefault(Function(test) test.Criterion = options.Primary)).ToArray()
                Dim adjusted = ManovaFit.Adjust(selected.Select(Function(test) If(test Is Nothing OrElse test.IsBound, Double.NaN, test.P)), options.Adjustment)
                Table(family & "-omnibus", T("Simple-effect omnibus tests", "Omnibusové testy jednoduchých efektov"),
                    {T("Effect", "Efekt"), T("Criterion", "Kritérium"), "q", "F", "df1", "df2", "p", "p (" & options.Adjustment.ToString() & ")",
                     T("Decision", "Rozhodnutie")}, tests.Select(Function(item, i) New Object() {item.Label,
                        CriterionName(options.Primary), item.Fit.Rank, selected(i)?.F, selected(i)?.Df1, selected(i)?.Df2,
                        Probability(If(selected(i)?.P, Double.NaN)), Probability(adjusted(i)),
                        If(If(selected(i)?.IsBound, False), T("p lower bound", "Dolná hranica p"), Decision(adjusted(i)))}), {7, 8})
                PairTable(family, pairs, False)
            Next
            Dim interactions As New List(Of ManovaContrast)
            For ai = 1 To input.A.Count - 1
                For bi = 1 To bCount - 1
                    Dim weight(cellCounts.Length - 1) As Double
                    weight(ai * bCount + bi) = 1
                    weight(ai * bCount) = -1
                    weight(bi) = -1
                    weight(0) = 1
                    interactions.Add(New ManovaContrast($"({input.A(ai)} − {input.A(0)}) × ({input.B(bi)} − {input.B(0)})", weight))
                Next
            Next
            PairTable("interaction", interactions, False)
        End If
        If flags.HasFlag(ManovaOutput.DefaultPairs) AndAlso options.Design <> ManovaDesign.Crossed OrElse
            flags.HasFlag(ManovaOutput.MarginalPairs) Then
            For Each factorA In If(bCount > 1, {True, False}, {True})
                Dim captions = If(factorA, input.A, input.B)
                Dim observed = flags.HasFlag(ManovaOutput.ObservedMargins)
                Dim points = captions.Select(Function(caption, i) (Label:=caption, Weight:=fit.MarginalWeights(factorA, i, observed)))
                PairTable(If(factorA, "marginal-a", "marginal-b"), PairGrid(points), False)
            Next
        End If
        If bCount > 1 AndAlso flags.HasFlag(ManovaOutput.CellPairs) Then PairTable("all-cells", PairGrid(cells), False)
        Dim requestedPlanned = PlannedContrasts()
        If requestedPlanned.Length > 0 Then PairTable("planned", requestedPlanned, True)
        If flags.HasFlag(ManovaOutput.Tukey) Then TukeyTable(cells)
    End Sub

    Private Shared Function PairGrid(cells As IEnumerable(Of (Label As String, Weight As Double()))) As List(Of ManovaContrast)
        Dim grid = cells.ToArray()
        Dim result As New List(Of ManovaContrast)
        For i = 0 To grid.Length - 1
            For j = i + 1 To grid.Length - 1
                Dim first = grid(i), second = grid(j)
                result.Add(New ManovaContrast(first.Label & " − " & second.Label,
                    first.Weight.Select(Function(w, k) w - second.Weight(k)).ToArray()))
            Next
        Next
        Return result
    End Function

    Private Function PlannedContrasts() As ManovaContrast()
        If options.Repeated Then Return Array.Empty(Of ManovaContrast)()
        If fit Is Nothing OrElse Not String.IsNullOrWhiteSpace(options.ContrastText) Then
            Table("contrast-template", T("Planned contrast template", "Šablóna plánovaných kontrastov"),
                  {T("Contrast", "Kontrast")}.Concat(input.FactorKeys).ToArray(),
                  {New Object() {T("Enter a label", "Zadajte označenie")}.Concat(Enumerable.Repeat(Of Object)(Nothing, cellCounts.Length)).ToArray()},
                  note:=T("Copy the column headers and fill in one signed, zero-sum row per contrast. Paste tab-separated worksheet cells.",
                          "Skopírujte hlavičky a vyplňte jeden riadok so súčtom nula pre každý kontrast. Vložte bunky oddelené tabulátormi."))
        End If
        Return planned
    End Function

    Private Sub PairTable(family As String, contrasts As IEnumerable(Of ManovaContrast), planned As Boolean)
        Dim pairs As IReadOnlyList(Of ManovaPair)
        Try
            pairs = fit.Compare(contrasts, options.Alpha, token)
        Catch ex As ArgumentException
            Warn("manova.comparison", ex.Message)
            Return
        End Try
        If pairs.Count = 0 Then Return
        Dim joint = ManovaFit.Adjust(pairs.Select(Function(pair) pair.P), options.Adjustment)
        Dim component = ManovaFit.Adjust(pairs.SelectMany(Function(pair) pair.ComponentP), options.Adjustment)
        Dim rows As New List(Of Object()), components As New List(Of Object()), weights As New List(Of Object())
        For i = 0 To pairs.Count - 1
            Dim pair = pairs(i)
            Dim w = pair.Contrast.Weights
            Dim positive = Enumerable.Range(0, w.Count).Where(Function(k) w(k) > 0).Sum(Function(k) cellCounts(k))
            Dim negative = Enumerable.Range(0, w.Count).Where(Function(k) w(k) < 0).Sum(Function(k) cellCounts(k))
            Dim qualification = If(pair.Qualification = "zero-model-contrast",
                T("The fitted model fixes this contrast at zero.", "Vyrovnaný model určuje tento kontrast ako nulový."),
                If(Not AncovaInput.Finite(pair.P),
                    T("Joint inference unavailable for the residual covariance.", "Spoločný test nie je dostupný pre reziduálnu kovarianciu."), Nothing))
            rows.Add({pair.Contrast.Label, family, pairs.Count, positive, negative, pair.Mean.VarianceMultiplier,
                      pair.TSquared, 1 / (1 + pair.TSquared / fit.ResidualDf), pair.F, pair.Df1, pair.Df2,
                      Probability(pair.P), Probability(joint(i)), options.Alpha, Decision(joint(i)), qualification})
            For j = 0 To names.Length - 1
                Dim d = pair.Mean.Estimate(j)
                Dim p = component(i * names.Length + j)
                components.Add({pair.Contrast.Label, names(j), family, component.Length, d, pair.Mean.StandardError(j),
                                pair.ComponentT(j), fit.ResidualDf, Probability(pair.ComponentP(j)), Probability(p),
                                d - pair.HotellingHalfWidths(j), d + pair.HotellingHalfWidths(j),
                                d - pair.BonferroniHalfWidths(j), d + pair.BonferroniHalfWidths(j), Decision(p)})
            Next
            weights.Add({pair.Contrast.Label}.Cast(Of Object)().Concat(w.Cast(Of Object)()).ToArray())
        Next
        Dim title = If(planned, T("Planned contrasts", "Plánované kontrasty"), T("Exploratory contrasts", "Exploratívne kontrasty")) & " · " & family
        Table(family & "-joint", title, {T("Direction", "Smer"), T("Family", "Rodina"), "m", "n (+)", "n (−)", "c", "T²", "Wilks Λ",
              "F", "df1", "df2", "p", "p (" & options.Adjustment.ToString() & ")", "α", T("Decision", "Rozhodnutie"), T("Availability", "Dostupnosť")}, rows, {12, 13},
              T("Each family uses full-model covariance. Families are declared separately. Contrasts can be interpreted alongside the primary table.",
                "Každá rodina používa kovarianciu úplného modelu. Rodiny sú určené samostatne. Kontrasty posúďte spolu s primárnou tabuľkou."))
        Table(family & "-components", T("Response estimates", "Odhady odoziev") & " · " & family,
            {T("Direction", "Smer"), T("Response", "Odozva"), T("Family", "Rodina"), "m × p", T("Estimate", "Odhad"),
             "SE", "t", "df", "p", "p (" & options.Adjustment.ToString() & ")", "T² −", "T² +", "Bonferroni −", "Bonferroni +",
             T("Decision", "Rozhodnutie")}, components, {9, 10},
            T("Hotelling simultaneous intervals use α/m. Bonferroni component intervals use α/(m × p).",
              "Simultánne Hotellingove intervaly používajú α/m. Bonferroniho intervaly pre zložky používajú α/(m × p)."))
        If planned OrElse family = "interaction" Then Table(family & "-weights", T("Signed cell coefficients", "Koeficienty kombinácií"),
            {T("Direction", "Smer")}.Concat(input.FactorKeys).ToArray(), weights)
        If options.Output.HasFlag(ManovaOutput.IntervalCharts) Then ContrastCharts(family, pairs)
    End Sub

    Private Sub OccasionPairs()
        Dim points As New List(Of (Label As String, Weights As Double())) From {
            (T("Fitted grand mean", "Vyrovnaný celkový priemer"), Enumerable.Repeat(1.0 / cellCounts.Length, cellCounts.Length).ToArray())}
        points.AddRange(input.FactorKeys.Select(Function(label, i) (label, fit.CellWeights(i))))
        Dim grid = points.Select(Function(point) point.Weights).ToArray()
        Dim byPoint = points.Select(Function(point) New List(Of Object())()).ToArray()
        For i = 0 To names.Length - 1
            For j = i + 1 To names.Length - 1
                Dim comparisons = fit.CompareOccasion(i, j, grid, token)
                For k = 0 To points.Count - 1
                    Dim comparison = comparisons(k)
                    Dim value = comparison.Mean
                    Dim test = comparison.Effect.Criteria.FirstOrDefault()
                    Dim raw = If(test?.P, Double.NaN)
                    Dim reason As String = Nothing
                    Select Case comparison.Effect.Qualification
                        Case "occasion-zero-variance"
                            reason = T("The pooled residual variance of this difference is zero.",
                                       "Spoločný reziduálny rozptyl tohto rozdielu je nulový.")
                        Case "occasion-grid-unavailable"
                            reason = T("This fitted comparison has no estimable variance.",
                                       "Rozptyl tohto vyrovnaného porovnania nemožno odhadnúť.")
                        Case "occasion-difference-overflow", "occasion-inference-range"
                            reason = T("The direct difference or its inference is outside the numerical range.",
                                       "Priamy rozdiel alebo jeho test je mimo číselného rozsahu.")
                    End Select
                    byPoint(k).Add({points(k).Label, names(i) & " − " & names(j), value.Estimate(0), value.StandardError(0),
                                    test?.F, test?.Df2, raw, Nothing, Nothing, Nothing, Nothing, test?.Df1, Nothing, reason})
                Next
            Next
        Next
        Dim rows = byPoint.SelectMany(Function(items) items).ToArray()
        Dim adjusted = ManovaFit.Adjust(rows.Select(Function(row) CDbl(row(6))), options.Adjustment)
        Dim interval = Distributions.T_Inv_2T(options.Alpha / rows.Length, fit.ResidualDf)
        For i = 0 To rows.Length - 1
            Dim row = rows(i)
            row(6) = Probability(CDbl(row(6)))
            row(7) = Probability(adjusted(i))
            If AncovaInput.Finite(adjusted(i)) Then
                row(8) = CDbl(row(2)) - interval * CDbl(row(3))
                row(9) = CDbl(row(2)) + interval * CDbl(row(3))
            End If
            row(10) = Decision(adjusted(i))
            row(12) = rows.Length
        Next
        Table("occasion-pairs", T("Occasion differences", "Rozdiely meraní"), {T("Grid", "Kombinácia"), T("Direction", "Smer"),
              T("Estimate", "Odhad"), "SE", "F", "df", "p", "p (" & options.Adjustment.ToString() & ")",
              "Bonferroni −", "Bonferroni +", T("Decision", "Rozhodnutie"), "df1", "m", T("Availability", "Dostupnosť")}, rows, {7, 8},
              T("One family includes the grand mean and all requested fitted cells, including comparisons with unavailable inference.",
                "Spoločná rodina zahŕňa celkový priemer a všetky vyrovnané kombinácie vrátane porovnaní bez dostupného testu."))
    End Sub

    Private Sub TukeyTable(cells As (Label As String, Weight As Double())())
        Dim rows As New List(Of Object())
        Dim pairs = PairGrid(cells)
        For Each contrast In pairs
            token.ThrowIfCancellationRequested()
            Dim mean = fit.Estimate(contrast.Weights.ToArray())
            For j = 0 To names.Length - 1
                Dim statistic = Math.Sqrt(2) * Math.Abs(mean.Estimate(j)) / mean.StandardError(j)
                rows.Add({contrast.Label, names(j), statistic, cells.Length, fit.ResidualDf, Nothing, Nothing,
                          mean.Estimate(j), mean.StandardError(j), pairs.Count})
            Next
        Next
        Dim tails = fit.TukeyProbabilities(rows.Select(Function(row) CDbl(row(2))), cells.Length, token)
        For i = 0 To rows.Count - 1
            rows(i)(5) = Probability(tails(i))
            rows(i)(6) = Decision(tails(i))
        Next
        Table("tukey", T("Tukey–Kramer response pairs", "Tukeyove–Kramerove párové porovnania"), {T("Direction", "Smer"),
            T("Response family", "Rodina odoziev"), "q", "k", "df", "p", T("Decision", "Rozhodnutie"),
            T("Estimate", "Odhad"), "SE", "m"}, rows, {6},
            T("The studentized range uses pooled full-model MSE. Unequal sizes use the Tukey–Kramer approximation.",
              "Studentizované rozpätie používa MSE úplného modelu. Pri nerovnakých veľkostiach ide o Tukeyovu–Kramerovu aproximáciu."))
    End Sub
End Class
