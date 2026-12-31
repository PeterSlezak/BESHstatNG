Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.CausalInference

Public Enum PsmModelTermKind
    Polynomial = 0
    Interaction = 1
End Enum

''' <summary>Relative zero-based worksheet columns drawn from the covariate role.</summary>
Public NotInheritable Class PsmModelTerm
    Public Property Kind As PsmModelTermKind
    Public Property Columns As Integer()
    Public Property Degree As Integer = 2
End Class

Public NotInheritable Class PsmCategoryReference
    Public Property Column As Integer
    Public Property Level As String
End Class

Public Enum PsmSuppliedProbabilityArm
    FinalTreated = 0
    OriginalTreated = 1
End Enum

Partial Public NotInheritable Class PsmApplicationService
    Private Const MaximumDesignPositions As Integer = 100000

    Private Shared Sub BuildCovariates(options As PsmAnalysisOptions, rows As List(Of IReadOnlyList(Of SpreadsheetFrameCell)),
                                       columns As Integer(), categorical As Integer(), names As String(), raw As Double(,),
                                       ByRef matrix As Double(,), ByRef expandedNames As String(), result As Prepared, token As CancellationToken)
        Dim authored = If(options.AdditionalTerms, Array.Empty(Of PsmModelTerm)())
        Dim references = If(options.CategoryReferences, Array.Empty(Of PsmCategoryReference)())
        Dim supplied = options.ScoreMethod = PsmScoreMethod.Supplied
        If authored.Length > 64 OrElse references.Any(Function(value) value Is Nothing OrElse Not categorical.Contains(value.Column)) OrElse
            references.Select(Function(value) value.Column).Distinct().Count() <> references.Length OrElse
            (references.Length > 0 AndAlso Not options.Intercept) OrElse (supplied AndAlso (authored.Length > 0 OrElse references.Length > 0)) Then
            Issue(result, "model-terms", options.Text("Use up to 64 additional terms. Choose one reference per categorical predictor with an intercept in an estimated model.",
                "Použite najviac 64 ďalších členov. V odhadovanom modeli s konštantou zvoľte jednu referenciu pre každý kategorický prediktor."), "options.terms")
            Return
        End If
        Dim keys = Enumerable.Range(1, names.Length).Select(Function(i) "X" & i.ToString(CultureInfo.InvariantCulture)).ToArray()
        Dim specs As New Dictionary(Of String, TermSpec)(StringComparer.Ordinal)
        Dim effects As New List(Of String)
        Dim widths(columns.Length - 1) As Integer
        Dim width As Integer = 0
        Dim maxWidth = MaximumDesignPositions \ rows.Count
        For j As Integer = 0 To columns.Length - 1
            token.ThrowIfCancellationRequested()
            Dim column = columns(j)
            Dim name = names(j)
            Dim key = keys(j)
            Dim spec As New TermSpec With {.Kind = "MainEffect", .BaseVarKeys = New List(Of String) From {key},
                .BaseVarDisplayNames = New List(Of String) From {name}, .DisplayNameForCoef = name}
            widths(j) = 1
            If Not categorical.Contains(column) Then
                For i As Integer = 0 To rows.Count - 1
                    raw(i, j) = rows(i)(column).NumberValue
                Next
            Else
                Dim observed = rows.Select(Function(row) row(column)).ToArray()
                Dim kind = observed(0).Kind
                Dim mixed = observed.FirstOrDefault(Function(cell) cell.Kind <> kind)
                If mixed IsNot Nothing Then
                    Issue(result, "categorical-type", options.Text("Use one value type within a categorical covariate.",
                        "V kategorickej kovariáte použite jeden typ hodnôt."), "options.categorical", mixed)
                    Return
                End If
                Dim levels As String()
                If kind = SpreadsheetCellKind.Number Then
                    levels = observed.Select(Function(cell) cell.NumberValue).Distinct().OrderBy(Function(value) value).
                        Select(Function(value) value.ToString("R", CultureInfo.InvariantCulture)).ToArray()
                Else
                    levels = observed.Select(AddressOf CellLabel).Distinct(StringComparer.Ordinal).OrderBy(Function(label) label, StringComparer.Ordinal).ToArray()
                End If
                If levels.Length < 2 Then
                    Issue(result, "categorical-levels", options.Text("A categorical covariate requires two or more retained levels.",
                        "Kategorická kovariáta vyžaduje aspoň dve zachované úrovne."), "options.categorical", observed(0))
                    Return
                End If
                widths(j) = levels.Length - If(options.Intercept, 1, 0)
                If widths(j) > maxWidth - width Then
                    ExpandedLimit(options, result)
                    Return
                End If
                Dim lookup = Enumerable.Range(0, levels.Length).ToDictionary(Function(i) levels(i), Function(i) i, StringComparer.Ordinal)
                Dim referenceIndex = 0
                Dim requested = references.SingleOrDefault(Function(reference) reference.Column = column)
                If requested IsNot Nothing Then
                    Dim level = requested.Level
                    If kind = SpreadsheetCellKind.Number Then
                        Dim value As Double
                        Dim locale = If(options.Culture = "sk", CultureInfo.GetCultureInfo("sk-SK"), CultureInfo.InvariantCulture)
                        If Double.TryParse(level, NumberStyles.Float, locale, value) OrElse
                            Double.TryParse(level, NumberStyles.Float, CultureInfo.InvariantCulture, value) Then
                            level = value.ToString("R", CultureInfo.InvariantCulture)
                        End If
                    End If
                    If level Is Nothing OrElse Not lookup.TryGetValue(level, referenceIndex) Then
                        Issue(result, "reference-level", options.Text("The selected reference level is absent from the complete cohort. Choose an observed level.",
                            "Zvolená referenčná úroveň v úplnej skupine chýba. Vyberte pozorovanú úroveň."), "options.reference", observed(0))
                        Return
                    End If
                End If
                For i As Integer = 0 To rows.Count - 1
                    raw(i, j) = lookup(CellLabel(observed(i)))
                Next
                key = RegressionDesignCore.MakeCategoricalEffectKey(key)
                spec.Scale = PredictorScale.Categorical
                spec.ReferenceValue = referenceIndex
                spec.CategoricalLevelLabels = Enumerable.Range(0, levels.Length).ToDictionary(Function(i) CDbl(i), Function(i) levels(i))
                result.References.Add((name, If(options.Intercept, levels(referenceIndex), Nothing)))
            End If
            width += widths(j)
            If width > maxWidth Then
                ExpandedLimit(options, result)
                Return
            End If
            specs.Add(key, spec)
            effects.Add(key)
        Next
        Dim indexByColumn = Enumerable.Range(0, columns.Length).ToDictionary(Function(i) columns(i), Function(i) i)
        For Each term In authored
            token.ThrowIfCancellationRequested()
            If term Is Nothing OrElse term.Columns Is Nothing OrElse term.Columns.Length < 1 OrElse term.Columns.Length > 4 OrElse
                term.Columns.Distinct().Count() <> term.Columns.Length OrElse term.Columns.Any(Function(column) Not indexByColumn.ContainsKey(column)) Then
                InvalidTerm(options, result)
                Return
            End If
            Dim indexes = term.Columns.Select(Function(column) indexByColumn(column)).OrderBy(Function(i) i).ToArray()
            Dim termKeys = indexes.Select(Function(i) keys(i)).ToList()
            Dim termWidth = 1
            Dim key As String
            Dim spec As New TermSpec With {.BaseVarKeys = termKeys, .Degree = term.Degree,
                .BaseVarDisplayNames = indexes.Select(Function(i) names(i)).ToList()}
            Select Case term.Kind
                Case PsmModelTermKind.Polynomial
                    If indexes.Length <> 1 OrElse categorical.Contains(columns(indexes(0))) OrElse term.Degree < 2 OrElse term.Degree > 6 Then
                        InvalidTerm(options, result)
                        Return
                    End If
                    spec.Kind = "Polynomial"
                    spec.DisplayNameForCoef = names(indexes(0)) & "^" & term.Degree.ToString(CultureInfo.InvariantCulture)
                    key = RegressionDesignCore.MakePolynomialEffectKey(termKeys(0), term.Degree)
                Case PsmModelTermKind.Interaction
                    If indexes.Length < 2 Then
                        InvalidTerm(options, result)
                        Return
                    End If
                    For Each index In indexes
                        If termWidth > maxWidth \ widths(index) Then
                            ExpandedLimit(options, result)
                            Return
                        End If
                        termWidth *= widths(index)
                    Next
                    spec.Kind = "Interaction"
                    key = RegressionDesignCore.MakeInteractionEffectKey(termKeys)
                Case Else
                    InvalidTerm(options, result)
                    Return
            End Select
            If specs.ContainsKey(key) Then
                Issue(result, "duplicate-term", options.Text("The propensity model contains a duplicate term.",
                    "Model skóre obsahuje opakovaný člen."), "options.terms")
                Return
            End If
            width += termWidth
            If width > maxWidth Then
                ExpandedLimit(options, result)
                Return
            End If
            specs.Add(key, spec)
            effects.Add(key)
        Next
        Try
            RegressionDesignCore.BuildExpandedPredictorMatrix(raw, keys, effects, specs, options.Intercept, matrix, expandedNames)
        Catch ex As ArgumentException
            InvalidTerm(options, result)
            Return
        End Try
        If matrix Is Nothing OrElse (Not supplied AndAlso rows.Count <= expandedNames.Length + If(options.Intercept, 1, 0)) Then
            Issue(result, "model-rank", options.Text("The expanded model requires more complete rows than coefficients.",
                "Rozšírený model vyžaduje viac úplných riadkov než koeficientov."), "options.terms")
            Return
        End If
        For Each value As Double In matrix
            If Not Finite(value) Then
                Issue(result, "nonfinite-term", options.Text("An expanded term is non-finite. Reduce the degree or rescale the source predictor.",
                    "Rozšírený člen nie je konečný. Znížte stupeň alebo zmeňte mierku zdrojovej premennej."), "options.terms")
                Return
            End If
        Next
        Dim counts = expandedNames.GroupBy(Function(name) name, StringComparer.Ordinal).
            ToDictionary(Function(group) group.Key, Function(group) group.Count(), StringComparer.Ordinal)
        expandedNames = expandedNames.Select(Function(name, i) If(counts(name) > 1, name & " [" &
            options.Text("design column ", "stĺpec modelu ") & (i + 1).ToString(CultureInfo.InvariantCulture) & "]", name)).ToArray()
    End Sub

    Private Shared Sub InvalidTerm(options As PsmAnalysisOptions, result As Prepared)
        Issue(result, "invalid-term", options.Text("Choose a continuous predictor and degree 2–6 for a polynomial, or 2–4 distinct covariates for an interaction.",
            "Pre polynóm vyberte spojitý prediktor a stupeň 2–6. Pre interakciu vyberte 2–4 rôzne kovariáty."), "options.terms")
    End Sub

    Private Shared Sub ExpandedLimit(options As PsmAnalysisOptions, result As Prepared)
        Issue(result, "expanded-limit", options.Text("The expanded design exceeds 100,000 positions. Select fewer covariates, terms or observations.",
            "Rozšírený model presahuje 100 000 pozícií. Vyberte menej kovariát, členov alebo pozorovaní."), "options.terms")
    End Sub

    Private Shared Sub AddPropensityDesign(artifacts As List(Of OutputArtifact), selected As PsmAnalysisOptions,
                                           prepared As Prepared, result As PsmResult, token As CancellationToken)
        If selected.ScoreMethod = PsmScoreMethod.Supplied OrElse Not selected.IncludeDesignMatrix Then Return
        Dim model = result.ScoreModel
        Dim columns = prepared.Data.CovariateCount
        Dim offset = If(selected.Intercept, 1, 0)
        Dim title = selected.Text("Propensity model matrix (fit scale)", "Matica modelu skóre (mierka odhadu)")
        Dim data(prepared.Data.RowCount, columns + offset) As Object
        data(0, 0) = selected.Text("Worksheet row", "Riadok hárka")
        If selected.Intercept Then data(0, 1) = selected.Text("Intercept", "Konštanta")
        For column As Integer = 0 To columns - 1
            data(0, column + offset + 1) = prepared.Data.GetCovariateName(column)
        Next
        For i As Integer = 0 To prepared.Data.RowCount - 1
            token.ThrowIfCancellationRequested()
            data(i + 1, 0) = prepared.Rows(i)
            Dim obs = result.Observations(i)
            If result.RefittedScoreModel IsNot Nothing AndAlso Not (obs.IncludedByTrimming AndAlso obs.IncludedByCommonSupport AndAlso obs.IncludedByExactRestriction) Then Continue For
            If selected.Intercept Then data(i + 1, 1) = 1.0R
            For column As Integer = 0 To columns - 1
                data(i + 1, column + offset + 1) = (prepared.Data.Covariates(i, column) - model.PredictorCenters(column)) / model.PredictorScales(column)
            Next
        Next
        artifacts.Add(NewTable("psm-design", title, data))
    End Sub
End Class
