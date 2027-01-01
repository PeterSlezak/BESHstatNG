Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core

Friend NotInheritable Class GlmModelDesign
    Friend Property Expanded As RegressionFormulaMatrixBuildResult
    Friend Property Effects As RegressionEffectModel
    Friend Property ColumnEffects As IReadOnlyList(Of String)
    Friend Property WeightName As String
    Friend Property OffsetName As String
    Friend Property Weights As Double()
    Friend Property Offsets As Double()
    Friend Property Omissions As IReadOnlyList(Of LinearModelOmission)
    Friend Property BinomialReferenceCodes As Dictionary(Of Integer, Double?)
    Friend Property GammaReferenceCodes As Dictionary(Of Integer, Double?)
    Friend Property BinomialRawKeys As String()
    Friend Property BinomialTermSpecs As Dictionary(Of String, TermSpec)

    Friend Shared Function Expand(raw As Double(,), keys As List(Of String), names As List(Of String),
                                  spec As RegressionFormulaDesignSpec, intercept As Boolean,
                                  levels As List(Of SpreadsheetModelCategoricalColumn), options As SpreadsheetModelParseOptions,
                                  weightName As String, weights As List(Of Double), offsetName As String,
                                  offsets As List(Of Double), omissions As List(Of LinearModelOmission)) As GlmModelDesign
        Dim factors = levels.ToDictionary(Function(level) "V" & level.SelectedColumn.ToString(CultureInfo.InvariantCulture), StringComparer.Ordinal)
        LinearModelDesign.CheckExpansion(spec, options, factors)
        Dim matrix(,) As Double = Nothing, labels() As String = Nothing
        Dim columnKeys As New List(Of String)
        If (options.SelectionScope OrElse options.AllowsInterceptOnlyGlm) AndAlso intercept AndAlso spec.EffectItems.Count = 0 Then
            ReDim matrix(raw.GetLength(0) - 1, -1)
            labels = Array.Empty(Of String)()
        Else
            RegressionDesignCore.BuildExpandedPredictorMatrix(raw, keys, spec.EffectItems, spec.TermSpecs, intercept,
                matrix, labels, Nothing, columnKeys)
        End If
        If matrix Is Nothing Then Throw New ArgumentException("Enter a formula that expands to at least one predictor column.")
        Dim effects = columnKeys.Select(Function(key) If(spec.TermSpecs(key).DisplayNameForCoef, key))
        Return New GlmModelDesign With {
            .Expanded = New RegressionFormulaMatrixBuildResult With {
                .ExpandedPredictorMatrix = matrix, .ExpandedPredictorNames = labels,
                .RequiredRawPredictorNames = spec.RequiredRawVarKeys.Select(Function(key) names(keys.IndexOf(key))).ToArray()
            },
            .Effects = RegressionEffectModel.FromProjection(spec.EffectItems, spec.TermSpecs, intercept),
            .ColumnEffects = Array.AsReadOnly(If(intercept, {"Intercept"}.Concat(effects), effects).ToArray()),
            .WeightName = weightName, .OffsetName = offsetName,
            .Weights = If(weightName Is Nothing, Nothing, weights.ToArray()),
            .Offsets = If(offsetName Is Nothing, Nothing, offsets.ToArray()),
            .Omissions = omissions.AsReadOnly(),
            .BinomialRawKeys = If(options.BinomialGlmDesign, keys.ToArray(), Nothing),
            .BinomialTermSpecs = If(options.BinomialGlmDesign, spec.TermSpecs, Nothing),
            .GammaReferenceCodes = If(options.GammaGlmDesign, factors.ToDictionary(
                Function(factor) factor.Value.SelectedColumn,
                Function(factor) ReferenceCode(factor.Key, factor.Value, spec, intercept)), Nothing),
            .BinomialReferenceCodes = If(options.BinomialGlmDesign, factors.ToDictionary(
                Function(factor) factor.Value.SelectedColumn,
                Function(factor) ReferenceCode(factor.Key, factor.Value, spec, intercept)), Nothing)
        }
    End Function

    Private Shared Function ReferenceCode(key As String, factor As SpreadsheetModelCategoricalColumn,
                                          spec As RegressionFormulaDesignSpec, intercept As Boolean) As Double?
        If Not intercept Then Return Nothing
        Dim term As TermSpec = Nothing
        If spec.TermSpecs.TryGetValue(RegressionDesignCore.MakeCategoricalEffectKey(key), term) AndAlso term.ReferenceValue.HasValue Then
            Return term.ReferenceValue
        End If
        Return factor.Levels.Min(Function(level) level.Code)
    End Function
End Class
