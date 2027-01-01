Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

Public NotInheritable Class LinearModelOmission
    Friend Sub New(row As SpreadsheetModelSourceRow, reason As String)
        Me.Row = row
        Me.Reason = reason
    End Sub

    Public ReadOnly Property Row As SpreadsheetModelSourceRow
    Public ReadOnly Property Reason As String
End Class

Friend NotInheritable Class LinearModelDesign
    Private Sub New()
    End Sub

    Friend ReadOnly Property Expanded As RegressionFormulaMatrixBuildResult
    Friend ReadOnly Property Groups As Dictionary(Of String, Integer())
    Friend ReadOnly Property ContainingColumns As Dictionary(Of String, Integer())
    Friend ReadOnly Property Notes As IReadOnlyList(Of String)
    Friend ReadOnly Property Weights As Double()
    Friend ReadOnly Property Omissions As IReadOnlyList(Of LinearModelOmission)
    Friend ReadOnly Property Effects As RegressionEffectModel
    Friend ReadOnly Property SourceKeys As String()
    Friend ReadOnly Property PolynomialColumns As IReadOnlyList(Of LinearModelPolynomialColumn)

    Private Sub New(expanded As RegressionFormulaMatrixBuildResult, groups As Dictionary(Of String, Integer()),
                    containing As Dictionary(Of String, Integer()), notes As String(), weights As Double(),
                    omissions As LinearModelOmission(), effects As RegressionEffectModel, keys As String(),
                    polynomialColumns As List(Of LinearModelPolynomialColumn))
        Me.Expanded = expanded
        Me.Groups = groups
        Me.ContainingColumns = containing
        Me.Notes = Array.AsReadOnly(notes)
        Me.Weights = weights
        Me.Omissions = Array.AsReadOnly(omissions)
        Me.Effects = effects
        Me.SourceKeys = keys
        Me.PolynomialColumns = polynomialColumns.AsReadOnly()
    End Sub

    Friend Shared Function Expand(raw As Double(,), keys As List(Of String), sourceNames As List(Of String), response As List(Of Double),
                                  responseName As String, spec As RegressionFormulaDesignSpec,
                                  options As SpreadsheetModelParseOptions, levels As List(Of SpreadsheetModelCategoricalColumn),
                                  weights As List(Of Double), omissions As List(Of LinearModelOmission)) As LinearModelDesign
        Dim factors As New Dictionary(Of String, SpreadsheetModelCategoricalColumn)(StringComparer.Ordinal)
        For Each factor In levels
            factors.Add("V" & factor.SelectedColumn.ToString(Globalization.CultureInfo.InvariantCulture), factor)
        Next
        CheckExpansion(spec, options, factors)
        Dim required = RegressionDesignCore.GetRequiredRawVarKeys(spec.EffectItems, spec.TermSpecs)
        Dim columns = required.Select(Function(key) keys.IndexOf(key)).ToArray()
        Dim data(response.Count - 1, required.Count) As Object
        For row As Integer = 0 To response.Count - 1
            data(row, 0) = response(row)
            For j As Integer = 0 To columns.Length - 1
                data(row, j + 1) = raw(row, columns(j))
            Next
        Next
        Dim native As New glmData With {.FinalData = data, .nRows = response.Count, .nCols = required.Count + 1}
        Dim expanded As Double(,) = Nothing
        Dim names As String() = Nothing
        Dim groups As Dictionary(Of String, Integer()) = Nothing
        Dim columnBases As New List(Of String())()
        Dim polynomialColumns As New List(Of LinearModelPolynomialColumn)()
        RegressionDesignCore.BuildExpandedLmDataMatrix(native, responseName, spec.EffectItems, spec.TermSpecs,
            options.IncludeIntercept, expanded, names, groups, columnBases, polynomialColumns)
        Dim predictorMatrix(response.Count - 1, names.Length - 2) As Double
        For row As Integer = 0 To response.Count - 1
            For j As Integer = 1 To names.Length - 1
                predictorMatrix(row, j - 1) = expanded(row, j)
            Next
        Next
        Dim containing As New Dictionary(Of String, Integer())(StringComparer.Ordinal)
        Dim groupBases As New Dictionary(Of String, HashSet(Of String))(StringComparer.Ordinal)
        For Each entry In groups
            If entry.Value.Length = 0 Then Throw New ArgumentException("A model term produced no design columns.")
            Dim bases As New HashSet(Of String)(columnBases(entry.Value(0)), StringComparer.Ordinal)
            If entry.Value.Any(Function(index) Not bases.SetEquals(columnBases(index))) OrElse
                (bases.Count > 0 AndAlso String.Equals(entry.Key, "Intercept", StringComparison.OrdinalIgnoreCase)) Then
                Throw New ArgumentException("Two model terms share a report label. Rename the conflicting column heading.")
            End If
            If bases.Count > 0 Then groupBases.Add(entry.Key, bases)
        Next
        For Each entry In groupBases
            Dim termBases = entry.Value
            containing.Add(entry.Key, groupBases.Where(Function(other) termBases.IsProperSubsetOf(other.Value)).
                SelectMany(Function(other) groups(other.Key)).ToArray())
        Next
        Dim notes As New List(Of String)(RegressionDesignCore.BuildCategoricalReferenceFootnotesForLm(
            native, spec.EffectItems, spec.TermSpecs, options.IncludeIntercept))
        For Each factor In levels
            notes.Add(factor.ColumnName & " coding: " & String.Join(", ", factor.Levels.Select(
                Function(level) level.Code.ToString("R", Globalization.CultureInfo.InvariantCulture) & " = " & level.Value.DisplayText)))
        Next
        Return New LinearModelDesign(New RegressionFormulaMatrixBuildResult With {
            .RequiredRawPredictorNames = columns.Select(Function(index) sourceNames(index)).ToArray(),
            .ExpandedPredictorMatrix = predictorMatrix, .ExpandedPredictorNames = names.Skip(1).ToArray()
        }, groups, containing, notes.ToArray(), If(weights.Count = 0, Nothing, weights.ToArray()), omissions.ToArray(),
            New RegressionEffectModel(spec.EffectItems.Select(Function(key) New RegressionAuthoredEffect(key, spec.TermSpecs(key))),
                                      options.IncludeIntercept), required.ToArray(), polynomialColumns)
    End Function

    Friend Shared Sub CheckExpansion(spec As RegressionFormulaDesignSpec, options As SpreadsheetModelParseOptions,
                                      factors As Dictionary(Of String, SpreadsheetModelCategoricalColumn),
                                      Optional omitExtraCategoricalReference As Boolean = False)
        ExpansionWidth(spec, options, factors, omitExtraCategoricalReference)
    End Sub

    Friend Shared Function ExpansionWidth(spec As RegressionFormulaDesignSpec, options As SpreadsheetModelParseOptions,
                                          factors As Dictionary(Of String, SpreadsheetModelCategoricalColumn),
                                          Optional omitExtraCategoricalReference As Boolean = False) As Integer
        Dim width As Long = If(options.IncludeIntercept, 1, 0)
        For Each id In spec.EffectItems
            Dim term = spec.TermSpecs(id)
            If term.Degree > 16 Then Throw New ArgumentException("Use polynomial powers up to 16 or supply precomputed predictor columns.")
            Dim termWidth As Long = 1
            For Each key In term.BaseVarKeys
                Dim factor As SpreadsheetModelCategoricalColumn = Nothing
                If Not factors.TryGetValue(key, factor) Then Continue For
                If factor.Levels.Count < 2 Then Throw New ArgumentException(
                    "Factor '" & factor.ColumnName & "' has fewer than two levels among complete observations.")
                termWidth *= factor.Levels.Count - If(options.IncludeIntercept OrElse omitExtraCategoricalReference, 1, 0)
                If termWidth > options.MaximumExpandedColumns Then Exit For
            Next
            width += termWidth
            If width > options.MaximumExpandedColumns Then Throw New ArgumentException(
                "The expanded model design exceeds the column limit. Reduce the number of terms or factor levels.")
        Next
        Return CInt(width)
    End Function
End Class
