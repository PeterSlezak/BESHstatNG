Option Explicit On
Option Strict On

Imports System
Imports System.Collections
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core.AppInfrastructure

Public Enum PredictorScale
    Continuous = 0
    Categorical = 1
End Enum

Public Class TermSpec
    Public Property Kind As String 'MainEffect | Polynomial | Interaction
    Public Property BaseVarKeys As List(Of String)
    Public Property BaseVarDisplayNames As List(Of String) = Nothing
    Public Property Degree As Integer
    Public Property DisplayNameForCoef As String '(e.g. "Age^2", "Age:BMI")
    Public Property Order As Integer 'position in the result output. It should be identical to the input combobox item position
    Public Property Scale As PredictorScale = PredictorScale.Continuous
    Public Property ReferenceValue As Nullable(Of Double) = Nothing 'optional: if Nothing, use smallest numeric level as reference
    Public Property ObservedLevels As List(Of Double) = Nothing 'fit-time observed categorical levels, reused during prediction
    Public Property CategoricalLevelLabels As IReadOnlyDictionary(Of Double, String) = Nothing
End Class

Public Module RegressionDesignCore

    Public Const CATEGORICAL_EFFECT_PREFIX As String = "[Cat] "

    Public Function GetCoefBaseName(varKey As String) As String
        If String.IsNullOrEmpty(varKey) Then Return String.Empty

        Dim s As String = varKey.Trim()
        Dim token As String = " | Var"

        Dim idx As Integer = s.IndexOf(token, StringComparison.Ordinal)
        If idx >= 0 Then
            Return s.Substring(0, idx).Trim()
        End If

        Return s
    End Function

    ''' <summary>
    ''' Constructs a standardized polynomial effect key using a quoted base term
    ''' and an integer exponent. The resulting format is: "baseKey"^degree.
    ''' </summary>
    ''' <param name="baseKey">
    ''' The underlying effect name to be wrapped in double quotes.
    ''' </param>
    ''' <param name="degree">
    ''' The polynomial degree to append after the caret symbol.
    ''' </param>
    ''' <returns>
    ''' A string in the form "baseKey"^degree, suitable for use as a
    ''' polynomial effect identifier.
    ''' </returns>
    Public Function MakePolynomialEffectKey(baseKey As String, degree As Integer) As String
        Return """" & baseKey & """" & "^" & degree.ToString(CultureInfo.InvariantCulture)
    End Function

    Public Function MakeCategoricalEffectKey(baseKey As String) As String
        Return CATEGORICAL_EFFECT_PREFIX & baseKey
    End Function

    ''' <summary>
    ''' Builds a standardized interaction-effect key by quoting each base term
    ''' and joining them with a colon separator. The resulting format is:
    ''' "A":"B":... for multiway interactions.
    ''' </summary>
    ''' <param name="baseKeys">
    ''' A sequence of effect names that will be individually wrapped in
    ''' double quotes and combined into a single interaction key.
    ''' </param>
    ''' <returns>
    ''' A colon‑delimited string of quoted effect names, suitable for use as
    ''' an interaction-effect identifier.
    ''' </returns>
    ''' <remarks>
    ''' The function does not validate or alter the internal content of each
    ''' key; it only trims, quotes, and concatenates them.
    ''' </remarks>
    Public Function MakeInteractionEffectKey(baseKeys As IEnumerable(Of String)) As String
        Dim quoted As New List(Of String)
        For Each k As String In baseKeys
            quoted.Add("""" & k & """")
        Next
        Return String.Join(":", quoted)
    End Function

    ''' <summary>
    ''' Creates a standardized coefficient-name key for an interaction term by
    ''' converting each base key into its coefficient-safe form and joining them
    ''' with a colon separator.
    ''' </summary>
    ''' <param name="baseKeys">
    ''' A sequence of effect base names that will be transformed using
    ''' <c>GetCoefBaseName</c> and combined into a single interaction
    ''' coefficient identifier.
    ''' </param>
    ''' <returns>
    ''' A colon‑delimited string of coefficient‑safe names representing the
    ''' interaction term.
    ''' </returns>
    ''' <remarks>
    ''' This function delegates the normalization of each individual key to
    ''' <c>GetCoefBaseName</c>, ensuring consistent naming across all effect types.
    ''' </remarks>
    Public Function MakeInteractionCoefName(baseKeys As IEnumerable(Of String)) As String
        Dim names As New List(Of String)
        For Each k As String In baseKeys
            names.Add(GetCoefBaseName(k))
        Next
        Return String.Join(":", names)
    End Function

    Private Function MakeResolvedInteractionDisplayName(baseKeys As IEnumerable(Of String),
                                                    baseDisplayNames As Dictionary(Of String, String)) As String
        Dim names As New List(Of String)

        For Each bk As String In baseKeys
            If baseDisplayNames.ContainsKey(bk) Then
                names.Add(baseDisplayNames(bk))
            Else
                names.Add(GetCoefBaseName(bk))
            End If
        Next

        Return String.Join(":", names)
    End Function

    ''' <summary>
    ''' Returns the ordered list of RAW worksheet variable keys required to construct the selected effects.
    ''' Uses TermSpecs when available; otherwise falls back to parsing effect strings:
    '''   Polynomial:   "A | VarX"^k
    '''   Interaction:  "A | VarX":"B | VarY":...
    ''' </summary>
    Public Function GetRequiredRawVarKeys(effectItems As IEnumerable, termSpecs As Dictionary(Of String, TermSpec)) As List(Of String)
        Dim raw As New List(Of String)

        If effectItems Is Nothing Then Return raw

        For Each obj As Object In effectItems
            Dim effKey As String = Convert.ToString(obj, CultureInfo.CurrentCulture)

            '1) Prefer TermSpecs mapping
            If termSpecs IsNot Nothing AndAlso termSpecs.ContainsKey(effKey) Then
                Dim spec As TermSpec = termSpecs(effKey)
                If spec IsNot Nothing AndAlso spec.BaseVarKeys IsNot Nothing AndAlso spec.BaseVarKeys.Count > 0 Then
                    For Each baseKey As String In spec.BaseVarKeys
                        If Not raw.Contains(baseKey) Then raw.Add(baseKey)
                    Next
                    Continue For
                End If
            End If

            '2) Fallback parse: polynomial or interaction formatted strings
            Dim baseKeys As List(Of String) = ExtractBaseKeysFromEffectText(effKey)
            If baseKeys.Count > 0 Then
                For Each k As String In baseKeys
                    If Not raw.Contains(k) Then raw.Add(k)
                Next
            Else
                If Not raw.Contains(effKey) Then raw.Add(effKey)
            End If
        Next

        Return raw
    End Function

    ''' <summary>
    ''' Extract base variable keys from an effect text if it matches polynomial/interaction UI formats.
    ''' Returns empty list if it looks like a simple main effect.
    ''' </summary>
    Public Function ExtractBaseKeysFromEffectText(effectText As String) As List(Of String)
        Dim out As New List(Of String)
        Dim s As String = If(effectText, String.Empty).Trim()

        If s = String.Empty Then Return out

        'Categorical main effect: [Cat] Age | VarA
        If s.StartsWith(CATEGORICAL_EFFECT_PREFIX, StringComparison.Ordinal) Then
            out.Add(s.Substring(CATEGORICAL_EFFECT_PREFIX.Length).Trim())
            Return out
        End If

        'Polynomial: "<base>"^k or <base>^k
        Dim pCaret As Integer = s.LastIndexOf("^"c)
        If pCaret >= 0 AndAlso pCaret < s.Length - 1 Then
            Dim expStr As String = s.Substring(pCaret + 1)
            Dim expVal As Integer
            If Integer.TryParse(expStr, expVal) Then
                Dim baseKey As String = s.Substring(0, pCaret).Trim()
                out.Add(StripOuterDoubleQuotesPublic(baseKey))
                Return out
            End If
        End If

        'Interaction: "A":"B":"C"...
        If s.IndexOf(":"c) >= 0 AndAlso s.IndexOf(""""c) >= 0 Then
            Dim parts() As String = s.Split(":"c)
            For Each p As String In parts
                Dim k As String = StripOuterDoubleQuotesPublic(p.Trim())
                If k <> String.Empty Then out.Add(k)
            Next
            If out.Count >= 2 Then Return out
            out.Clear()
        End If

        'Not a derived effect format
        Return out
    End Function

    ''' <summary>
    ''' Removes a single pair of leading and trailing double quotes from the
    ''' provided string, if such quotes are present. Inner content is left
    ''' unchanged.
    ''' </summary>
    ''' <param name="s">
    ''' The input string to process. May be quoted, unquoted, or null.
    ''' </param>
    ''' <returns>
    ''' The trimmed string with one outer pair of double quotes removed when
    ''' applicable; otherwise, the trimmed original value.
    ''' </returns>
    ''' <remarks>
    ''' Only strips quotes when both the first and last characters are
    ''' double quotes. Does not modify or interpret any internal characters.
    ''' </remarks>
    Public Function StripOuterDoubleQuotesPublic(s As String) As String
        Dim t As String = If(s, String.Empty).Trim()
        If t.Length >= 2 AndAlso t(0) = """"c AndAlso t(t.Length - 1) = """"c Then
            t = t.Substring(1, t.Length - 2)
        End If
        Return t.Trim()
    End Function

    ''' <summary>
    ''' Updates the <c>Order</c> property of each <c>TermSpec</c> entry based on
    ''' the sequence of items provided in <paramref name="effectItems"/>.
    ''' </summary>
    ''' <param name="effectItems">
    ''' An ordered collection whose elements represent effect keys. Each item is
    ''' converted to a string and used to look up the corresponding entry in
    ''' <paramref name="termSpecs"/>.
    ''' </param>
    ''' <param name="termSpecs">
    ''' A dictionary mapping effect keys to their associated <c>TermSpec</c>
    ''' objects. Only keys present in this dictionary are updated.
    ''' </param>
    ''' <remarks>
    ''' The method assigns incremental order values starting at zero, following
    ''' the enumeration order of <paramref name="effectItems"/>. Items not found
    ''' in <paramref name="termSpecs"/> are ignored.
    ''' </remarks>
    Public Sub RefreshTermSpecOrders(effectItems As IEnumerable, termSpecs As Dictionary(Of String, TermSpec))
        If effectItems Is Nothing OrElse termSpecs Is Nothing Then Exit Sub

        Dim i As Integer = 0
        For Each obj As Object In effectItems
            Dim k As String = Convert.ToString(obj, CultureInfo.CurrentCulture)
            If termSpecs.ContainsKey(k) Then termSpecs(k).Order = i
            i += 1
        Next
    End Sub

    ''' <summary>
    ''' Computes an integer power of a floating‑point value using simple
    ''' repeated multiplication. Supports non‑negative integer exponents.
    ''' </summary>
    ''' <param name="x">
    ''' The base value to be raised to a power.
    ''' </param>
    ''' <param name="degree">
    ''' The non‑negative integer exponent.  
    ''' A value of 0 returns 1.0; a value of 1 returns <paramref name="x"/>.
    ''' </param>
    ''' <returns>
    ''' The value of <paramref name="x"/> raised to the specified integer power.
    ''' </returns>
    ''' <remarks>
    ''' This implementation uses iterative multiplication and does not perform
    ''' any overflow checking or handle negative exponents.
    ''' </remarks>
    Private Function PowInt(x As Double, degree As Integer) As Double
        If degree = 0 Then Return 1.0
        If degree = 1 Then Return x

        Dim r As Double = 1.0
        For k As Integer = 1 To degree
            r *= x
        Next
        Return r
    End Function

    Private Function GetSortedDistinctLevels(rawMat(,) As Double, col As Integer, nRows As Integer) As List(Of Double)
        Dim hs As New SortedSet(Of Double)

        For i As Integer = 0 To nRows - 1
            Dim v As Double = rawMat(i, col)
            If Double.IsNaN(v) OrElse Double.IsInfinity(v) Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("Categorical variable contains invalid numeric values."))
            End If
            hs.Add(v)
        Next

        Return hs.ToList()
    End Function

    Private Function GetReferenceLevel(levels As List(Of Double), spec As TermSpec) As Double
        If levels Is Nothing OrElse levels.Count = 0 Then CoreServices.Errors.LogAndThrow(New ArgumentException("No observed factor levels were found."))

        If spec IsNot Nothing AndAlso spec.ReferenceValue.HasValue Then
            If Not levels.Contains(spec.ReferenceValue.Value) Then
                CoreServices.Errors.LogAndThrow(New ArgumentException($"Reference level {spec.ReferenceValue.Value} is not present in the fitted categorical design."))
            End If
            Return spec.ReferenceValue.Value
        End If

        'default: smallest observed level
        Return levels(0)
    End Function

    ''' <summary>
    ''' Resolves the categorical levels that should be used when expanding a factor term.
    ''' During fitting, the levels are learned from <paramref name="rawMat"/> and persisted into
    ''' <paramref name="spec"/>. During prediction, the persisted fit-time levels are reused so
    ''' that missing categories in the prediction block still produce zero-filled dummy columns.
    ''' </summary>
    Private Function GetCategoricalLevelsForExpansion(rawMat(,) As Double,
                                                      col As Integer,
                                                      nRows As Integer,
                                                      spec As TermSpec,
                                                      baseKey As String) As List(Of Double)

        Dim observedLevels As List(Of Double) = GetSortedDistinctLevels(rawMat, col, nRows)
        Dim fittedLevels As List(Of Double) = Nothing

        If spec IsNot Nothing AndAlso spec.ObservedLevels IsNot Nothing AndAlso spec.ObservedLevels.Count > 0 Then
            fittedLevels = spec.ObservedLevels.Distinct().OrderBy(Function(v) v).ToList()

            For Each lev As Double In observedLevels
                If Not fittedLevels.Contains(lev) Then
                    CoreServices.Errors.LogAndThrow(
                        New ArgumentException($"Categorical predictor '{baseKey}' contains level {lev} that was not present during model fitting."))
                End If
            Next

            Return fittedLevels
        End If

        If observedLevels.Count < 2 Then
            CoreServices.Errors.LogAndThrow(
                New ArgumentException($"Categorical predictor '{baseKey}' has fewer than 2 observed levels."))
        End If

        If spec IsNot Nothing Then
            spec.ObservedLevels = observedLevels.ToList()
        End If

        Return observedLevels
    End Function

    Private Function IsBaseVariableCategorical(baseKey As String,
                                               termSpecs As Dictionary(Of String, TermSpec)) As Boolean
        Return GetCategoricalTermSpecForBase(baseKey, termSpecs) IsNot Nothing
    End Function

    ''' <summary>
    ''' Build expanded LM data matrix: [Y | expanded X], where expanded X includes
    ''' polynomial and interaction columns based on TermSpecs/effectItems.
    ''' varNames returned includes Y at index 0 and expanded predictors thereafter.
    ''' </summary>
    Public Sub BuildExpandedLmDataMatrix(raw As glmData, yKey As String, effectItems As IEnumerable,
                                     termSpecs As Dictionary(Of String, TermSpec),
                                     includeIntercept As Boolean,
                                     ByRef outData(,) As Double,
                                     ByRef outVarNames() As String,
                                     ByRef outTermGroups As Dictionary(Of String, Integer()))
        BuildExpandedLmDataMatrix(raw, yKey, effectItems, termSpecs, includeIntercept,
                                  outData, outVarNames, outTermGroups, Nothing)
    End Sub

    ''' <summary>Optionally records the base variables of every expanded design column in fit order.</summary>
    Public Sub BuildExpandedLmDataMatrix(raw As glmData, yKey As String, effectItems As IEnumerable,
                                     termSpecs As Dictionary(Of String, TermSpec),
                                     includeIntercept As Boolean,
                                     ByRef outData(,) As Double,
                                     ByRef outVarNames() As String,
                                     ByRef outTermGroups As Dictionary(Of String, Integer()),
                                     columnBases As List(Of String()))
        BuildExpandedLmDataMatrix(raw, yKey, effectItems, termSpecs, includeIntercept,
                                  outData, outVarNames, outTermGroups, columnBases, Nothing)
    End Sub

    ''' <summary>Retains the raw values for powers generated by authored LM terms.</summary>
    Public Sub BuildExpandedLmDataMatrix(raw As glmData, yKey As String, effectItems As IEnumerable,
                                     termSpecs As Dictionary(Of String, TermSpec),
                                     includeIntercept As Boolean,
                                     ByRef outData(,) As Double,
                                     ByRef outVarNames() As String,
                                     ByRef outTermGroups As Dictionary(Of String, Integer()),
                                     columnBases As List(Of String()),
                                     polynomialColumns As List(Of regression.LinearModelPolynomialColumn))

        If raw Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(raw)))
        If effectItems Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(effectItems)))

        Dim effects As New List(Of String)
        For Each obj As Object In effectItems
            effects.Add(Convert.ToString(obj, CultureInfo.CurrentCulture))
        Next

        Dim nRows As Integer = raw.nRows
        Dim rawMat(,) As Double = raw.DataDbl

        'rawMat col 0 = Y; cols 1.. = imported raw predictors
        Dim rawXKeys As List(Of String) = GetRequiredRawVarKeys(effectItems, termSpecs)
        Dim baseDisplayNames As Dictionary(Of String, String) = BuildLmBaseDisplayNameMap(effectItems, termSpecs)
        Dim rawIndex As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
        For j As Integer = 0 To rawXKeys.Count - 1
            rawIndex(rawXKeys(j)) = j + 1
        Next

        Dim predictorCols As New List(Of Double())
        Dim predictorNames As New List(Of String)

        Dim groups As New Dictionary(Of String, List(Of Integer))(StringComparer.Ordinal)
        If includeIntercept Then
            groups("Intercept") = New List(Of Integer) From {0}
            columnBases?.Add(Array.Empty(Of String)())
        End If

        Dim nextLmXCol As Integer = If(includeIntercept, 1, 0)

        For Each effKey As String In effects
            Dim firstLmXCol = nextLmXCol
            Dim kind As String = "MainEffect"
            Dim baseKeys As List(Of String) = Nothing
            Dim degree As Integer = 1
            Dim coefName As String = Nothing
            Dim scale As PredictorScale = PredictorScale.Continuous
            Dim spec As TermSpec = Nothing

            If termSpecs IsNot Nothing AndAlso termSpecs.ContainsKey(effKey) AndAlso termSpecs(effKey) IsNot Nothing Then
                spec = termSpecs(effKey)
                kind = If(spec.Kind, "MainEffect")
                baseKeys = spec.BaseVarKeys
                degree = spec.Degree
                coefName = spec.DisplayNameForCoef
                scale = spec.Scale
            End If

            If baseKeys Is Nothing OrElse baseKeys.Count = 0 Then
                baseKeys = New List(Of String) From {effKey}
            End If

            If String.Equals(kind, "Polynomial", StringComparison.OrdinalIgnoreCase) Then
                Dim bk As String = baseKeys(0)

                If scale = PredictorScale.Categorical OrElse IsBaseVariableCategorical(bk, termSpecs) Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException($"Polynomial term '{effKey}' cannot be used with a categorical predictor."))
                End If

                If degree < 2 Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException($"Polynomial degree must be >=2 for term '{effKey}'."))
                End If

                If Not rawIndex.ContainsKey(bk) Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException($"Missing raw predictor '{bk}' required by polynomial term '{effKey}'."))
                End If

                Dim col As Integer = rawIndex(bk)
                Dim newCol = ExpandPower(rawMat, col, nRows, degree, predictorCols.Count, polynomialColumns)

                predictorCols.Add(newCol)
                Dim displayBase As String = If(baseDisplayNames.ContainsKey(bk), baseDisplayNames(bk), GetCoefBaseName(bk))
                predictorNames.Add(If(String.IsNullOrWhiteSpace(coefName), displayBase & "^" & degree.ToString(CultureInfo.InvariantCulture), coefName))

                Dim gName As String = displayBase
                If Not groups.ContainsKey(gName) Then groups(gName) = New List(Of Integer)
                groups(gName).Add(nextLmXCol)
                nextLmXCol += 1

            ElseIf String.Equals(kind, "Interaction", StringComparison.OrdinalIgnoreCase) Then
                If baseKeys.Count < 2 Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException($"Interaction term '{effKey}' must have at least 2 base variables."))
                End If

                For Each bk As String In baseKeys
                    If Not rawIndex.ContainsKey(bk) Then
                        CoreServices.Errors.LogAndThrow(New ArgumentException($"Missing raw predictor '{bk}' required by interaction term '{effKey}'."))
                    End If
                Next

                Dim interactionCols As List(Of InteractionColumnDefinition) =
                    BuildInteractionProductColumns(rawMat:=rawMat,
                                                   rawIndex:=rawIndex,
                                                   nRows:=nRows,
                                                   baseKeys:=baseKeys,
                                                   termSpecs:=termSpecs,
                                                   baseDisplayNames:=baseDisplayNames,
                                                   omitCategoricalReference:=includeIntercept)

                Dim resolvedInteractionName As String = MakeResolvedInteractionDisplayName(baseKeys, baseDisplayNames)
                Dim gName As String = If(String.IsNullOrWhiteSpace(coefName), resolvedInteractionName, coefName)
                If Not groups.ContainsKey(gName) Then groups(gName) = New List(Of Integer)

                For Each ic As InteractionColumnDefinition In interactionCols
                    predictorCols.Add(ic.Values)

                    Dim predName As String
                    If interactionCols.Count = 1 AndAlso Not String.IsNullOrWhiteSpace(coefName) Then
                        predName = coefName
                    Else
                        predName = ic.Name
                    End If

                    predictorNames.Add(predName)
                    groups(gName).Add(nextLmXCol)
                    nextLmXCol += 1
                Next

            Else
                'Main effect
                Dim bk As String = baseKeys(0)

                If Not rawIndex.ContainsKey(bk) Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException($"Missing raw predictor '{bk}' required by term '{effKey}'."))
                End If

                Dim col As Integer = rawIndex(bk)
                Dim baseName As String = If(String.IsNullOrWhiteSpace(coefName),
                                            If(baseDisplayNames.ContainsKey(bk), baseDisplayNames(bk), GetCoefBaseName(bk)),
                                            coefName)
                If Not groups.ContainsKey(baseName) Then groups(baseName) = New List(Of Integer)

                If scale = PredictorScale.Categorical Then
                    Dim levels As List(Of Double) = GetSortedDistinctLevels(rawMat, col, nRows)
                    If levels.Count < 2 Then
                        CoreServices.Errors.LogAndThrow(New ArgumentException($"Categorical predictor '{bk}' has fewer than 2 observed levels."))
                    End If

                    Dim refVal As Double = GetReferenceLevel(levels, spec)

                    For Each lev As Double In levels
                        If includeIntercept AndAlso lev = refVal Then Continue For

                        Dim newCol(nRows - 1) As Double
                        For i As Integer = 0 To nRows - 1
                            newCol(i) = If(rawMat(i, col) = lev, 1.0, 0.0)
                        Next

                        predictorCols.Add(newCol)
                        predictorNames.Add($"{baseName}[{lev}]")
                        groups(baseName).Add(nextLmXCol)
                        nextLmXCol += 1
                    Next

                Else
                    Dim newCol(nRows - 1) As Double
                    For i As Integer = 0 To nRows - 1
                        newCol(i) = rawMat(i, col)
                    Next

                    predictorCols.Add(newCol)
                    predictorNames.Add(baseName) 'predictorNames.Add(If(String.IsNullOrEmpty(coefName), baseName, coefName))
                    groups(baseName).Add(nextLmXCol)
                    nextLmXCol += 1
                End If
            End If
            If columnBases IsNot Nothing Then
                For column = firstLmXCol To nextLmXCol - 1
                    columnBases.Add(baseKeys.ToArray())
                Next
            End If
        Next

        'Materialize final [Y | expanded X]
        Dim pExpanded As Integer = predictorCols.Count
        ReDim outData(nRows - 1, pExpanded)
        ReDim outVarNames(pExpanded)

        outVarNames(0) = GetCoefBaseName(yKey)
        For i As Integer = 0 To nRows - 1
            outData(i, 0) = rawMat(i, 0)
        Next

        For j As Integer = 0 To predictorCols.Count - 1
            outVarNames(j + 1) = predictorNames(j)
            For i As Integer = 0 To nRows - 1
                outData(i, j + 1) = predictorCols(j)(i)
            Next
        Next

        outTermGroups = New Dictionary(Of String, Integer())(StringComparer.Ordinal)
        For Each kvp In groups
            outTermGroups(kvp.Key) = kvp.Value.Distinct().OrderBy(Function(z) z).ToArray()
        Next
    End Sub

    ''' <summary>
    ''' Extracts the variable‑suffix portion of a base effect key. Supports keys
    ''' that optionally contain a descriptive prefix followed by " | ".
    ''' </summary>
    ''' <param name="baseKey">
    ''' The full effect key from which the suffix should be extracted. May be
    ''' a simple name (e.g., "VarC") or a composite form (e.g., "Age | VarA").
    ''' </param>
    ''' <returns>
    ''' The suffix portion of the key.  
    ''' If the key contains the token " | ", the substring after the token is
    ''' returned; otherwise, the trimmed key itself is returned.  
    ''' Returns "var" when <paramref name="baseKey"/> is null or empty.
    ''' </returns>
    ''' <remarks>
    ''' This function does not validate the semantic meaning of the suffix; it
    ''' simply parses based on the presence of the " | " delimiter.
    ''' </remarks>
    Private Function ExtractVarSuffix(baseKey As String) As String
        If String.IsNullOrEmpty(baseKey) Then Return "var"

        'Base key examples:
        '  "Age | VarA"  -> suffix "VarA"
        '  "VarC"        -> suffix "VarC"
        Dim token As String = " | "
        Dim idx As Integer = baseKey.IndexOf(token, StringComparison.Ordinal)
        If idx >= 0 AndAlso idx + token.Length < baseKey.Length Then
            Return baseKey.Substring(idx + token.Length).Trim()
        End If

        Return baseKey.Trim()
    End Function

    Private Function BuildLmBaseDisplayNameMap(effectItems As IEnumerable,
                                           termSpecs As Dictionary(Of String, TermSpec)) As Dictionary(Of String, String)

        Dim out As New Dictionary(Of String, String)(StringComparer.Ordinal)

        If termSpecs IsNot Nothing Then
            For Each kvp As KeyValuePair(Of String, TermSpec) In termSpecs
                Dim spec As TermSpec = kvp.Value
                If spec Is Nothing OrElse spec.BaseVarKeys Is Nothing Then Continue For

                If spec.BaseVarDisplayNames IsNot Nothing AndAlso
                   spec.BaseVarDisplayNames.Count = spec.BaseVarKeys.Count Then
                    For i As Integer = 0 To spec.BaseVarKeys.Count - 1
                        Dim bk As String = If(spec.BaseVarKeys(i), String.Empty).Trim()
                        Dim displayName As String = If(spec.BaseVarDisplayNames(i), String.Empty).Trim()
                        If bk <> String.Empty AndAlso displayName <> String.Empty Then out(bk) = displayName
                    Next
                    Continue For
                End If

                If spec.BaseVarKeys.Count = 1 AndAlso Not String.IsNullOrWhiteSpace(spec.DisplayNameForCoef) Then
                    Dim bk As String = If(spec.BaseVarKeys(0), String.Empty).Trim()
                    If bk <> String.Empty Then out(bk) = spec.DisplayNameForCoef.Trim()
                End If
            Next
        End If

        Dim rawBaseKeys As List(Of String) = GetRequiredRawVarKeys(effectItems, termSpecs)

        Dim grouped = rawBaseKeys.GroupBy(Function(bk) GetCoefBaseName(bk), StringComparer.Ordinal)

        For Each grp In grouped
            Dim baseName As String = grp.Key
            Dim keys As List(Of String) = grp.ToList()

            If keys.Count = 1 Then
                If Not out.ContainsKey(keys(0)) Then out(keys(0)) = baseName
            Else
                Dim used As New HashSet(Of String)(StringComparer.Ordinal)

                For Each bk As String In keys
                    If out.ContainsKey(bk) Then Continue For

                    Dim candidate As String = baseName & " (" & ExtractVarSuffix(bk) & ")"
                    Dim finalName As String = candidate
                    Dim k As Integer = 2

                    While used.Contains(finalName)
                        finalName = candidate & " (" & k & ")"
                        k += 1
                    End While

                    used.Add(finalName)
                    out(bk) = finalName
                Next
            End If
        Next

        Return out
    End Function

    ''' <summary>
    ''' Materializes an arbitrary enumerable of effect keys into an ordered string list.
    ''' </summary>
    ''' <param name="items">
    ''' The source sequence whose items will be converted to strings in enumeration order.
    ''' </param>
    ''' <returns>
    ''' A list of string keys preserving the original enumeration order.
    ''' </returns>
    Private Function MaterializeStringList(items As IEnumerable) As List(Of String)
        Dim out As New List(Of String)

        If items Is Nothing Then Return out

        For Each obj As Object In items
            out.Add(Convert.ToString(obj, CultureInfo.CurrentCulture))
        Next

        Return out
    End Function

    ''' <summary>
    ''' Extracts the raw predictor matrix from a regression-style data object that stores
    ''' response in column 0 and imported raw predictor columns in columns 1..p.
    ''' </summary>
    ''' <param name="raw">
    ''' The imported regression data object containing response and raw predictors.
    ''' </param>
    ''' <param name="rawXKeys">
    ''' The ordered raw predictor keys expected to be present after the response column.
    ''' </param>
    ''' <returns>
    ''' A two-dimensional matrix containing only the raw predictor columns.
    ''' Returns <see langword="Nothing"/> when no raw predictors are required.
    ''' </returns>
    ''' <exception cref="ArgumentNullException">
    ''' Thrown when <paramref name="raw"/> is <see langword="Nothing"/>.
    ''' </exception>
    ''' <exception cref="ArgumentException">
    ''' Thrown when the imported column count does not match the expected
    ''' response-plus-raw-predictor layout.
    ''' </exception>
    Private Function ExtractRawPredictorMatrixFromRegressionData(raw As DataObj,
                                                                 rawXKeys As IEnumerable) As Double(,)
        If raw Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(raw)))

        Dim rawKeyList As List(Of String) = MaterializeStringList(rawXKeys)
        Dim pRaw As Integer = rawKeyList.Count

        If pRaw = 0 Then Return Nothing

        If raw.nCols <> pRaw + 1 Then
            CoreServices.Errors.LogAndThrow(
                New ArgumentException(
                    $"Regression data object contains {raw.nCols - 1} raw predictor column(s), but {pRaw} were expected."))
        End If

        Dim allData(,) As Double = raw.DataDbl
        Dim out(raw.nRows - 1, pRaw - 1) As Double

        For i As Integer = 0 To raw.nRows - 1
            For j As Integer = 0 To pRaw - 1
                out(i, j) = allData(i, j + 1)
            Next
        Next

        Return out
    End Function

    ''' <summary>
    ''' Builds the expanded predictor definitions and numeric columns for a regression model.
    ''' </summary>
    ''' <param name="rawX">
    ''' The raw imported predictor matrix only. Column order must match <paramref name="rawXKeys"/>.
    ''' </param>
    ''' <param name="rawXKeys">
    ''' The ordered raw predictor keys corresponding to the columns of <paramref name="rawX"/>.
    ''' </param>
    ''' <param name="effectItems">
    ''' The ordered authored effect list (for example, a ListBox item collection).
    ''' </param>
    ''' <param name="termSpecs">
    ''' The effect-specification dictionary describing main effects, polynomial terms,
    ''' interactions, and categorical predictors.
    ''' </param>
    ''' <param name="omitCategoricalReference">
    ''' If <see langword="True"/>, categorical predictors omit their reference level
    ''' when expanded; otherwise all observed levels are materialized.
    ''' </param>
    ''' <param name="outPredictorCols">
    ''' Returns the expanded predictor columns in model-matrix order.
    ''' </param>
    ''' <param name="outPredictorNames">
    ''' Returns the expanded predictor names aligned to <paramref name="outPredictorCols"/>.
    ''' </param>
    ''' <remarks>
    ''' This helper is regression-agnostic and intentionally does not prepend a response
    ''' column or create LinearModel-specific term groups.
    ''' </remarks>
    Private Sub BuildExpandedPredictorDefinitionLists(rawX(,) As Double,
                                                      rawXKeys As IEnumerable,
                                                      effectItems As IEnumerable,
                                                      termSpecs As Dictionary(Of String, TermSpec),
                                                      omitCategoricalReference As Boolean,
                                                      ByRef outPredictorCols As List(Of Double()),
                                                      ByRef outPredictorNames As List(Of String),
                                                      polynomialColumns As List(Of regression.LinearModelPolynomialColumn),
                                                      Optional columnEffects As List(Of String) = Nothing)

        If effectItems Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(effectItems)))

        Dim effects As List(Of String) = MaterializeStringList(effectItems)
        Dim rawKeyList As List(Of String) = MaterializeStringList(rawXKeys)

        Dim nRows As Integer = 0
        Dim rawColCount As Integer = 0

        If rawX IsNot Nothing Then
            nRows = rawX.GetLength(0)
            rawColCount = rawX.GetLength(1)
        End If

        If rawColCount <> rawKeyList.Count Then
            CoreServices.Errors.LogAndThrow(
                New ArgumentException(
                    $"Raw predictor matrix contains {rawColCount} column(s), but {rawKeyList.Count} raw key(s) were provided."))
        End If

        Dim baseDisplayNames As Dictionary(Of String, String) = BuildLmBaseDisplayNameMap(effects, termSpecs)
        Dim rawIndex As New Dictionary(Of String, Integer)(StringComparer.Ordinal)

        For j As Integer = 0 To rawKeyList.Count - 1
            rawIndex(rawKeyList(j)) = j
        Next

        outPredictorCols = New List(Of Double())
        outPredictorNames = New List(Of String)

        For Each effKey As String In effects
            Dim firstColumn As Integer = outPredictorCols.Count
            Dim kind As String = "MainEffect"
            Dim baseKeys As List(Of String) = Nothing
            Dim degree As Integer = 1
            Dim coefName As String = Nothing
            Dim scale As PredictorScale = PredictorScale.Continuous
            Dim spec As TermSpec = Nothing

            If termSpecs IsNot Nothing AndAlso termSpecs.ContainsKey(effKey) AndAlso termSpecs(effKey) IsNot Nothing Then
                spec = termSpecs(effKey)
                kind = If(spec.Kind, "MainEffect")
                baseKeys = spec.BaseVarKeys
                degree = spec.Degree
                coefName = spec.DisplayNameForCoef
                scale = spec.Scale
            End If

            If baseKeys Is Nothing OrElse baseKeys.Count = 0 Then
                baseKeys = New List(Of String) From {effKey}
            End If

            If String.Equals(kind, "Polynomial", StringComparison.OrdinalIgnoreCase) Then
                Dim bk As String = baseKeys(0)

                If scale = PredictorScale.Categorical OrElse IsBaseVariableCategorical(bk, termSpecs) Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException($"Polynomial term '{effKey}' cannot be used with a categorical predictor."))
                End If

                If degree < 2 Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException($"Polynomial degree must be >=2 for term '{effKey}'."))
                End If

                If Not rawIndex.ContainsKey(bk) Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException($"Missing raw predictor '{bk}' required by polynomial term '{effKey}'."))
                End If

                Dim col As Integer = rawIndex(bk)
                Dim newCol = ExpandPower(rawX, col, nRows, degree, outPredictorCols.Count, polynomialColumns)

                outPredictorCols.Add(newCol)

                Dim displayBase As String = If(baseDisplayNames.ContainsKey(bk),
                                               baseDisplayNames(bk),
                                               GetCoefBaseName(bk))
                outPredictorNames.Add(If(String.IsNullOrWhiteSpace(coefName), displayBase & "^" & degree.ToString(CultureInfo.InvariantCulture), coefName))

            ElseIf String.Equals(kind, "Interaction", StringComparison.OrdinalIgnoreCase) Then
                If baseKeys.Count < 2 Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException($"Interaction term '{effKey}' must have at least 2 base variables."))
                End If

                For Each bk As String In baseKeys
                    If Not rawIndex.ContainsKey(bk) Then
                        CoreServices.Errors.LogAndThrow(New ArgumentException($"Missing raw predictor '{bk}' required by interaction term '{effKey}'."))
                    End If
                Next

                Dim interactionCols As List(Of InteractionColumnDefinition) =
                    BuildInteractionProductColumns(rawMat:=rawX,
                                                   rawIndex:=rawIndex,
                                                   nRows:=nRows,
                                                   baseKeys:=baseKeys,
                                                   termSpecs:=termSpecs,
                                                   baseDisplayNames:=baseDisplayNames,
                                                   omitCategoricalReference:=omitCategoricalReference)

                Dim resolvedInteractionName As String = MakeResolvedInteractionDisplayName(baseKeys, baseDisplayNames)

                For Each ic As InteractionColumnDefinition In interactionCols
                    outPredictorCols.Add(ic.Values)

                    Dim predName As String
                    If interactionCols.Count = 1 AndAlso Not String.IsNullOrWhiteSpace(coefName) Then
                        predName = coefName
                    Else
                        predName = ic.Name
                    End If

                    outPredictorNames.Add(predName)
                Next

            Else
                Dim bk As String = baseKeys(0)

                If Not rawIndex.ContainsKey(bk) Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException($"Missing raw predictor '{bk}' required by term '{effKey}'."))
                End If

                Dim col As Integer = rawIndex(bk)
                Dim baseName As String = If(String.IsNullOrWhiteSpace(coefName),
                                            If(baseDisplayNames.ContainsKey(bk), baseDisplayNames(bk), GetCoefBaseName(bk)),
                                            coefName)

                If scale = PredictorScale.Categorical Then
                    For Each lev As Double In CodedCategoricalLevels(rawX, col, nRows, spec, bk, omitCategoricalReference)

                        Dim newCol(nRows - 1) As Double
                        For i As Integer = 0 To nRows - 1
                            newCol(i) = If(rawX(i, col) = lev, 1.0, 0.0)
                        Next

                        outPredictorCols.Add(newCol)
                        outPredictorNames.Add($"{baseName}[{LevelLabel(spec, lev)}]")
                    Next

                Else
                    Dim newCol(nRows - 1) As Double
                    For i As Integer = 0 To nRows - 1
                        newCol(i) = rawX(i, col)
                    Next

                    outPredictorCols.Add(newCol)
                    outPredictorNames.Add(baseName)
                End If
            End If
            If columnEffects IsNot Nothing Then
                For column As Integer = firstColumn To outPredictorCols.Count - 1
                    columnEffects.Add(effKey)
                Next
            End If
        Next
    End Sub

    ''' <summary>
    ''' Builds an expanded predictor matrix from imported raw predictor columns and
    ''' authored effect specifications.
    ''' </summary>
    ''' <param name="rawX">
    ''' The raw imported predictor matrix only. Column order must match <paramref name="rawXKeys"/>.
    ''' </param>
    ''' <param name="rawXKeys">
    ''' The ordered raw predictor keys corresponding to the columns of <paramref name="rawX"/>.
    ''' </param>
    ''' <param name="effectItems">
    ''' The ordered authored effect list.
    ''' </param>
    ''' <param name="termSpecs">
    ''' The term-specification dictionary describing how each effect should expand.
    ''' </param>
    ''' <param name="omitCategoricalReference">
    ''' If <see langword="True"/>, categorical predictors omit their reference level.
    ''' </param>
    ''' <param name="outX">
    ''' Returns the expanded predictor matrix, or <see langword="Nothing"/> when no
    ''' predictors are produced.
    ''' </param>
    ''' <param name="outPredictorNames">
    ''' Returns the expanded predictor names aligned to <paramref name="outX"/>.
    ''' </param>
    Public Sub BuildExpandedPredictorMatrix(rawX(,) As Double,
                                            rawXKeys As IEnumerable,
                                            effectItems As IEnumerable,
                                            termSpecs As Dictionary(Of String, TermSpec),
                                            omitCategoricalReference As Boolean,
                                            ByRef outX(,) As Double,
                                            ByRef outPredictorNames() As String)
        BuildExpandedPredictorMatrix(rawX, rawXKeys, effectItems, termSpecs, omitCategoricalReference,
                                     outX, outPredictorNames, Nothing)
    End Sub

    Public Sub BuildExpandedPredictorMatrix(rawX(,) As Double,
                                            rawXKeys As IEnumerable,
                                            effectItems As IEnumerable,
                                            termSpecs As Dictionary(Of String, TermSpec),
                                            omitCategoricalReference As Boolean,
                                            ByRef outX(,) As Double,
                                            ByRef outPredictorNames() As String,
                                            polynomialColumns As List(Of regression.LinearModelPolynomialColumn))
        BuildExpandedPredictorMatrix(rawX, rawXKeys, effectItems, termSpecs, omitCategoricalReference,
                                     outX, outPredictorNames, polynomialColumns, Nothing)
    End Sub

    ''' <summary>Optionally retains the authored effect key for each expanded column.</summary>
    Public Sub BuildExpandedPredictorMatrix(rawX(,) As Double,
                                            rawXKeys As IEnumerable,
                                            effectItems As IEnumerable,
                                            termSpecs As Dictionary(Of String, TermSpec),
                                            omitCategoricalReference As Boolean,
                                            ByRef outX(,) As Double,
                                            ByRef outPredictorNames() As String,
                                            polynomialColumns As List(Of regression.LinearModelPolynomialColumn),
                                            columnEffects As List(Of String))

        Dim predictorCols As List(Of Double()) = Nothing
        Dim predictorNames As List(Of String) = Nothing

        BuildExpandedPredictorDefinitionLists(rawX:=rawX,
                                              rawXKeys:=rawXKeys,
                                              effectItems:=effectItems,
                                              termSpecs:=termSpecs,
                                              omitCategoricalReference:=omitCategoricalReference,
                                              outPredictorCols:=predictorCols,
                                              outPredictorNames:=predictorNames,
                                              polynomialColumns:=polynomialColumns,
                                              columnEffects:=columnEffects)

        outPredictorNames = predictorNames.ToArray()

        If predictorCols.Count = 0 Then
            outX = Nothing
            Exit Sub
        End If

        Dim nRows As Integer = predictorCols(0).Length
        Dim pExpanded As Integer = predictorCols.Count

        ReDim outX(nRows - 1, pExpanded - 1)

        For j As Integer = 0 To pExpanded - 1
            For i As Integer = 0 To nRows - 1
                outX(i, j) = predictorCols(j)(i)
            Next
        Next
    End Sub

    ''' <summary>Counts GLM coefficients over the frozen raw data without building predictor columns.</summary>
    Public Function CountGlmParameters(raw(,) As Double, rawKeys As IEnumerable(Of String),
                                       effectKeys As IEnumerable(Of String), specs As Dictionary(Of String, TermSpec),
                                       includeIntercept As Boolean, maximumColumns As Integer) As Integer
        Dim indices = rawKeys.Select(Function(key, index) New With {.Key = key, .Index = index}).
            ToDictionary(Function(item) item.Key, Function(item) item.Index, StringComparer.Ordinal)
        Dim count = If(includeIntercept, 1, 0)
        For Each effect In effectKeys
            Dim spec = specs(effect)
            Dim width As Integer = 1
            If String.Equals(spec.Kind, "Interaction", StringComparison.OrdinalIgnoreCase) Then
                For Each key In spec.BaseVarKeys
                    Dim factor = GetCategoricalTermSpecForBase(key, specs)
                    If factor Is Nothing Then Continue For
                    Dim levels = CodedCategoricalLevels(raw, indices(key), raw.GetLength(0), factor, key, includeIntercept)
                    If levels.Count = 0 OrElse width > (maximumColumns - count) \ levels.Count Then
                        Throw New ArgumentException("The expanded model design exceeds the column limit. Reduce the number of terms or factor levels.")
                    End If
                    width *= levels.Count
                Next
            ElseIf spec.Scale = PredictorScale.Categorical Then
                Dim key = spec.BaseVarKeys(0)
                width = CodedCategoricalLevels(raw, indices(key), raw.GetLength(0), spec, key, includeIntercept).Count
            End If
            If width > maximumColumns - count Then Throw New ArgumentException(
                "The expanded model design exceeds the column limit. Reduce the number of terms or factor levels.")
            count += width
        Next
        Return count
    End Function

    Private Function CodedCategoricalLevels(raw(,) As Double, column As Integer, rows As Integer, spec As TermSpec,
                                            key As String, omitReference As Boolean) As List(Of Double)
        Dim levels = GetCategoricalLevelsForExpansion(raw, column, rows, spec, key)
        If omitReference Then levels.Remove(GetReferenceLevel(levels, spec))
        Return levels
    End Function

    Private Function ExpandPower(raw(,) As Double, column As Integer, rows As Integer, degree As Integer,
                                 predictorIndex As Integer, polynomialColumns As List(Of regression.LinearModelPolynomialColumn)) As Double()
        Dim expanded(rows - 1) As Double
        If polynomialColumns Is Nothing Then
            For row As Integer = 0 To rows - 1
                expanded(row) = PowInt(raw(row, column), degree)
            Next
            Return expanded
        End If
        Dim input(rows - 1) As Double
        For row As Integer = 0 To rows - 1
            input(row) = raw(row, column)
        Next
        Dim term As New regression.LinearModelPolynomialColumn(predictorIndex, degree, input)
        For row As Integer = 0 To rows - 1
            expanded(row) = term.Evaluate(row).Value
        Next
        polynomialColumns.Add(term)
        Return expanded
    End Function

    ''' <summary>
    ''' Builds a regression data matrix in the form [Y | expanded X] from a data object
    ''' that already contains the response in column 0 and only raw predictors thereafter.
    ''' </summary>
    ''' <param name="raw">
    ''' The imported regression data object.
    ''' </param>
    ''' <param name="yKey">
    ''' The response variable key to use when naming the first output column.
    ''' </param>
    ''' <param name="effectItems">
    ''' The ordered authored effect list.
    ''' </param>
    ''' <param name="termSpecs">
    ''' The term-specification dictionary describing effect expansion.
    ''' </param>
    ''' <param name="omitCategoricalReference">
    ''' If <see langword="True"/>, categorical predictors omit their reference level.
    ''' </param>
    ''' <param name="outData">
    ''' Returns the materialized matrix [Y | expanded X].
    ''' </param>
    ''' <param name="outVarNames">
    ''' Returns the variable names aligned to <paramref name="outData"/>.
    ''' </param>
    Public Sub BuildExpandedRegressionDataMatrix(raw As DataObj,
                                                 yKey As String,
                                                 effectItems As IEnumerable,
                                                 termSpecs As Dictionary(Of String, TermSpec),
                                                 omitCategoricalReference As Boolean,
                                                 ByRef outData(,) As Double,
                                                 ByRef outVarNames() As String)

        If raw Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(raw)))

        Dim rawKeyList As List(Of String) = GetRequiredRawVarKeys(effectItems, termSpecs)
        Dim rawX(,) As Double = ExtractRawPredictorMatrixFromRegressionData(raw, rawKeyList)
        Dim expandedX(,) As Double = Nothing
        Dim expandedNames() As String = Nothing
        Dim rawMat(,) As Double = raw.DataDbl
        Dim nRows As Integer = raw.nRows

        BuildExpandedPredictorMatrix(rawX:=rawX,
                                     rawXKeys:=rawKeyList,
                                     effectItems:=effectItems,
                                     termSpecs:=termSpecs,
                                     omitCategoricalReference:=omitCategoricalReference,
                                     outX:=expandedX,
                                     outPredictorNames:=expandedNames)

        Dim pExpanded As Integer = If(expandedNames Is Nothing, 0, expandedNames.Length)

        ReDim outData(nRows - 1, pExpanded)
        ReDim outVarNames(pExpanded)

        outVarNames(0) = GetCoefBaseName(yKey)

        For i As Integer = 0 To nRows - 1
            outData(i, 0) = rawMat(i, 0)
        Next

        If pExpanded > 0 Then
            For j As Integer = 0 To pExpanded - 1
                outVarNames(j + 1) = expandedNames(j)
                For i As Integer = 0 To nRows - 1
                    outData(i, j + 1) = expandedX(i, j)
                Next
            Next
        End If
    End Sub

    ''' <summary>
    ''' Returns the expanded predictor names for a raw predictor matrix and authored effect set.
    ''' </summary>
    ''' <param name="rawX">
    ''' The raw imported predictor matrix only.
    ''' </param>
    ''' <param name="rawXKeys">
    ''' The ordered raw predictor keys corresponding to the columns of <paramref name="rawX"/>.
    ''' </param>
    ''' <param name="effectItems">
    ''' The ordered authored effect list.
    ''' </param>
    ''' <param name="termSpecs">
    ''' The term-specification dictionary describing effect expansion.
    ''' </param>
    ''' <param name="omitCategoricalReference">
    ''' If <see langword="True"/>, categorical predictors omit their reference level.
    ''' </param>
    ''' <returns>
    ''' The expanded predictor names in model-matrix order.
    ''' </returns>
    Public Function GetExpandedPredictorNames(rawX(,) As Double,
                                              rawXKeys As IEnumerable,
                                              effectItems As IEnumerable,
                                              termSpecs As Dictionary(Of String, TermSpec),
                                              omitCategoricalReference As Boolean) As String()

        Dim expandedX(,) As Double = Nothing
        Dim expandedNames() As String = Nothing

        BuildExpandedPredictorMatrix(rawX:=rawX,
                                     rawXKeys:=rawXKeys,
                                     effectItems:=effectItems,
                                     termSpecs:=termSpecs,
                                     omitCategoricalReference:=omitCategoricalReference,
                                     outX:=expandedX,
                                     outPredictorNames:=expandedNames)

        Return If(expandedNames, New String() {})
    End Function

    ''' <summary>
    ''' Returns the expanded predictor names for a regression-style data object that
    ''' stores response in column 0 and raw predictors thereafter.
    ''' </summary>
    ''' <param name="raw">
    ''' The imported regression data object.
    ''' </param>
    ''' <param name="effectItems">
    ''' The ordered authored effect list.
    ''' </param>
    ''' <param name="termSpecs">
    ''' The term-specification dictionary describing effect expansion.
    ''' </param>
    ''' <param name="omitCategoricalReference">
    ''' If <see langword="True"/>, categorical predictors omit their reference level.
    ''' </param>
    ''' <returns>
    ''' The expanded predictor names in model-matrix order.
    ''' </returns>
    Public Function GetExpandedPredictorNames(raw As DataObj,
                                              effectItems As IEnumerable,
                                              termSpecs As Dictionary(Of String, TermSpec),
                                              omitCategoricalReference As Boolean) As String()

        If raw Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(raw)))

        Dim rawKeyList As List(Of String) = GetRequiredRawVarKeys(effectItems, termSpecs)
        Dim rawX(,) As Double = ExtractRawPredictorMatrixFromRegressionData(raw, rawKeyList)

        Return GetExpandedPredictorNames(rawX:=rawX,
                                         rawXKeys:=rawKeyList,
                                         effectItems:=effectItems,
                                         termSpecs:=termSpecs,
                                         omitCategoricalReference:=omitCategoricalReference)
    End Function


    ''' <summary>
    ''' Build custom term groups for LinearModel.Fit() term-wise ANOVA.
    ''' Column indices refer to the design matrix X inside LinearModel (i.e. include intercept shift).
    ''' 
    ''' Grouping rule:
    '''  - MainEffect/Polynomial: grouped by base variable (GetCoefBaseName(baseKey)), so Age + Age^2 -> one term.
    '''  - Interaction: one term per interaction (DisplayNameForCoef by default).
    ''' </summary>
    Public Function BuildCustomTermGroupsForLm(effectItems As IEnumerable,
                                           termSpecs As Dictionary(Of String, TermSpec),
                                           includeIntercept As Boolean,
                                           Optional rawBaseDisplayNames As IDictionary(Of String, String) = Nothing) As Dictionary(Of String, Integer())

        Dim groups As New Dictionary(Of String, List(Of Integer))(StringComparer.Ordinal)
        Dim colOffset As Integer = If(includeIntercept, 1, 0)

        'Optional: include intercept group
        If includeIntercept Then
            groups("Intercept") = New List(Of Integer) From {0}
        End If

        'For interaction-name collision handling
        Dim usedGroupNames As New HashSet(Of String)(StringComparer.Ordinal)
        If includeIntercept Then usedGroupNames.Add("Intercept")

        Dim effects As New List(Of String)
        For Each obj As Object In effectItems
            effects.Add(Convert.ToString(obj, CultureInfo.CurrentCulture))
        Next

        Dim baseDisplayNames As New Dictionary(Of String, String)(StringComparer.Ordinal)
        If rawBaseDisplayNames IsNot Nothing Then
            For Each kvp As KeyValuePair(Of String, String) In rawBaseDisplayNames
                Dim resolvedName As String = If(kvp.Value, String.Empty).Trim()
                If resolvedName = String.Empty Then resolvedName = GetCoefBaseName(kvp.Key)
                baseDisplayNames(kvp.Key) = resolvedName
            Next
        End If

        For e As Integer = 0 To effects.Count - 1
            Dim effKey As String = effects(e)
            Dim xCol As Integer = e + colOffset

            Dim kind As String = "MainEffect"
            Dim baseKeys As List(Of String) = Nothing
            Dim coefName As String = Nothing

            If termSpecs IsNot Nothing AndAlso termSpecs.ContainsKey(effKey) AndAlso termSpecs(effKey) IsNot Nothing Then
                Dim spec As TermSpec = termSpecs(effKey)
                kind = If(spec.Kind, "MainEffect")
                baseKeys = spec.BaseVarKeys
                coefName = spec.DisplayNameForCoef
            End If

            If baseKeys Is Nothing OrElse baseKeys.Count = 0 Then
                baseKeys = New List(Of String) From {effKey}
            End If

            Dim groupName As String

            If String.Equals(kind, "Interaction", StringComparison.OrdinalIgnoreCase) Then
                'Interaction term name for ANOVA
                If String.IsNullOrEmpty(coefName) Then
                    coefName = MakeResolvedInteractionDisplayName(baseKeys, baseDisplayNames)
                End If
                groupName = coefName

                'Ensure unique group name
                If usedGroupNames.Contains(groupName) Then
                    Dim k As Integer = 2
                    Dim candidate As String = $"{groupName} ({k})"
                    While usedGroupNames.Contains(candidate)
                        k += 1
                        candidate = $"{groupName} ({k})"
                    End While
                    groupName = candidate
                End If

            Else
                'MainEffect or Polynomial -> group by the user-facing base variable name (so poly joins main)
                Dim baseKey As String = baseKeys(0)
                Dim baseDisplayName As String = Nothing

                If baseDisplayNames.ContainsKey(baseKey) Then
                    baseDisplayName = baseDisplayNames(baseKey)
                ElseIf Not String.IsNullOrWhiteSpace(coefName) AndAlso Not String.Equals(kind, "Polynomial", StringComparison.OrdinalIgnoreCase) Then
                    baseDisplayName = coefName
                Else
                    baseDisplayName = GetCoefBaseName(baseKey)
                End If

                If String.IsNullOrWhiteSpace(baseDisplayName) Then
                    baseDisplayName = GetCoefBaseName(baseKey)
                End If

                groupName = baseDisplayName
            End If

            usedGroupNames.Add(groupName)

            If Not groups.ContainsKey(groupName) Then groups(groupName) = New List(Of Integer)
            groups(groupName).Add(xCol)
        Next

        'Convert lists to arrays
        Dim out As New Dictionary(Of String, Integer())(StringComparer.Ordinal)
        For Each kvp In groups
            Dim arr As Integer() = kvp.Value.Distinct().OrderBy(Function(z) z).ToArray()
            out(kvp.Key) = arr
        Next

        Return out
    End Function

    Public Function BuildCategoricalReferenceFootnotesForLm(raw As glmData,
                                                    effectItems As IEnumerable,
                                                    termSpecs As Dictionary(Of String, TermSpec),
                                                    includeIntercept As Boolean,
                                                    Optional rawBaseDisplayNames As IDictionary(Of String, String) = Nothing) As List(Of String)

        Dim notes As New List(Of String)

        If raw Is Nothing OrElse effectItems Is Nothing OrElse termSpecs Is Nothing Then
            Return notes
        End If

        Dim rawMat(,) As Double = raw.DataDbl
        Dim rawXKeys As List(Of String) = GetRequiredRawVarKeys(effectItems, termSpecs)
        Dim rawIndex As New Dictionary(Of String, Integer)(StringComparer.Ordinal)

        For j As Integer = 0 To rawXKeys.Count - 1
            rawIndex(rawXKeys(j)) = j + 1
        Next

        Dim baseDisplayNames As New Dictionary(Of String, String)(StringComparer.Ordinal)
        If rawBaseDisplayNames IsNot Nothing Then
            For Each kvp As KeyValuePair(Of String, String) In rawBaseDisplayNames
                Dim resolvedName As String = If(kvp.Value, String.Empty).Trim()
                If resolvedName = String.Empty Then resolvedName = GetCoefBaseName(kvp.Key)
                baseDisplayNames(kvp.Key) = resolvedName
            Next
        End If
        If baseDisplayNames.Count = 0 Then
            baseDisplayNames = BuildLmBaseDisplayNameMap(effectItems, termSpecs)
        End If
        Dim seen As New HashSet(Of String)(StringComparer.Ordinal)

        For Each obj As Object In effectItems
            Dim effKey As String = Convert.ToString(obj, CultureInfo.CurrentCulture)

            If Not termSpecs.ContainsKey(effKey) Then Continue For
            Dim spec As TermSpec = termSpecs(effKey)
            If spec Is Nothing Then Continue For
            If spec.Scale <> PredictorScale.Categorical Then Continue For
            If spec.BaseVarKeys Is Nothing OrElse spec.BaseVarKeys.Count = 0 Then Continue For

            Dim bk As String = spec.BaseVarKeys(0)
            If seen.Contains(bk) Then Continue For
            seen.Add(bk)

            If Not rawIndex.ContainsKey(bk) Then Continue For

            Dim displayName As String = If(baseDisplayNames.ContainsKey(bk), baseDisplayNames(bk), GetCoefBaseName(bk))
            Dim levels As List(Of Double) = GetSortedDistinctLevels(rawMat, rawIndex(bk), raw.nRows)

            If includeIntercept Then
                Dim refVal As Double = GetReferenceLevel(levels, spec)
                notes.Add($"Categorical predictor (Factor): {displayName}; reference level = {refVal}.")
            Else
                notes.Add($"Categorical predictor (Factor): {displayName}; model fit without intercept, so no reference level was omitted.")
            End If
        Next

        Return notes
    End Function

    ''' <summary>
    ''' Internal design-column definition used when expanding interactions.
    ''' </summary>
    Private Class InteractionColumnDefinition
        Public Property Values As Double()
        Public Property Name As String
    End Class

    ''' <summary>
    ''' Returns the categorical main-effect TermSpec associated with a base variable.
    ''' </summary>
    ''' <remarks>
    ''' Interaction TermSpecs can contain several base variables and, in the UI path, may have
    ''' Scale=Categorical when any component is categorical.  They must not be used to classify
    ''' every component of the interaction as categorical.  Only explicit or hidden categorical
    ''' main-effect TermSpecs identify a base variable as categorical.
    ''' </remarks>
    Private Function GetCategoricalTermSpecForBase(baseKey As String,
                                                   termSpecs As Dictionary(Of String, TermSpec)) As TermSpec
        If termSpecs Is Nothing Then Return Nothing

        Dim catKey As String = MakeCategoricalEffectKey(baseKey)
        If termSpecs.ContainsKey(catKey) Then
            Dim direct As TermSpec = termSpecs(catKey)
            If direct IsNot Nothing AndAlso
               String.Equals(direct.Kind, "MainEffect", StringComparison.OrdinalIgnoreCase) AndAlso
               direct.Scale = PredictorScale.Categorical AndAlso
               direct.BaseVarKeys IsNot Nothing AndAlso
               direct.BaseVarKeys.Count = 1 AndAlso
               String.Equals(direct.BaseVarKeys(0), baseKey, StringComparison.Ordinal) Then
                Return direct
            End If
        End If

        For Each kvp In termSpecs
            Dim spec As TermSpec = kvp.Value
            If spec Is Nothing OrElse spec.BaseVarKeys Is Nothing Then Continue For
            If Not String.Equals(spec.Kind, "MainEffect", StringComparison.OrdinalIgnoreCase) Then Continue For
            If spec.Scale <> PredictorScale.Categorical Then Continue For
            If spec.BaseVarKeys.Count <> 1 Then Continue For
            If String.Equals(spec.BaseVarKeys(0), baseKey, StringComparison.Ordinal) Then Return spec
        Next

        Return Nothing
    End Function

    ''' <summary>
    ''' Expands one base variable into the set of columns used in an interaction term.
    ''' Continuous variables contribute one raw column.  Categorical variables contribute
    ''' dummy columns, omitting the reference level when requested.
    ''' </summary>
    Private Function BuildBaseColumnsForInteraction(rawMat(,) As Double,
                                                    rawIndex As Dictionary(Of String, Integer),
                                                    nRows As Integer,
                                                    baseKey As String,
                                                    termSpecs As Dictionary(Of String, TermSpec),
                                                    baseDisplayNames As Dictionary(Of String, String),
                                                    omitCategoricalReference As Boolean) As List(Of InteractionColumnDefinition)
        If Not rawIndex.ContainsKey(baseKey) Then
            CoreServices.Errors.LogAndThrow(New ArgumentException($"Missing raw predictor '{baseKey}' required by interaction term."))
        End If

        Dim out As New List(Of InteractionColumnDefinition)
        Dim col As Integer = rawIndex(baseKey)
        Dim displayBase As String = If(baseDisplayNames IsNot Nothing AndAlso baseDisplayNames.ContainsKey(baseKey),
                                       baseDisplayNames(baseKey),
                                       GetCoefBaseName(baseKey))

        Dim catSpec As TermSpec = GetCategoricalTermSpecForBase(baseKey, termSpecs)

        If catSpec Is Nothing Then
            Dim values(nRows - 1) As Double
            For i As Integer = 0 To nRows - 1
                values(i) = rawMat(i, col)
            Next

            out.Add(New InteractionColumnDefinition With {
                    .Values = values,
                    .Name = displayBase
                })
            Return out
        End If

        For Each lev As Double In CodedCategoricalLevels(rawMat, col, nRows, catSpec, baseKey, omitCategoricalReference)

            Dim values(nRows - 1) As Double
            For i As Integer = 0 To nRows - 1
                values(i) = If(rawMat(i, col) = lev, 1.0, 0.0)
            Next

            out.Add(New InteractionColumnDefinition With {
                .Values = values,
                .Name = displayBase & "[" & LevelLabel(catSpec, lev) & "]"
            })
        Next

        If out.Count = 0 Then
            CoreServices.Errors.LogAndThrow(New ArgumentException($"Categorical predictor '{baseKey}' produced no interaction columns after reference-level omission."))
        End If

        Return out
    End Function

    Private Function LevelLabel(spec As TermSpec, level As Double) As String
        Dim label As String = Nothing
        If spec IsNot Nothing AndAlso spec.CategoricalLevelLabels IsNot Nothing AndAlso
            spec.CategoricalLevelLabels.TryGetValue(level, label) Then Return label
        Return level.ToString(CultureInfo.CurrentCulture)
    End Function

    ''' <summary>
    ''' Builds all product columns for an interaction term.  For continuous*continuous this returns
    ''' one product column.  For categorical*continuous it returns one column per non-reference level.
    ''' For categorical*categorical it returns all dummy-product combinations.
    ''' </summary>
    Private Function BuildInteractionProductColumns(rawMat(,) As Double,
                                                    rawIndex As Dictionary(Of String, Integer),
                                                    nRows As Integer,
                                                    baseKeys As List(Of String),
                                                    termSpecs As Dictionary(Of String, TermSpec),
                                                    baseDisplayNames As Dictionary(Of String, String),
                                                    omitCategoricalReference As Boolean) As List(Of InteractionColumnDefinition)
        If baseKeys Is Nothing OrElse baseKeys.Count < 2 Then
            CoreServices.Errors.LogAndThrow(New ArgumentException("Interaction terms require at least two base variables."))
        End If

        Dim factorSets As New List(Of List(Of InteractionColumnDefinition))
        For Each bk As String In baseKeys
            factorSets.Add(BuildBaseColumnsForInteraction(rawMat:=rawMat,
                                                          rawIndex:=rawIndex,
                                                          nRows:=nRows,
                                                          baseKey:=bk,
                                                          termSpecs:=termSpecs,
                                                          baseDisplayNames:=baseDisplayNames,
                                                          omitCategoricalReference:=omitCategoricalReference))
        Next

        Dim startValues(nRows - 1) As Double
        For i As Integer = 0 To nRows - 1
            startValues(i) = 1.0
        Next

        Dim out As New List(Of InteractionColumnDefinition)
        BuildInteractionProductColumnsRecursive(factorSets:=factorSets,
                                                depth:=0,
                                                currentValues:=startValues,
                                                currentNames:=New List(Of String),
                                                out:=out)
        Return out
    End Function

    ''' <summary>
    ''' Recursive product-builder for interaction columns.
    ''' </summary>
    Private Sub BuildInteractionProductColumnsRecursive(factorSets As List(Of List(Of InteractionColumnDefinition)),
                                                        depth As Integer,
                                                        currentValues() As Double,
                                                        currentNames As List(Of String),
                                                        out As List(Of InteractionColumnDefinition))
        If depth = factorSets.Count Then
            out.Add(New InteractionColumnDefinition With {
                    .Values = DirectCast(currentValues.Clone(), Double()),
                    .Name = String.Join(":", currentNames.ToArray())
                })
            Exit Sub
        End If

        For Each candidate As InteractionColumnDefinition In factorSets(depth)
            Dim nextValues(currentValues.Length - 1) As Double
            For i As Integer = 0 To currentValues.Length - 1
                nextValues(i) = currentValues(i) * candidate.Values(i)
            Next

            Dim nextNames As New List(Of String)(currentNames)
            nextNames.Add(candidate.Name)

            BuildInteractionProductColumnsRecursive(factorSets:=factorSets,
                                                    depth:=depth + 1,
                                                    currentValues:=nextValues,
                                                    currentNames:=nextNames,
                                                    out:=out)
        Next
    End Sub

End Module
