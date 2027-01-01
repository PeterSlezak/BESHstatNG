Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

Public Enum RegressionGenerationIssue
    AuthoredMainsRequired
    EmptyPool
    InvalidPool
    InvalidDegree
    DegreeDisabled
    ProposalLimit
    ScopeLimit
    IdentityLimit
    InvalidIdentity
End Enum

Public NotInheritable Class RegressionGenerationException
    Inherits ArgumentException

    Friend Sub New(issue As RegressionGenerationIssue, message As String, ParamArray arguments As Object())
        MyBase.New(message)
        Me.Issue = issue
        Me.Arguments = Array.AsReadOnly(arguments)
    End Sub

    Public ReadOnly Property Issue As RegressionGenerationIssue
    Public ReadOnly Property Arguments As IReadOnlyList(Of Object)
End Class

Public NotInheritable Class RegressionGenerationOptions
    Public Const MaximumSupportedDegree As Integer = 16
    Public Const MaximumScopeTerms As Integer = 2048
    Private Const MaximumProposals As Integer = 10000

    Public Sub New(pairs As Boolean, triples As Boolean, powers As Boolean, Optional degree As Integer = 2,
                   Optional pool As IEnumerable(Of String) = Nothing, Optional retainedParents As IEnumerable(Of String) = Nothing)
        If degree < 2 OrElse degree > MaximumSupportedDegree Then Throw New RegressionGenerationException(
            RegressionGenerationIssue.InvalidDegree, "Choose a maximum polynomial degree from 2 to 16.", 2, MaximumSupportedDegree)
        If Not powers AndAlso degree <> 2 Then Throw New RegressionGenerationException(
            RegressionGenerationIssue.DegreeDisabled, "Enable polynomial generation before changing its maximum degree.")
        Me.Pairs = pairs OrElse triples
        Me.Triples = triples
        Me.Powers = powers
        Me.Degree = degree
        Me.Pool = If(pool Is Nothing, Nothing, ReadIds(pool))
        Me.RetainedParents = ReadIds(If(retainedParents, Array.Empty(Of String)()))
    End Sub

    Public ReadOnly Property Pairs As Boolean
    Public ReadOnly Property Triples As Boolean
    Public ReadOnly Property Powers As Boolean
    Public ReadOnly Property Degree As Integer
    Public ReadOnly Property Pool As IReadOnlyList(Of String)
    Public ReadOnly Property RetainedParents As IReadOnlyList(Of String)
    Public ReadOnly Property Active As Boolean
        Get
            Return Pairs OrElse Powers OrElse RetainedParents.Count <> 0
        End Get
    End Property

    Friend Sub CheckProposals(predictors As Integer, continuous As Integer)
        ' Decimal covers the cubic intermediate even for an Int32-sized input.
        Dim p = CDec(predictors)
        Dim count = If(Pairs AndAlso p >= 2D, p * (p - 1D) / 2D, 0D) +
            If(Triples AndAlso p >= 3D, p * (p - 1D) * (p - 2D) / 6D, 0D) +
            If(Powers, CDec(continuous) * (Degree - 1), 0D)
        If count > MaximumProposals Then Throw New RegressionGenerationException(RegressionGenerationIssue.ProposalLimit,
            "Automatic generation exceeds 10,000 potential additions. Narrow the generation pool or lower the degree.", count, MaximumProposals)
    End Sub

    Private Shared Function ReadIds(ids As IEnumerable(Of String)) As IReadOnlyList(Of String)
        Dim values = ids.Take(MaximumScopeTerms + 1).ToArray()
        If values.Length > MaximumScopeTerms OrElse values.Any(Function(id) String.IsNullOrEmpty(id) OrElse id.Length > 2048) OrElse
            values.Distinct(StringComparer.Ordinal).Count() <> values.Length Then Throw New RegressionGenerationException(
                RegressionGenerationIssue.InvalidIdentity, "Invalid generation identities.")
        Return Array.AsReadOnly(values)
    End Function
End Class

Public NotInheritable Class RegressionCandidateScope
    Private Sub New(model As RegressionEffectModel, pool As IEnumerable(Of RegressionAuthoredEffect),
                    generated As IEnumerable(Of RegressionAuthoredEffect), generation As RegressionGenerationOptions)
        Me.Model = model
        Me.Pool = Array.AsReadOnly(pool.ToArray())
        Me.Generated = Array.AsReadOnly(generated.ToArray())
        Me.Generation = generation
    End Sub

    Public ReadOnly Property Model As RegressionEffectModel
    Public ReadOnly Property Pool As IReadOnlyList(Of RegressionAuthoredEffect)
    Public ReadOnly Property Generated As IReadOnlyList(Of RegressionAuthoredEffect)
    Public ReadOnly Property Generation As RegressionGenerationOptions

    Public Shared Function MainEffects(manual As RegressionEffectModel) As IReadOnlyList(Of RegressionAuthoredEffect)
        Return Array.AsReadOnly(manual.Effects.Where(Function(effect)
            Dim spec = effect.Spec
            Return spec IsNot Nothing AndAlso spec.Kind = "MainEffect" AndAlso spec.BaseVarKeys IsNot Nothing AndAlso spec.BaseVarKeys.Count = 1
        End Function).ToArray())
    End Function

    Public Shared Function Create(manual As RegressionEffectModel, options As RegressionGenerationOptions,
                                  Optional cancellation As CancellationToken = Nothing) As RegressionCandidateScope
        cancellation.ThrowIfCancellationRequested()
        Dim main = MainEffects(manual)
        If options Is Nothing OrElse Not options.Active Then Return New RegressionCandidateScope(manual, main, {}, Nothing)
        Dim keys = New HashSet(Of String)(If(options.Pool, main.Select(Function(effect) effect.Spec.BaseVarKeys(0))), StringComparer.Ordinal)
        Dim pool = main.Where(Function(effect) keys.Contains(effect.Spec.BaseVarKeys(0))).ToArray()
        If pool.Length <> keys.Count OrElse pool.Select(Function(effect) effect.Spec.BaseVarKeys(0)).Distinct(StringComparer.Ordinal).Count() <> pool.Length Then
            Throw New RegressionGenerationException(RegressionGenerationIssue.InvalidPool, "Choose a generation pool of unique authored main effects.")
        End If
        If pool.Length = 0 AndAlso (options.Pairs OrElse options.Powers) Then
            If main.Count = 0 Then Throw New RegressionGenerationException(
                RegressionGenerationIssue.AuthoredMainsRequired, "Add main effects in the model builder before generating terms.")
            Throw New RegressionGenerationException(RegressionGenerationIssue.EmptyPool, "Select at least one predictor for term generation.")
        End If
        Dim continuous = pool.Where(Function(effect) effect.Spec.Scale = PredictorScale.Continuous).ToArray()
        options.CheckProposals(pool.Length, continuous.Length)
        If manual.Effects.Count > RegressionGenerationOptions.MaximumScopeTerms Then Throw ScopeLimit()
        Dim generated As New List(Of RegressionAuthoredEffect)
        Dim seen As New HashSet(Of String)(manual.Effects.Select(Function(effect) Identity(effect.Spec)), StringComparer.Ordinal)
        Dim captions As New HashSet(Of String)(manual.Effects.Select(Function(effect) effect.Spec?.DisplayNameForCoef), StringComparer.Ordinal)
        Dim byBase = main.GroupBy(Function(effect) effect.Spec.BaseVarKeys(0), StringComparer.Ordinal).
            ToDictionary(Function(group) group.Key, Function(group) group.First().Spec, StringComparer.Ordinal)
        Dim effectPositions = manual.Effects.Select(Function(effect, index) New With {effect.Key, .Position = index}).
            ToLookup(Function(entry) entry.Key, Function(entry) entry.Position, StringComparer.Ordinal)
        Dim positions = main.GroupBy(Function(effect) effect.Spec.BaseVarKeys(0), StringComparer.Ordinal).
            ToDictionary(Function(group) group.Key, Function(group) effectPositions(group.First().Key).First(), StringComparer.Ordinal)
        Dim retained As New HashSet(Of String)(options.RetainedParents, StringComparer.Ordinal)
        Dim append As Action(Of String, String(), Integer) =
            Sub(kind As String, bases As String(), degree As Integer)
                cancellation.ThrowIfCancellationRequested()
                Array.Sort(bases, StringComparer.Ordinal)
                Dim id = If(kind = "Polynomial", RegressionDesignCore.MakePolynomialEffectKey(bases(0), degree),
                    RegressionDesignCore.MakeInteractionEffectKey(bases))
                Dim names = bases.Select(Function(rawKey) If(byBase(rawKey).BaseVarDisplayNames?.FirstOrDefault(),
                    byBase(rawKey).DisplayNameForCoef)).ToList()
                Dim caption = If(kind = "Polynomial", names(0) & "^" & degree.ToString(CultureInfo.InvariantCulture), String.Join(":", names))
                Dim spec As New TermSpec With {.Kind = kind, .BaseVarKeys = bases.ToList(), .BaseVarDisplayNames = names,
                    .Degree = degree, .Order = manual.Effects.Count + generated.Count,
                    .Scale = If(bases.Any(Function(rawKey) byBase(rawKey).Scale = PredictorScale.Categorical), PredictorScale.Categorical, PredictorScale.Continuous)}
                If Not seen.Add(Identity(spec)) Then Return
                If spec.Order >= RegressionGenerationOptions.MaximumScopeTerms Then Throw ScopeLimit()
                If id.Length > 2048 Then Throw New RegressionGenerationException(
                    RegressionGenerationIssue.IdentityLimit, "An effect identity exceeds 2,048 characters.", 2048)
                If Not captions.Add(caption) Then caption &= " [" & id & "]"
                spec.DisplayNameForCoef = caption
                generated.Add(New RegressionAuthoredEffect(id, spec))
            End Sub

        Dim predictors = pool.Select(Function(effect) effect.Spec.BaseVarKeys(0)).ToArray()
        ' Keep required pieces of the previous overlay when a manual term still depends on them.
        If retained.Count > 0 Then
            For Each effect In manual.Effects
                cancellation.ThrowIfCancellationRequested()
                Dim spec = effect.Spec
                If spec Is Nothing OrElse spec.BaseVarKeys Is Nothing OrElse Not spec.BaseVarKeys.All(Function(key) byBase.ContainsKey(key)) Then Continue For
                RestoreParents(spec.Kind, spec.BaseVarKeys.ToArray(), spec.Degree, retained, append, cancellation)
            Next
        End If
        If options.Pairs Then
            For i = 0 To predictors.Length - 2
                For j = i + 1 To predictors.Length - 1
                    append("Interaction", {predictors(i), predictors(j)}, 1)
                Next
            Next
        End If
        If options.Triples Then
            For i = 0 To predictors.Length - 3
                For j = i + 1 To predictors.Length - 2
                    For k = j + 1 To predictors.Length - 1
                        append("Interaction", {predictors(i), predictors(j), predictors(k)}, 1)
                    Next
                Next
            Next
        End If
        If options.Powers Then
            For degree = 2 To options.Degree
                For Each effect In continuous
                    append("Polynomial", {effect.Spec.BaseVarKeys(0)}, degree)
                Next
            Next
        End If
        Dim ordered = generated.OrderBy(Function(effect) If(effect.Spec.Kind = "Interaction", 0, 1)).
            ThenBy(Function(effect) effect.Spec.BaseVarKeys.Count).
            ThenBy(Function(effect) effect.Spec.Degree).
            ThenBy(Function(effect) effect.Spec.BaseVarKeys.Select(Function(key) positions(key)).OrderBy(Function(position) position).ToArray(),
                   Comparer(Of Integer()).Create(AddressOf ComparePositions)).
            Select(Function(effect, index)
                Dim spec = effect.Spec
                spec.Order = manual.Effects.Count + index
                Return New RegressionAuthoredEffect(effect.Key, spec)
            End Function).ToArray()
        Return New RegressionCandidateScope(New RegressionEffectModel(manual.Effects.Concat(ordered), manual.IncludeIntercept), pool, ordered, options)
    End Function

    Private Shared Function ScopeLimit() As RegressionGenerationException
        Return New RegressionGenerationException(RegressionGenerationIssue.ScopeLimit, "The selection scope exceeds 2,048 effects.",
                                                 RegressionGenerationOptions.MaximumScopeTerms)
    End Function

    Private Shared Function ComparePositions(left As Integer(), right As Integer()) As Integer
        For i = 0 To Math.Min(left.Length, right.Length) - 1
            Dim comparison = left(i).CompareTo(right(i))
            If comparison <> 0 Then Return comparison
        Next
        Return left.Length.CompareTo(right.Length)
    End Function

    Private Shared Sub RestoreParents(kind As String, bases As String(), degree As Integer, retained As HashSet(Of String),
                                     append As Action(Of String, String(), Integer), cancellation As CancellationToken)
        cancellation.ThrowIfCancellationRequested()
        If kind = "Polynomial" Then
            For power = 2 To Math.Min(degree - 1, RegressionGenerationOptions.MaximumSupportedDegree)
                If retained.Contains(RegressionDesignCore.MakePolynomialEffectKey(bases(0), power)) Then append(kind, {bases(0)}, power)
            Next
        ElseIf kind = "Interaction" AndAlso bases.Length > 2 Then
            For i = 0 To bases.Length - 1
                Dim index = i
                Dim parent = bases.Where(Function(key, j) j <> index).OrderBy(Function(key) key, StringComparer.Ordinal).ToArray()
                If retained.Contains(RegressionDesignCore.MakeInteractionEffectKey(parent)) Then
                    RestoreParents(kind, parent, 1, retained, append, cancellation)
                    append(kind, parent, 1)
                End If
            Next
        End If
    End Sub

    Friend Shared Function Identity(spec As TermSpec) As String
        If spec Is Nothing OrElse spec.BaseVarKeys Is Nothing Then Throw New ArgumentException("The authored effect has no valid definition.")
        Return Identity(spec.Kind, spec.BaseVarKeys, spec.Degree)
    End Function

    Friend Shared Function Identity(kind As String, bases As IEnumerable(Of String), degree As Integer) As String
        Return kind & "/" & degree.ToString(CultureInfo.InvariantCulture) & "/" &
            String.Concat(bases.Distinct(StringComparer.Ordinal).OrderBy(Function(key) key, StringComparer.Ordinal).
                Select(Function(key) key.Length.ToString(CultureInfo.InvariantCulture) & ":" & key))
    End Function

    Public Function CountColumns(levelCounts As IReadOnlyDictionary(Of String, Integer), ByRef estimated As Boolean) As Decimal
        estimated = False
        Dim factors = New HashSet(Of String)(MainEffects(Model).Where(Function(effect) effect.Spec.Scale = PredictorScale.Categorical).
            Select(Function(effect) effect.Spec.BaseVarKeys(0)), StringComparer.Ordinal)
        Dim total As Decimal = 0D
        For Each effect In Model.Effects
            Dim width As Decimal = 1D
            For Each key In effect.Spec.BaseVarKeys
                If Not factors.Contains(key) Then Continue For
                Dim levels As Integer
                If levelCounts Is Nothing OrElse Not levelCounts.TryGetValue(key, levels) Then
                    estimated = True
                    levels = 2
                End If
                width *= Math.Max(0, levels - If(Model.IncludeIntercept, 1, 0))
                If width > Integer.MaxValue Then Return CDec(Integer.MaxValue) + 1D
            Next
            total += width
        Next
        Return total
    End Function
End Class
