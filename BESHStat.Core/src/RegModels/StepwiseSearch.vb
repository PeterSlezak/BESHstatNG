Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.AppInfrastructure

Namespace regression
    Public Enum StepwiseDirection
        Forward
        Backward
        Both
    End Enum

    Public Enum StepwiseCriterion
        Aic
        Bic
        CustomPenalty
        Aicc
        AdjustedRSquared
        Threshold
    End Enum

    Public Enum StepwiseStop
        NoImprovement
        NoLegalMoves
        InvalidStart
        IncompleteNeighborhood
        FitBudget
        StepLimit
        Cycle
    End Enum

    Public NotInheritable Class StepwiseOptions
        Public Sub New(direction As StepwiseDirection, Optional criterion As StepwiseCriterion = StepwiseCriterion.Aic,
                       Optional forced As IEnumerable(Of String) = Nothing, Optional start As IEnumerable(Of String) = Nothing,
                       Optional penalty As Double = 2.0R, Optional entry As Double = 0.05R, Optional removal As Double = 0.1R,
                       Optional maximumSteps As Integer = 1000, Optional fitBudget As Integer = 1000,
                       Optional fullTrace As Boolean = False)
            Me.New(direction, False, criterion, forced, start, penalty, entry, removal, maximumSteps, fitBudget, fullTrace)
        End Sub

        Public Sub New(direction As StepwiseDirection, blockEntry As Boolean, Optional criterion As StepwiseCriterion = StepwiseCriterion.Aic,
                       Optional forced As IEnumerable(Of String) = Nothing, Optional start As IEnumerable(Of String) = Nothing,
                       Optional penalty As Double = 2.0R, Optional entry As Double = 0.05R, Optional removal As Double = 0.1R,
                       Optional maximumSteps As Integer = 1000, Optional fitBudget As Integer = 1000,
                       Optional fullTrace As Boolean = False)
            If Not [Enum].IsDefined(GetType(StepwiseDirection), direction) OrElse
                Not [Enum].IsDefined(GetType(StepwiseCriterion), criterion) Then Throw New ArgumentException("Choose a recognized direction and criterion.")
            If blockEntry AndAlso direction = StepwiseDirection.Backward Then
                Throw New ArgumentException("Hierarchical block entry requires Forward or Both directions.")
            End If
            If criterion = StepwiseCriterion.CustomPenalty AndAlso (Not NumericGuards.IsFinite(penalty) OrElse penalty <= 0.0R) Then
                Throw New ArgumentException("Enter a finite, positive coefficient penalty.")
            End If
            If criterion = StepwiseCriterion.Threshold AndAlso
                Not (entry > 0.0R AndAlso entry < 1.0R AndAlso removal > 0.0R AndAlso removal < 1.0R AndAlso
                     (direction <> StepwiseDirection.Both OrElse entry < removal)) Then
                Throw New ArgumentException("Enter thresholds between 0 and 1. For both directions, entry must be lower than removal.")
            End If
            If maximumSteps < 1 OrElse maximumSteps > 1000 OrElse fitBudget < 1 OrElse fitBudget > 10000 Then
                Throw New ArgumentException("Use 1 to 1,000 accepted steps and 1 to 10,000 candidate fits.")
            End If
            Me.Direction = direction
            Me.Criterion = criterion
            Me.Forced = Array.AsReadOnly(If(forced, Enumerable.Empty(Of String)()).ToArray())
            Me.Start = If(start Is Nothing, Nothing, Array.AsReadOnly(start.ToArray()))
            Me.Penalty = penalty
            Me.Entry = entry
            Me.Removal = removal
            Me.MaximumSteps = maximumSteps
            Me.FitBudget = fitBudget
            Me.FullTrace = fullTrace
            Me.BlockEntry = blockEntry
        End Sub

        Public ReadOnly Property Direction As StepwiseDirection
        Public ReadOnly Property Criterion As StepwiseCriterion
        Public ReadOnly Property Forced As IReadOnlyList(Of String)
        Public ReadOnly Property Start As IReadOnlyList(Of String)
        Public ReadOnly Property Penalty As Double
        Public ReadOnly Property Entry As Double
        Public ReadOnly Property Removal As Double
        Public ReadOnly Property MaximumSteps As Integer
        Public ReadOnly Property FitBudget As Integer
        Public ReadOnly Property FullTrace As Boolean
        Public ReadOnly Property BlockEntry As Boolean
    End Class

    Public NotInheritable Class StepwiseTerm
        Public Sub New(id As String, parents As IEnumerable(Of String))
            If String.IsNullOrEmpty(id) Then Throw New ArgumentException("Each term must have an identity.")
            Me.Id = id
            Me.Parents = Array.AsReadOnly(parents.ToArray())
        End Sub
        Public ReadOnly Property Id As String
        Public ReadOnly Property Parents As IReadOnlyList(Of String)
    End Class

    Public NotInheritable Class StepwiseMove
        Friend Sub New(stepNumber As Integer, term As String, adding As Boolean, terms As String(),
                       fit As RegressionFitEvaluation, score As Double, difference As Double, df As Integer,
                       statistic As Double, probability As Double, reason As String, Optional addedTerms As String() = Nothing)
            Me.StepNumber = stepNumber
            Me.Term = term
            Me.Adding = adding
            Me.Terms = Array.AsReadOnly(terms)
            Me.Fit = fit
            Me.Score = score
            Me.Difference = difference
            Me.Degrees = df
            Me.Statistic = statistic
            Me.Probability = probability
            Me.Reason = reason
            Me.AddedTerms = Array.AsReadOnly(If(addedTerms, If(adding AndAlso fit IsNot Nothing, {term}, Array.Empty(Of String)())))
        End Sub
        Public ReadOnly Property StepNumber As Integer
        Public ReadOnly Property Term As String
        Public ReadOnly Property Adding As Boolean
        Public ReadOnly Property Terms As IReadOnlyList(Of String)
        Public ReadOnly Property Fit As RegressionFitEvaluation
        Public ReadOnly Property Score As Double
        Public ReadOnly Property Difference As Double
        Public ReadOnly Property Degrees As Integer
        Public ReadOnly Property Statistic As Double
        Public ReadOnly Property Probability As Double
        Public ReadOnly Property Reason As String
        Public ReadOnly Property AddedTerms As IReadOnlyList(Of String)
    End Class

    Public NotInheritable Class StepwiseResult
        Friend Sub New(path As List(Of StepwiseMove), trace As List(Of StepwiseMove), stopReason As StepwiseStop, fits As Integer, hits As Integer,
                       omittedTrace As Integer)
            Me.Path = path.AsReadOnly()
            Me.Trace = trace.AsReadOnly()
            Me.StopReason = stopReason
            Me.FitAttempts = fits
            Me.CacheHits = hits
            Me.OmittedTraceEntries = omittedTrace
        End Sub
        Public ReadOnly Property Path As IReadOnlyList(Of StepwiseMove)
        Public ReadOnly Property Trace As IReadOnlyList(Of StepwiseMove)
        Public ReadOnly Property StopReason As StepwiseStop
        Public ReadOnly Property FitAttempts As Integer
        Public ReadOnly Property CacheHits As Integer
        Public ReadOnly Property OmittedTraceEntries As Integer
        Public ReadOnly Property Complete As Boolean
            Get
                Return StopReason = StepwiseStop.NoImprovement OrElse StopReason = StepwiseStop.NoLegalMoves
            End Get
        End Property
    End Class

    ''' <summary>One deterministic search on a caller-owned frozen cohort.</summary>
    Public NotInheritable Class StepwiseSearch
        Private Const TieTolerance As Double = 1.0E-8R
        Private Const MaximumTraceEntries As Integer = 5000
        Private Const AiccSampleRequirement As String = "AICc requires n > K + 1."
        Private ReadOnly options As StepwiseOptions
        Private ReadOnly upper As StepwiseTerm()
        Private ReadOnly evaluator As Func(Of IReadOnlyList(Of String), RegressionFitEvaluation)
        Private ReadOnly cancellation As CancellationToken
        Private ReadOnly progress As Action(Of Integer)
        Private ReadOnly fits As New Dictionary(Of String, RegressionFitEvaluation)(StringComparer.Ordinal)
        Private hits As Integer
        Private omittedTrace As Integer

        Private Sub New(upper As StepwiseTerm(), options As StepwiseOptions,
                        evaluator As Func(Of IReadOnlyList(Of String), RegressionFitEvaluation),
                        cancellation As CancellationToken, progress As Action(Of Integer))
            Me.upper = upper
            Me.options = options
            Me.evaluator = evaluator
            Me.cancellation = cancellation
            Me.progress = progress
        End Sub

        Public Shared Function Run(upper As IEnumerable(Of StepwiseTerm), includeIntercept As Boolean, options As StepwiseOptions,
                                   evaluator As Func(Of IReadOnlyList(Of String), RegressionFitEvaluation),
                                   Optional cancellation As CancellationToken = Nothing,
                                   Optional progress As Action(Of Integer) = Nothing) As StepwiseResult
            If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
            Return New StepwiseSearch(upper.ToArray(), options, evaluator, cancellation, progress).Search(includeIntercept)
        End Function

        Private Function ValidateScope(includeIntercept As Boolean, ByRef forced As HashSet(Of String)) As HashSet(Of String)
            Dim all = upper.Select(Function(term) term.Id).ToArray()
            If all.Distinct(StringComparer.Ordinal).Count() <> all.Length Then Throw New ArgumentException("The upper model contains duplicate effect identities.")
            forced = Scope(options.Forced, all, "protected")
            Dim starting = Scope(If(options.Start, If(options.Direction = StepwiseDirection.Forward, options.Forced, all)), all, "starting")
            If Not forced.IsSubsetOf(starting) Then Throw New ArgumentException("Include every protected term in the starting model.")
            If Not includeIntercept AndAlso forced.Count = 0 Then Throw New ArgumentException("Protect an estimable nonempty lower model when the intercept is off.")
            CheckHierarchy(New HashSet(Of String)(all, StringComparer.Ordinal), "candidate")
            CheckHierarchy(forced, "protected")
            CheckHierarchy(starting, "starting")

            Return starting
        End Function

        Public Shared Function InitialTerms(upper As IEnumerable(Of StepwiseTerm), includeIntercept As Boolean,
                                            options As StepwiseOptions) As String()
            Dim engine As New StepwiseSearch(upper.ToArray(), options, Nothing, Nothing, Nothing)
            Dim protectedTerms As HashSet(Of String) = Nothing
            Return engine.Ordered(engine.ValidateScope(includeIntercept, protectedTerms))
        End Function

        Private Function Search(includeIntercept As Boolean) As StepwiseResult
            Dim forced As HashSet(Of String) = Nothing
            Dim starting = ValidateScope(includeIntercept, forced)
            Dim path As New List(Of StepwiseMove)
            Dim trace As New List(Of StepwiseMove)
            Dim start = Ordered(starting)
            Dim first = Fit(start)
            Dim current As New StepwiseMove(0, Nothing, False, start, first, Score(first), Double.NaN, 0,
                                            Double.NaN, Double.NaN, FitFault(first))
            path.Add(current)
            If current.Reason IsNot Nothing Then Return Finish(path, trace, StepwiseStop.InvalidStart)
            ' The protected lower scope must itself be estimable when it can never use an intercept.
            If Not includeIntercept AndAlso Not starting.SetEquals(forced) Then
                Dim lower = Fit(Ordered(forced))
                If lower Is Nothing Then Return Finish(path, trace, StepwiseStop.FitBudget)
                If lower.Failure IsNot Nothing OrElse lower.Rank <= 0 Then
                    Throw New ArgumentException("The protected lower model is inestimable. " & lower.Failure)
                End If
            End If
            Dim visited As New HashSet(Of String)(StringComparer.Ordinal) From {Key(start)}
            Dim termsById = If(options.BlockEntry, upper.ToDictionary(Function(term) term.Id, StringComparer.Ordinal), Nothing)
            For stepNumber As Integer = 1 To options.MaximumSteps
                cancellation.ThrowIfCancellationRequested()
                Dim present As New HashSet(Of String)(current.Terms, StringComparer.Ordinal)
                Dim best As StepwiseMove = Nothing
                Dim unresolved = False, legal = False
                Dim proposed = If(options.BlockEntry, New HashSet(Of String)(StringComparer.Ordinal), Nothing)
                If options.FullTrace Then Record(trace, New StepwiseMove(stepNumber, Nothing, False, current.Terms.ToArray(),
                    current.Fit, current.Score, 0.0R, 0, Double.NaN, Double.NaN, Nothing))
                Dim deletionFirst = options.Criterion = StepwiseCriterion.Threshold AndAlso options.Direction = StepwiseDirection.Both
                For pass As Integer = 0 To If(deletionFirst, 1, 0)
                    For Each term In upper
                        cancellation.ThrowIfCancellationRequested()
                        Dim adding = Not present.Contains(term.Id)
                        If deletionFirst AndAlso adding <> (pass = 1) Then Continue For
                        If (adding AndAlso options.Direction = StepwiseDirection.Backward) OrElse
                            (Not adding AndAlso options.Direction = StepwiseDirection.Forward) Then Continue For
                        Dim blocked As String = Nothing
                        If adding AndAlso Not options.BlockEntry Then
                            Dim missing = term.Parents.Where(Function(parent) Not present.Contains(parent)).ToArray()
                            If missing.Length > 0 Then blocked = "Requires " & String.Join(", ", missing)
                        ElseIf Not adding Then
                            If forced.Contains(term.Id) Then
                                blocked = "Protected term."
                            ElseIf upper.Any(Function(child) present.Contains(child.Id) AndAlso child.Parents.Contains(term.Id)) Then
                                blocked = "Required by a retained term."
                            End If
                        End If
                        If blocked IsNot Nothing Then
                            If options.FullTrace Then Record(trace, New StepwiseMove(stepNumber, term.Id, adding, current.Terms.ToArray(),
                                Nothing, Double.NaN, Double.NaN, 0, Double.NaN, Double.NaN, blocked))
                            Continue For
                        End If
                        legal = True
                        Dim added As String() = Nothing
                        Dim terms As String()
                        If adding AndAlso options.BlockEntry Then
                            terms = WithAncestors(present, term, termsById)
                            added = terms.Where(Function(id) Not present.Contains(id)).ToArray()
                        Else
                            terms = If(adding, Ordered(present.Concat({term.Id})), Ordered(present.Where(Function(id) id <> term.Id)))
                        End If
                        If proposed IsNot Nothing AndAlso Not proposed.Add(Key(terms)) Then Continue For
                        Dim candidate = Fit(terms)
                        If candidate Is Nothing Then Return Finish(path, trace, StepwiseStop.FitBudget)
                        Dim move = Compare(stepNumber, current.Fit, candidate, term.Id, adding, terms, added)
                        If options.FullTrace OrElse move.Reason IsNot Nothing Then Record(trace, move)
                        If move.Reason IsNot Nothing Then
                            If Not AiccOutsideSample(candidate) OrElse candidate.Failure IsNot Nothing OrElse
                                (added IsNot Nothing AndAlso added.Length > 1 AndAlso move.Reason <> AiccSampleRequirement) Then unresolved = True
                        ElseIf Improves(move, best) Then
                            best = move
                        End If
                    Next
                    If unresolved Then Return Finish(path, trace, StepwiseStop.IncompleteNeighborhood)
                    If best IsNot Nothing Then Exit For
                Next
                If best Is Nothing Then Return Finish(path, trace, If(legal, StepwiseStop.NoImprovement, StepwiseStop.NoLegalMoves))
                If Not visited.Add(Key(best.Terms)) Then Return Finish(path, trace, StepwiseStop.Cycle)
                current = best
                path.Add(current)
            Next
            Return Finish(path, trace, StepwiseStop.StepLimit)
        End Function

        Private Function Scope(ids As IEnumerable(Of String), all As String(), caption As String) As HashSet(Of String)
            Dim values = ids.ToArray()
            Dim unique As New HashSet(Of String)(values, StringComparer.Ordinal)
            If unique.Count <> values.Length OrElse Not unique.IsSubsetOf(all) Then
                Throw New ArgumentException("The " & caption & " scope has duplicate or unknown terms. Refresh the scope from the authored effects.")
            End If
            Return unique
        End Function

        Private Sub CheckHierarchy(scope As HashSet(Of String), caption As String)
            For Each term In upper
                If Not scope.Contains(term.Id) Then Continue For
                Dim missing = term.Parents.Where(Function(parent) Not scope.Contains(parent)).ToArray()
                If missing.Length > 0 Then Throw New ArgumentException("In the " & caption & " model, " & term.Id &
                    " requires " & String.Join(", ", missing) & ". Add the missing parent terms or remove the dependent term.")
            Next
        End Sub

        Private Function Ordered(ids As IEnumerable(Of String)) As String()
            Dim keys As New HashSet(Of String)(ids, StringComparer.Ordinal)
            Return upper.Where(Function(term) keys.Contains(term.Id)).Select(Function(term) term.Id).ToArray()
        End Function

        Private Function WithAncestors(present As HashSet(Of String), target As StepwiseTerm,
                                       termsById As Dictionary(Of String, StepwiseTerm)) As String()
            Dim model As New HashSet(Of String)(present, StringComparer.Ordinal)
            Dim remaining As New Stack(Of String)
            remaining.Push(target.Id)
            While remaining.Count > 0
                cancellation.ThrowIfCancellationRequested()
                Dim id = remaining.Pop()
                If Not model.Add(id) Then Continue While
                For Each parent In termsById(id).Parents
                    remaining.Push(parent)
                Next
            End While
            Return Ordered(model)
        End Function

        Private Shared Function Key(terms As IEnumerable(Of String)) As String
            Return String.Concat(terms.Select(Function(id) id.Length.ToString(CultureInfo.InvariantCulture) & ":" & id))
        End Function

        Private Function Fit(terms As String()) As RegressionFitEvaluation
            cancellation.ThrowIfCancellationRequested()
            Dim modelKey = Key(terms)
            Dim result As RegressionFitEvaluation = Nothing
            If fits.TryGetValue(modelKey, result) Then
                hits += 1
                Return result
            End If
            If fits.Count >= options.FitBudget Then Return Nothing
            result = evaluator(Array.AsReadOnly(terms))
            cancellation.ThrowIfCancellationRequested()
            fits.Add(modelKey, result)
            progress?.Invoke(fits.Count)
            Return result
        End Function

        Private Function Finish(path As List(Of StepwiseMove), trace As List(Of StepwiseMove), reason As StepwiseStop) As StepwiseResult
            cancellation.ThrowIfCancellationRequested()
            Return New StepwiseResult(path, trace, reason, fits.Count, hits, omittedTrace)
        End Function

        Private Sub Record(trace As List(Of StepwiseMove), move As StepwiseMove)
            If trace.Count < MaximumTraceEntries Then
                trace.Add(move)
            Else
                omittedTrace += 1
            End If
        End Sub

        Private Function AiccOutsideSample(fit As RegressionFitEvaluation) As Boolean
            Return options.Criterion = StepwiseCriterion.Aicc AndAlso fit.Observations <= fit.ParameterCount + 1
        End Function

        Private Function FitFault(fit As RegressionFitEvaluation) As String
            If fit.Failure IsNot Nothing Then Return fit.Failure
            If AiccOutsideSample(fit) Then Return AiccSampleRequirement
            If options.Criterion <> StepwiseCriterion.Threshold AndAlso Not NumericGuards.IsFinite(Score(fit)) Then
                Return "The criterion is undefined, including zero RSS or unavailable likelihood."
            End If
            If options.Criterion = StepwiseCriterion.Threshold AndAlso Not NumericGuards.IsFinite(fit.LogLikelihood) Then
                Return "A regular finite fit is required for a nested test."
            End If
            Return Nothing
        End Function

        Private Function Penalty(fit As RegressionFitEvaluation) As Double
            Select Case options.Criterion
                Case StepwiseCriterion.Bic
                    Return Math.Log(fit.Observations) * fit.ParameterCount
                Case StepwiseCriterion.CustomPenalty
                    Return options.Penalty * fit.ParameterCount
                Case StepwiseCriterion.Aicc
                    Dim k = CDbl(fit.ParameterCount)
                    Return 2.0R * k + 2.0R * k * (k + 1.0R) / (fit.Observations - k - 1.0R)
                Case Else
                    Return 2.0R * fit.ParameterCount
            End Select
        End Function

        Private Function Score(fit As RegressionFitEvaluation) As Double
            If fit.Failure IsNot Nothing OrElse options.Criterion = StepwiseCriterion.Threshold OrElse AiccOutsideSample(fit) Then Return Double.NaN
            If options.Criterion = StepwiseCriterion.AdjustedRSquared Then
                If Not NumericGuards.IsFinite(fit.LogTotalSum) Then Return Double.NaN
                Return 1.0R - Math.Exp(fit.LogResidualSum - fit.LogTotalSum) * (fit.Observations - 1.0R) / fit.ResidualDegrees
            End If
            Return -2.0R * fit.LogLikelihood + Penalty(fit)
        End Function

        Private Function Compare(stepNumber As Integer, current As RegressionFitEvaluation, candidate As RegressionFitEvaluation,
                                 term As String, adding As Boolean, terms As String(), added As String()) As StepwiseMove
            Dim reason = FitFault(candidate)
            Dim df = If(adding, candidate.Rank - current.Rank, current.Rank - candidate.Rank)
            Dim block = added IsNot Nothing AndAlso added.Length > 1
            If reason Is Nothing OrElse (block AndAlso reason = AiccSampleRequirement) Then
                If candidate.Observations <> current.Observations Then
                    reason = "The estimation cohort changed."
                ElseIf df <= 0 OrElse (block AndAlso df < added.Length) Then
                    reason = "The move did not change rank in the expected direction."
                End If
            End If
            Dim scoreValue = Score(candidate), difference = Double.NaN, statistic = Double.NaN, probability = Double.NaN
            If reason Is Nothing Then
                Dim gaussian = NumericGuards.IsFinite(current.LogResidualSum) AndAlso NumericGuards.IsFinite(candidate.LogResidualSum)
                Dim devianceChange = If(gaussian, current.Observations * (candidate.LogResidualSum - current.LogResidualSum),
                    -2.0R * (candidate.LogLikelihood - current.LogLikelihood))
                If options.Criterion = StepwiseCriterion.Threshold Then
                    Dim full = If(adding, candidate, current), reduced = If(adding, current, candidate)
                    Dim lr = If(adding, -devianceChange, devianceChange)
                    If lr < -TieTolerance Then
                        reason = "The larger fit is worse than its nested reduced fit."
                    ElseIf gaussian AndAlso full.ResidualDegrees <= 0 AndAlso block Then
                        reason = "The nested test is undefined."
                    ElseIf gaussian Then
                        Dim delta = Math.Max(0.0R, reduced.LogResidualSum - full.LogResidualSum)
                        ' exp(delta) - 1 without cancellation near zero.
                        Dim relative = If(delta < 0.00001R, delta * (1.0R + delta * (0.5R + delta / 6.0R)), Math.Exp(delta) - 1.0R)
                        statistic = relative * full.ResidualDegrees / df
                        probability = distributions.F_RT(statistic, df, full.ResidualDegrees)
                    Else
                        statistic = Math.Max(0.0R, lr)
                        probability = PoissonLogDiagnostics.Survival(statistic, df)
                    End If
                    If reason Is Nothing AndAlso (Not NumericGuards.IsFinite(probability) OrElse
                        (block AndAlso Not NumericGuards.IsFinite(statistic))) Then reason = "The nested test is undefined."
                ElseIf options.Criterion = StepwiseCriterion.AdjustedRSquared Then
                    difference = scoreValue - Score(current)
                Else
                    difference = devianceChange + Penalty(candidate) - Penalty(current)
                End If
            End If
            Return New StepwiseMove(stepNumber, term, adding, terms, candidate, scoreValue, difference, df, statistic, probability, reason, added)
        End Function

        Private Function Improves(move As StepwiseMove, best As StepwiseMove) As Boolean
            ' Equal improvements retain the first term in the original authored order.
            If options.Criterion = StepwiseCriterion.Threshold Then
                If move.Adding Then Return move.Probability < options.Entry AndAlso
                    (best Is Nothing OrElse move.Probability < best.Probability)
                Return move.Probability > options.Removal AndAlso
                    (best Is Nothing OrElse move.Probability > best.Probability)
            End If
            Dim improvement = If(options.Criterion = StepwiseCriterion.AdjustedRSquared, move.Difference, -move.Difference)
            If improvement <= TieTolerance Then Return False
            If best Is Nothing Then Return True
            Dim prior = If(options.Criterion = StepwiseCriterion.AdjustedRSquared, best.Difference, -best.Difference)
            Return improvement - prior > TieTolerance
        End Function
    End Class
End Namespace
