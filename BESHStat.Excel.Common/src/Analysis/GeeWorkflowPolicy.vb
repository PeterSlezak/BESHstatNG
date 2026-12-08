Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.regression


    Public Enum GeeStandardError
        Robust
        Naive
        BiasReduced
    End Enum

    ''' <summary>GEE-only options. Family/link/inference/start/section options remain in the
    ''' accepted RegressionRequest. The intercept switch determines the actual fitted design.</summary>
    Public NotInheritable Class GeeWorkflowOptions
        Public Property Correlation As String = "Independence"
        Public Property StandardError As GeeStandardError = GeeStandardError.Robust
        Public Property UseP As Boolean
        Public Property RequestedIntercept As Boolean = True
        Public Property TraceRequested As Boolean
        Public Function Copy() As GeeWorkflowOptions
            Return DirectCast(MemberwiseClone(), GeeWorkflowOptions)
        End Function
    End Class

    Public NotInheritable Class GeeClusterVector
        Private ReadOnly _values As Object()
        Private ReadOnly _rows As Integer()
        Public Sub New(key As String, values() As Object, rowIds() As Integer)
            Me.Key = key
            If values IsNot Nothing AndAlso values.Any(Function(v) v IsNot Nothing AndAlso Type.GetTypeCode(v.GetType()) = TypeCode.Object) Then Throw New ArgumentException("gee.cluster.scalar: Cluster identities must be immutable scalar values.")
            _values = If(values Is Nothing, Nothing, DirectCast(values.Clone(), Object()))
            _rows = If(rowIds Is Nothing, Nothing, DirectCast(rowIds.Clone(), Integer()))
        End Sub
        Public ReadOnly Property Key As String
        Public ReadOnly Property Values As Object()
            Get
                Return If(_values Is Nothing, Nothing, DirectCast(_values.Clone(), Object()))
            End Get
        End Property
        Public ReadOnly Property RowIds As Integer()
            Get
                Return If(_rows Is Nothing, Nothing, DirectCast(_rows.Clone(), Integer()))
            End Get
        End Property
    End Class

    ''' <summary>Observed import order, Core cluster-flattening map and within-cluster
    ''' position are different axes. Never sorts or mutates an imported model matrix.</summary>
    Public NotInheritable Class GeeClusterPlan
        Private ReadOnly _flattened, _positions, _rows As Integer()
        Private ReadOnly _visits As Double()
        Friend Sub New(rows() As Integer, flattened() As Integer, positions() As Integer, visits() As Double, count As Integer)
            _rows = DirectCast(rows.Clone(), Integer()) : _flattened = DirectCast(flattened.Clone(), Integer())
            _positions = DirectCast(positions.Clone(), Integer()) : _visits = DirectCast(visits.Clone(), Double())
            ClusterCount = count
        End Sub
        Public ReadOnly Property ClusterCount As Integer
        Public ReadOnly Property InputRowIds As Integer()
            Get
                Return DirectCast(_rows.Clone(), Integer())
            End Get
        End Property
        Public ReadOnly Property ClusteredToInputIndices As Integer()
            Get
                Return DirectCast(_flattened.Clone(), Integer())
            End Get
        End Property
        Public ReadOnly Property CorePredictionRowIds As Integer()
            Get
                Return _flattened.Select(Function(i) _rows(i)).ToArray()
            End Get
        End Property
        Public ReadOnly Property WithinClusterPositions As Integer()
            Get
                Return DirectCast(_positions.Clone(), Integer())
            End Get
        End Property
        Public ReadOnly Property DistinctVisitLabels As Double()
            Get
                Return DirectCast(_visits.Clone(), Double())
            End Get
        End Property
        Public ReadOnly Property PredictionOrderMatchesInput As Boolean
            Get
                Return _flattened.SequenceEqual(Enumerable.Range(0, _rows.Length))
            End Get
        End Property
    End Class

    ''' <summary>Original GEE admission after required-value acquisition, before zero-case-weight
    ''' filtering/design expansion. This immutable host summary is distinct from the Core setter's input stage.</summary>
    Public NotInheritable Class GeeAdmissionSummary
        Private ReadOnly _effectiveRows, _excludedRows As Integer()
        Friend Sub New(admitted As Integer, effectiveRows As Integer(), excludedRows As Integer(),
                       clusters As Integer, effectiveWeights As Double())
            OriginalAdmittedObservationCount = admitted
            _effectiveRows = If(effectiveRows Is Nothing, Array.Empty(Of Integer)(), DirectCast(effectiveRows.Clone(), Integer()))
            _excludedRows = If(excludedRows Is Nothing, Array.Empty(Of Integer)(), DirectCast(excludedRows.Clone(), Integer()))
            EffectiveClusterCount = clusters
            HasSuppliedWeights = effectiveWeights IsNot Nothing
            SumOfCaseWeights = If(effectiveWeights Is Nothing, CDbl(_effectiveRows.Length),
                If(effectiveWeights.Length = _effectiveRows.Length, effectiveWeights.Sum(), Double.NaN))
            HasNonUnitEffectiveWeights = effectiveWeights IsNot Nothing AndAlso effectiveWeights.Any(Function(value) value <> 1.0)
        End Sub
        Public ReadOnly Property OriginalAdmittedObservationCount As Integer
        Public ReadOnly Property EffectiveObservationCount As Integer
            Get
                Return _effectiveRows.Length
            End Get
        End Property
        Public ReadOnly Property EffectiveClusterCount As Integer
        Public ReadOnly Property SumOfCaseWeights As Double
        Public ReadOnly Property HasSuppliedWeights As Boolean
        Public ReadOnly Property HasNonUnitEffectiveWeights As Boolean
        Public ReadOnly Property EffectiveSourceRowIds As Integer()
            Get
                Return DirectCast(_effectiveRows.Clone(), Integer())
            End Get
        End Property
        Public ReadOnly Property ExcludedZeroWeightRowIds As Integer()
            Get
                Return DirectCast(_excludedRows.Clone(), Integer())
            End Get
        End Property
        Public Function ToDiagnostic() As String
            Dim culture = Globalization.CultureInfo.InvariantCulture
            Return "Original admitted observations: " & OriginalAdmittedObservationCount.ToString(culture) &
                "; effective observations: " & EffectiveObservationCount.ToString(culture) &
                "; effective clusters: " & EffectiveClusterCount.ToString(culture) &
                "; zero-weight rows excluded before fit: " & _excludedRows.Length.ToString(culture) &
                "; sum of case weights: " & SumOfCaseWeights.ToString("R", culture) & "."
        End Function
    End Class

    Public NotInheritable Class GeeWorkflowIntent
        Private ReadOnly _options As GeeWorkflowOptions
        Public ReadOnly Property AdmissionSummary As GeeAdmissionSummary
        Public ReadOnly Property AdmittedObservationCount As Integer
            Get
                Return AdmissionSummary.OriginalAdmittedObservationCount
            End Get
        End Property
        Public ReadOnly Property ExcludedZeroWeightRowIds As Integer()
            Get
                Return AdmissionSummary.ExcludedZeroWeightRowIds
            End Get
        End Property
        Friend Sub New(mean As RegressionRequest, cluster As GeeClusterVector, time As RegressionVector,
                       options As GeeWorkflowOptions, order As GeeClusterPlan, validation As RegressionValidation,
                       admittedCount As Integer, excludedRows As Integer())
            MeanRequest = mean : Me.Cluster = cluster : Me.Time = time : _options = options.Copy()
            Me.Order = order : Me.Validation = validation
            AdmissionSummary = New GeeAdmissionSummary(admittedCount, mean.Primary.RowIds, excludedRows, order.ClusterCount,
                If(mean.Weights Is Nothing, Nothing, mean.Weights.Values))
        End Sub
        ''' <summary>GLM describes the marginal mean only; the workflow/report identity is GEE.</summary>
        Public ReadOnly Property MeanRequest As RegressionRequest
        Public ReadOnly Property Cluster As GeeClusterVector
        Public ReadOnly Property Time As RegressionVector
        Public ReadOnly Property Order As GeeClusterPlan
        Public ReadOnly Property Validation As RegressionValidation
        Public ReadOnly Property Options As GeeWorkflowOptions
            Get
                Return _options.Copy()
            End Get
        End Property
        Public ReadOnly Property EffectiveIntercept As Boolean
            Get
                Return _options.RequestedIntercept
            End Get
        End Property
        Public ReadOnly Property ExpectedParameterCount As Integer
            Get
                Return GeeWorkflowPolicy.ExpandedParameterCount(MeanRequest.Primary.Data, EffectiveIntercept)
            End Get
        End Property
        Public ReadOnly Property RequestedAlpha As Double
            Get
                Return MeanRequest.Options.Alpha
            End Get
        End Property
        Public ReadOnly Property EffectiveFitAlpha As Double
            Get
                Return RequestedAlpha
            End Get
        End Property
        Public ReadOnly Property WeightsEnterEstimatingEquations As Boolean
            Get
                Return MeanRequest.Weights IsNot Nothing
            End Get
        End Property
        Public ReadOnly Property CoreStandardErrorName As String
            Get
                Return GeeWorkflowPolicy.StandardErrorNames()(CInt(_options.StandardError))
            End Get
        End Property
        Public Function CreateFamily() As Family
            Dim o = MeanRequest.Options, family = FamilyUtils.createFamily(o.Family.Value.ToString())
            ' Exact legacy UI normalization: only positive supplied values are applied.
            ' Diagnostics remain observational; no new finite-value refusal here.
            If o.Dispersion.HasValue AndAlso o.Dispersion.Value > 0 Then family.pdAlpha = o.Dispersion.Value
            Return family
        End Function
        Public Function CreateLink() As Link
            Dim o = MeanRequest.Options
            Return If(o.Link = RegressionLink.Power, LinkUtils.createLink(o.Link.Value.ToString(), o.Power.GetValueOrDefault()), LinkUtils.createLink(o.Link.Value.ToString()))
        End Function
        Public Function CreateCorrelation() As GEEcovStruct
            ' Core owns every alias, including its retained Exchangable spelling.
            Return GEEcovStructUtils.createGEEcovMat(_options.Correlation)
        End Function
        Public Function CreateCoreModel() As GEE
            Dim o = MeanRequest.Options, primary = MeanRequest.Primary
            Dim fit As New GEE(CreateFamily(), CreateLink(), CreateCorrelation(), CoreStandardErrorName)
            fit.SetDataWithDesign(primary.Data, Cluster.Values, EffectiveIntercept, primary.RowIds,
                     If(MeanRequest.Offset Is Nothing, Nothing, MeanRequest.Offset.Values),
                     If(MeanRequest.Weights Is Nothing, Nothing, MeanRequest.Weights.Values),
                     If(Time Is Nothing, Nothing, Time.Values))
            fit.setVarNames(primary.Names, Cluster.Key,
                            If(MeanRequest.Offset Is Nothing, Nothing, MeanRequest.Offset.Key),
                            If(MeanRequest.Weights Is Nothing, Nothing, MeanRequest.Weights.Key), If(Time Is Nothing, Nothing, Time.Key))
            fit.bComputeResiduals = o.Residuals : fit.bIterationDetails = o.IterationDetails
            fit.settingInputs(EffectiveFitAlpha, o.MaximumIterations, o.Epsilon, _options.UseP)
            fit.startParams = primary.InitialValues
            Return fit
        End Function
    End Class

    Public NotInheritable Class GeeWorkflowPolicy
        ''' <summary>Shared parsed fit intent only. Supplied-start QIC, weight equations,
        ''' AR(1), row sorting and family selection remain the existing Core contracts.</summary>
        Public Shared Sub ConfigureUdfFit(model As GEE, options As RegressionOptions, gee As GeeWorkflowOptions)
            If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
            If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
            If gee Is Nothing Then Throw New ArgumentNullException(NameOf(gee))
            model.bComputeResiduals = options.Residuals
            model.bIterationDetails = options.IterationDetails
            model.settingInputs(options.Alpha, options.MaximumIterations, options.Epsilon, gee.UseP)
        End Sub

        Private Sub New()
        End Sub
        Public Shared ReadOnly Property OmitCategoricalReference As Boolean
            Get
                Return True
            End Get
        End Property
        Public Shared Function StandardErrorNames() As IReadOnlyList(Of String)
            Return Array.AsReadOnly({"Robust", "Naive", "Bias Reduced"})
        End Function
        Public Shared Function FamilyNames() As IReadOnlyList(Of String)
            Return Array.AsReadOnly(DirectCast(Family.FamiliesList.Clone(), String()))
        End Function
        Public Shared Function CorrelationNames() As IReadOnlyList(Of String)
            Return Array.AsReadOnly(DirectCast(GEEcovStruct.CovStructsList.Clone(), String()))
        End Function
        Public Shared Function FamilyCode(display As String) As String
            Dim index = Array.IndexOf(Family.FamiliesList, display)
            Return If(index < 0, String.Empty, Family.FamiliesCodes(index))
        End Function
        Public Shared Function SupportedLinks(familyCode As String) As IReadOnlyList(Of String)
            Dim selected = FamilyUtils.createFamily(familyCode)
            Return Link.LinkList.Values.Where(Function(value) selected.testLink(value)).ToList().AsReadOnly()
        End Function
        ''' <summary>Captures original host admission once after the GEE-only zero-weight filter.
        ''' The saved summary and row axes are reused by registered worksheet queries.</summary>
        Public Shared Function CaptureAdmission(raw As geeData) As GeeAdmissionSummary
            If raw Is Nothing Then Throw New ArgumentNullException(NameOf(raw))
            Dim excluded = raw.ExcludedZeroWeightRowIds
            Dim admitted = If(raw.AdmittedObservationCount > 0, raw.AdmittedObservationCount, raw.nRows + excluded.Length)
            Dim clusterCount = If(raw.ClusterIdData Is Nothing, 0, raw.ClusterIdData.Distinct().Count())
            Return New GeeAdmissionSummary(admitted, raw.RowIds, excluded, clusterCount, If(raw.bWeights, raw.WeightData, Nothing))
        End Function

        Public Shared Function ExpandedParameterCount(data(,) As Double, includeIntercept As Boolean) As Integer
            Return If(data Is Nothing, 0, data.GetLength(1) - 1 + If(includeIntercept, 1, 0))
        End Function

        Private Shared Function SubsetVector(vector As RegressionVector, rows As Integer(), keep As Integer()) As RegressionVector
            If vector Is Nothing Then Return Nothing
            Dim values = vector.Values
            If values Is Nothing OrElse vector.RowIds Is Nothing OrElse Not vector.RowIds.SequenceEqual(rows) OrElse values.Length <> rows.Length Then Return vector
            Return New RegressionVector(vector.Key, keep.Select(Function(i) values(i)).ToArray(), keep.Select(Function(i) rows(i)).ToArray())
        End Function

        Public Shared Function ExpandedParameterCount(data(,) As Double) As Integer
            Return If(data Is Nothing, 0, data.GetLength(1))
        End Function

        Public Shared Function Project(mean As RegressionRequest, cluster As GeeClusterVector,
                                       Optional time As RegressionVector = Nothing,
                                       Optional options As GeeWorkflowOptions = Nothing) As GeeWorkflowIntent
            Return ProjectWithAdmission(mean, cluster, time, options, 0, Nothing)
        End Function

        Public Shared Function ProjectWithAdmission(mean As RegressionRequest, cluster As GeeClusterVector,
                                                    time As RegressionVector, options As GeeWorkflowOptions,
                                                    admittedCount As Integer, preExcludedRows As Integer()) As GeeWorkflowIntent
            If mean Is Nothing OrElse mean.Primary Is Nothing OrElse mean.Kind <> RegressionAnalysisKind.GeneralizedLinearModel Then Throw New ArgumentException("gee.mean.required: A typed marginal GLM mean specification is required.")
            Dim o = If(options, New GeeWorkflowOptions()).Copy()
            Dim p = mean.Primary
            Dim originalRows = p.RowIds, originalData = p.Data
            Dim admitted = If(admittedCount > 0, admittedCount, If(originalRows Is Nothing, 0, originalRows.Length))
            Dim excluded As New List(Of Integer)(If(preExcludedRows, Array.Empty(Of Integer)()))
            Dim keep As Integer() = If(originalRows Is Nothing, Array.Empty(Of Integer)(), Enumerable.Range(0, originalRows.Length).ToArray())
            Dim suppliedWeights = If(mean.Weights Is Nothing, Nothing, mean.Weights.Values)
            Dim alignedWeights = suppliedWeights IsNot Nothing AndAlso originalRows IsNot Nothing AndAlso mean.Weights.RowIds IsNot Nothing AndAlso mean.Weights.RowIds.SequenceEqual(originalRows) AndAlso suppliedWeights.Length = originalRows.Length
            If alignedWeights AndAlso suppliedWeights.All(Function(w) RegressionRequestPolicy.Finite(w) AndAlso w >= 0) Then
                excluded.AddRange(keep.Where(Function(i) suppliedWeights(i) = 0).Select(Function(i) originalRows(i)))
                keep = keep.Where(Function(i) suppliedWeights(i) > 0).ToArray()
            End If
            If originalData IsNot Nothing AndAlso originalRows IsNot Nothing AndAlso originalData.GetLength(0) = originalRows.Length AndAlso keep.Length <> originalRows.Length Then
                Dim selected(keep.Length - 1, originalData.GetLength(1) - 1) As Double
                For i = 0 To keep.Length - 1
                    For j = 0 To originalData.GetLength(1) - 1 : selected(i, j) = originalData(keep(i), j) : Next
                Next
                Dim selectedRows = keep.Select(Function(i) originalRows(i)).ToArray()
                p = New RegressionComponent(selected, p.Names, selectedRows, p.Effects, p.SourceKeys, p.InitialValues,
                    If(p.ResponseSources Is Nothing, Nothing, keep.Select(Function(i) p.ResponseSources(i))))
                mean = New RegressionRequest(mean.Kind, mean.ResponseKey, p, If(mean.OptionsDefaulted, Nothing, mean.Options),
                    SubsetVector(mean.Offset, originalRows, keep), SubsetVector(mean.Weights, originalRows, keep))
                If cluster IsNot Nothing AndAlso cluster.RowIds IsNot Nothing AndAlso cluster.RowIds.SequenceEqual(originalRows) Then
                    Dim clusterValues = cluster.Values
                    If clusterValues IsNot Nothing AndAlso clusterValues.Length = originalRows.Length Then cluster = New GeeClusterVector(cluster.Key, keep.Select(Function(i) clusterValues(i)).ToArray(), selectedRows)
                End If
                time = SubsetVector(time, originalRows, keep)
            End If
            Dim effective As New RegressionComponent(p.Data, p.Names, p.RowIds,
                If(p.Effects Is Nothing, Nothing, New RegressionEffectModel(p.Effects.Effects, o.RequestedIntercept)), p.SourceKeys, p.InitialValues, p.ResponseSources)
            Dim request As New RegressionRequest(mean.Kind, mean.ResponseKey, effective, If(mean.OptionsDefaulted, Nothing, mean.Options), mean.Offset, mean.Weights)
            Dim generic = RegressionRequestPolicy.Validate(request), issues As New List(Of RegressionDiagnostic)
            For Each diagnostic In generic.Diagnostics
                If diagnostic.Code = "regression.options.dispersion" AndAlso request.Options.Family <> RegressionFamily.NegativeBinomial AndAlso
                    request.Options.Dispersion.HasValue AndAlso RegressionRequestPolicy.Finite(request.Options.Dispersion.Value) AndAlso request.Options.Dispersion.Value > 0 Then
                    issues.Add(New RegressionDiagnostic("gee.dispersion.unused-family", "options.dispersion", "The legacy positive dispersion property is retained; this family does not use the NB dispersion parameter.", blocking:=False))
                Else
                    issues.Add(diagnostic)
                End If
            Next
            Dim add = Sub(code As String, field As String, message As String, blocking As Boolean)
                          issues.Add(New RegressionDiagnostic("gee." & code, field, message, blocking:=blocking))
                      End Sub
            If options Is Nothing Then add("options.defaulted", "options", "GEE defaults were used.", False)
            If Not o.RequestedIntercept AndAlso (p.Data Is Nothing OrElse p.Data.GetLength(1) < 2) Then add("design.empty", "options.intercept", "A model without an intercept requires at least one predictor column.", True)
            If excluded.Count > 0 Then add("weights.zero-excluded", "weights", excluded.Count.ToString(Globalization.CultureInfo.InvariantCulture) & " zero-weight source rows were excluded before effective cluster construction.", False)
            If p.RowIds IsNot Nothing AndAlso p.RowIds.Length = 0 Then add("weights.empty", "weights", "No effective positive-weight observations remain.", True)
            Dim hasNonunitWeights = request.Weights IsNot Nothing AndAlso request.Weights.Values IsNot Nothing AndAlso request.Weights.Values.Any(Function(w) RegressionRequestPolicy.Finite(w) AndAlso w > 0 AndAlso w <> 1)
            If o.TraceRequested Then add("trace.ui-only", "options.trace", "The legacy trace checkbox has no per-model RunGEE assignment; Core logging remains authoritative.", False)
            If request.Options.MaximumIterations = Integer.MaxValue Then add("options.iterations.overflow", "options.maximumIterations", "Core iteration count plus one overflows Int32.", True)
            If Not [Enum].IsDefined(GetType(GeeStandardError), o.StandardError) Then add("options.standard-error", "options.standardError", "Unsupported GEE standard-error selection.", True)
            Try
                Dim correlation = GEEcovStructUtils.createGEEcovMat(o.Correlation)
                If hasNonunitWeights AndAlso Not TypeOf correlation Is Independence AndAlso Not TypeOf correlation Is Exchangable Then add("weights.correlation.unsupported", "options.correlation", "Unequal case weights currently require Independence or Exchangeable working correlation; weighted AR(1), Toeplitz and Unstructured joint association estimation is not verified.", True)
            Catch ex As Exception
                add("options.correlation", "options.correlation", "Unsupported Core working-correlation selection.", True)
            End Try
            Dim rows = If(p.RowIds, Array.Empty(Of Integer)()), ids = If(cluster Is Nothing, Nothing, cluster.Values)
            Dim validCluster = cluster IsNot Nothing AndAlso Not String.IsNullOrWhiteSpace(cluster.Key) AndAlso ids IsNot Nothing AndAlso
                cluster.RowIds IsNot Nothing AndAlso cluster.RowIds.SequenceEqual(rows) AndAlso ids.Length = rows.Length AndAlso ids.All(Function(v) v IsNot Nothing)
            If Not validCluster Then add("cluster.alignment", "cluster", "Cluster key, immutable identities and source RowIds must be present and aligned.", True)
            Dim times = If(time Is Nothing, Nothing, time.Values)
            If time IsNot Nothing Then
                If String.IsNullOrWhiteSpace(time.Key) OrElse times Is Nothing OrElse time.RowIds Is Nothing OrElse Not time.RowIds.SequenceEqual(rows) OrElse times.Length <> rows.Length Then
                    add("time.alignment", "time", "Time key, values and RowIds must match retained input order.", True)
                ElseIf times.Any(Function(v) Not RegressionRequestPolicy.Finite(v)) Then
                    add("time.nonfinite", "time", "Time values contain non-finite entries; nothing is dropped or coerced.", True)
                End If
            End If
            If p.Data IsNot Nothing AndAlso p.Data.GetLength(0) <= ExpandedParameterCount(p.Data, o.RequestedIntercept) Then add("data.insufficient", "primary.data", "Core GEE requires more observations than mean coefficients.", True)
            Dim flattened As New List(Of Integer), positions(rows.Length - 1) As Integer, visits As New List(Of Double), groupCount As Integer = 0
            If validCluster Then
                Dim groups = ids.Select(Function(value, index) New With {.Value = value, .Index = index}).GroupBy(Function(v) v.Value).ToList()
                groupCount = groups.Count
                If groups.Select(Function(g) g.Key.ToString()).Distinct(StringComparer.Ordinal).Count() <> groupCount Then add("cluster.text-collision", "cluster", "Distinct cluster values share the same Core text label; Core grouping is ambiguous.", True)
                For Each group In groups
                    Dim at = 0, previous As Nullable(Of Double) = Nothing
                    For Each entry In group
                        flattened.Add(entry.Index) : positions(entry.Index) = at
                        Dim visit = If(time Is Nothing, CDbl(at), If(times IsNot Nothing AndAlso times.Length = rows.Length, times(entry.Index), Double.NaN))
                        If time Is Nothing OrElse (times IsNot Nothing AndAlso times.Length = rows.Length) Then visits.Add(visit)
                        If previous.HasValue AndAlso visit = previous.Value AndAlso time IsNot Nothing Then add("time.duplicate", "time", "Repeated visit labels retain the imported tie order; no stable tie sort is invented.", False)
                        previous = visit : at += 1
                    Next
                Next
                If groupCount = 1 Then add("cluster.single", "cluster", "One cluster cannot establish reliable sandwich inference; actual Core outputs are retained.", False)
                If groups.Any(Function(g) g.Count() = 1) Then add("cluster.singleton", "cluster", "Singleton clusters are retained; some association structures are undefined.", False)
            End If
            Dim order As New GeeClusterPlan(rows, flattened.ToArray(), positions, visits.Distinct().OrderBy(Function(v) v).ToArray(), groupCount)
            If validCluster AndAlso Not order.PredictionOrderMatchesInput Then add("order.cluster-concatenated", "output.prediction", "Core predictions use cluster-concatenated order; the explicit row map is required to align them with original input.", False)
            Return New GeeWorkflowIntent(request, cluster, time, o, order,
                New RegressionValidation(issues, ExpandedParameterCount(p.Data, o.RequestedIntercept), 0, Array.Empty(Of Integer)()), admitted, excluded.ToArray())
        End Function

        ''' <summary>Characterization/planning of the exact existing importer sort. The shipping
        ''' adapter receives an already-sorted geeData and does not call this to sort again.</summary>
        Public Shared Function ImportSortPermutation(cluster() As Object, rows() As Integer, Optional time() As Double = Nothing) As Integer()
            If cluster Is Nothing OrElse rows Is Nothing OrElse cluster.Length <> rows.Length OrElse (time IsNot Nothing AndAlso time.Length <> rows.Length) Then Throw New ArgumentException("gee.import.alignment")
            Dim values(rows.Length - 1, 2) As Object
            For i = 0 To rows.Length - 1
                values(i, 0) = cluster(i) : values(i, 1) = If(time Is Nothing, CDbl(rows(i)), time(i)) : values(i, 2) = i
            Next
            If rows.Length > 0 Then RowArrayUtilities.SortRows(values, "0,A,1,A", 0, rows.Length - 1)
            Return Enumerable.Range(0, rows.Length).Select(Function(i) DirectCast(values(i, 2), Integer)).ToArray()
        End Function
    End Class

    ''' <summary>GEE-only intercept grammar. Shared regression formula parsing remains unchanged.</summary>
    Public NotInheritable Class GeeFormulaPolicy
        Private Sub New()
        End Sub
        Public Shared Function TryParseIntercept(formulaText As String, ByRef predictorFormula As String,
                                                 ByRef includeIntercept As Boolean, ByRef interceptOnly As Boolean,
                                                 ByRef errorMessage As String) As Boolean
            predictorFormula = If(formulaText, String.Empty).Trim()
            includeIntercept = True : interceptOnly = False : errorMessage = Nothing
            If predictorFormula.Length = 0 Then Return True
            If predictorFormula = "1" Then interceptOnly = True : predictorFormula = Nothing : Return True
            Dim operators As New List(Of Integer), quoted As Boolean = False, depth As Integer = 0
            Dim i As Integer = 0
            While i < predictorFormula.Length
                Dim ch = predictorFormula(i)
                If ch = "'"c Then
                    If quoted AndAlso i + 1 < predictorFormula.Length AndAlso predictorFormula(i + 1) = "'"c Then
                        i += 2 : Continue While
                    End If
                    quoted = Not quoted
                ElseIf Not quoted Then
                    If ch = "("c Then depth += 1
                    If ch = ")"c Then depth -= 1
                    If depth = 0 AndAlso (ch = "+"c OrElse ch = "-"c) Then operators.Add(i)
                End If
                i += 1
            End While
            If quoted OrElse depth <> 0 Then errorMessage = "gee.formula.syntax: Unbalanced quotes or parentheses." : Return False
            Dim leadingZero As Boolean = operators.Count > 0 AndAlso predictorFormula(operators(0)) = "+"c AndAlso predictorFormula.Substring(0, operators(0)).Trim() = "0"
            Dim textForOperators = predictorFormula
            Dim minus = operators.Where(Function(at) textForOperators(at) = "-"c).ToArray()
            Dim trailingMinusOne As Boolean = minus.Length = 1 AndAlso minus(0) = operators.Last() AndAlso predictorFormula.Substring(minus(0) + 1).Trim() = "1"
            If minus.Length > 0 AndAlso Not trailingMinusOne Then errorMessage = "gee.formula.intercept: Only a trailing '- 1' is supported as subtraction." : Return False
            If leadingZero AndAlso trailingMinusOne Then errorMessage = "gee.formula.intercept: Supply either leading '0 +' or trailing '- 1', once." : Return False
            If trailingMinusOne Then
                predictorFormula = predictorFormula.Substring(0, minus(0)).Trim() : includeIntercept = False
            ElseIf leadingZero Then
                predictorFormula = predictorFormula.Substring(operators(0) + 1).Trim() : includeIntercept = False
            End If
            If predictorFormula.Length = 0 OrElse predictorFormula = "0" OrElse predictorFormula = "1" Then errorMessage = "gee.formula.empty: No-intercept fitting requires predictor terms." : Return False
            ' Detect standalone intercept tokens without interpreting quoted names or factor arguments.
            quoted = False : depth = 0
            Dim start = 0
            For at = 0 To predictorFormula.Length
                Dim boundary = at = predictorFormula.Length
                If Not boundary Then
                    Dim ch = predictorFormula(at)
                    If ch = "'"c Then quoted = Not quoted
                    If Not quoted Then
                        If ch = "("c Then depth += 1
                        If ch = ")"c Then depth -= 1
                        boundary = depth = 0 AndAlso ch = "+"c
                    End If
                End If
                If boundary Then
                    Dim token = predictorFormula.Substring(start, at - start).Trim()
                    If token = "0" OrElse token = "1" OrElse token = String.Empty Then errorMessage = "gee.formula.intercept: Intercept tokens are allowed only as sole '1', leading '0 +' or trailing '- 1'." : Return False
                    start = at + 1
                End If
            Next
            Return True
        End Function
    End Class
