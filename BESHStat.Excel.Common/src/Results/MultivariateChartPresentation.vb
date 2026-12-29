Option Explicit On
Option Strict On
Option Infer On
Imports BESHStatNG.Core

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core.Multivariate


    Public Enum MultivariateOrdinalKind
        ModelPositionZeroBased
        ClusterSlotZeroBased
        InputOrdinalOneBased
    End Enum

    ''' <summary>One ordered point set. OrdinalKind explicitly distinguishes model vector
    ''' positions, cluster slots and original input ordinals. None is an Excel point/row index.</summary>
    Public NotInheritable Class MultivariatePointSeries
        Private ReadOnly _x As Double(), _y As Double(), _labels As String(), _ordinals As Integer(), _modelRowIds As Integer?()
        Private ReadOnly _axisKind As MultivariateSemanticAxis
        Friend Sub New(name As String, x As Double(), y As Double(), labels As String(), ordinals As Integer(), role As MultivariatePlotDataRole,
                       Optional ordinalKind As MultivariateOrdinalKind = MultivariateOrdinalKind.ModelPositionZeroBased,
                       Optional axisKind As MultivariateSemanticAxis = MultivariateSemanticAxis.ScoreObservations,
                       Optional modelRowIds As Integer?() = Nothing)
            Me.Name = name : Me.Role = role : Me.OrdinalKind = ordinalKind
            _x = Clone(x) : _y = Clone(y) : _labels = Clone(labels) : _ordinals = Clone(ordinals)
            _axisKind = axisKind : _modelRowIds = Clone(modelRowIds)
        End Sub
        Private Shared Function Clone(Of T)(values As T()) As T()
            Return If(values Is Nothing, Nothing, DirectCast(values.Clone(), T()))
        End Function
        Public ReadOnly Property Name As String
        Public ReadOnly Property Role As MultivariatePlotDataRole
        Public ReadOnly Property OrdinalKind As MultivariateOrdinalKind
        Public ReadOnly Property XValues As Double()
            Get
                Return Clone(_x)
            End Get
        End Property
        ''' <summary>Actual Core model RowIds where supplied. These are separately identified;
        ''' this payload makes no claim that a model ID is a physical worksheet row.</summary>
        Public ReadOnly Property ModelRowIds As Integer?()
            Get
                Return Clone(_modelRowIds)
            End Get
        End Property
        Public ReadOnly Property YValues As Double()
            Get
                Return Clone(_y)
            End Get
        End Property
        Public ReadOnly Property Labels As String()
            Get
                Return Clone(_labels)
            End Get
        End Property
        Public ReadOnly Property SourceOrdinals As Integer()
            Get
                Return Clone(_ordinals)
            End Get
        End Property
        ''' <summary>Reuse the accepted semantic axis contract. Model positions remain
        ''' model result indices with unavailable input/physical mapping. Leaf input
        ''' ordinals are known; physical worksheet rows are never synthesized.</summary>
        Public ReadOnly Property SourceAxis As MultivariateAxisMap
            Get
                If _ordinals Is Nothing OrElse OrdinalKind = MultivariateOrdinalKind.ClusterSlotZeroBased Then Return Nothing
                Dim leaf As Boolean = OrdinalKind = MultivariateOrdinalKind.InputOrdinalOneBased
                Dim kind = If(leaf, MultivariateSemanticAxis.Observations, _axisKind)
                Dim items As New List(Of MultivariateAxisItem)
                For i As Integer = 0 To _ordinals.Length - 1
                    items.Add(New MultivariateAxisItem(If(leaf, i, _ordinals(i)), Nothing,
                        sourcePosition:=If(leaf, CType(_ordinals(i) - 1, Integer?), Nothing),
                        displayLabel:=If(_labels IsNot Nothing AndAlso i < _labels.Length, _labels(i), Nothing),
                        state:=If(leaf, MultivariateMappingState.Known, MultivariateMappingState.Unavailable)))
                Next
                Return New MultivariateAxisMap(kind, items)
            End Get
        End Property
    End Class

    ''' <summary>Presentation over existing model vectors and existing PlotPlan roles. Call
    ''' formatting/label functions at their original renderer phase, rather than eagerly
    ''' converting a whole chart and changing late failures into pre-creation failures.</summary>
    Public NotInheritable Class MultivariateChartPresentation
        Private Sub New()
        End Sub
        Public Const PcaLoading2DName As String = "Loadings Plot2D"
        Public Const PcaLoading3DName As String = "Loadings Plot3D"
        Public Const PcaLoadingTitle As String = "Component Loadings Plot"
        Public Const PcaScore2DName As String = "Score Plot2D"
        Public Const PcaScore3DName As String = "Score Plot3D"
        Public Const PcaScoreTitle As String = "Scores Plot"
        Public Const ScreeName As String = "Scree Plot"
        Public Const ComponentAxisTitle As String = "Principal Component"
        Public Const VarianceAxisTitle As String = "Variance explained [%]"
        Public Const PercentSeriesName As String = "Percent Explained"
        Public Const InitialVarianceSeriesName As String = "Initial Variance Explained"
        Public Const FactorAxisTitle As String = "Factor"
        Public Const FactorLoading2DName As String = "Factor Loadings Plot2D"
        Public Const FactorLoading3DName As String = "Factor Loadings Plot3D"
        Public Const FactorLoadingTitle As String = "Factor Loadings Plot"
        Public Const CorrespondenceName As String = "CA plot"
        Public Const CorrespondenceTitle As String = "Correspondence Plot"
        Public Const ContributionAxisTitle As String = "Contribution"
        Public Const BiplotTitlePrefix As String = "Biplot: "
        Public Const YZeroName As String = "Y Zero Line"
        Public Const XZeroName As String = "X Zero Line"

        ''' <summary>Availability over fitted correspondence directions and their stored bindings.</summary>
        Public Shared Function CorrespondencePlotDiagnostic(request As MultivariatePlotIntent, model As CA,
                                                             Optional binding As MultivariatePlotDataProjection = Nothing) As String
            Dim reason As String = Nothing
            Return CorrespondencePlotDiagnostic(request, model, binding, reason)
        End Function

        Friend Shared Function CorrespondencePlotDiagnostic(request As MultivariatePlotIntent, model As CA,
                                                             binding As MultivariatePlotDataProjection, ByRef reason As String,
                                                             Optional title As String = Nothing) As String
            If request Is Nothing Then Throw New ArgumentNullException(NameOf(request))
            If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
            Dim caption = If(request.Kind = MultivariatePlotKind.Correspondence, "Correspondence map",
                If(request.RowContribution, "Row", "Column") & " contribution axis " & (request.Axis + 1).ToString(CultureInfo.InvariantCulture))
            reason = "correspondence.plot-shape"
            If request.Kind <> MultivariatePlotKind.Correspondence AndAlso request.Kind <> MultivariatePlotKind.Contribution Then Return caption & " unavailable: unsupported correspondence request."
            Dim rank = model.ResolvedFactorCount
            If model.HasResolvedRank AndAlso rank = 0 Then
                reason = "correspondence.plot-zero-inertia"
                Return If(title, caption) & " unavailable: total inertia is zero."
            End If
            If request.Axis < 0 OrElse model.FactorCount < request.MinimumDimensions Then
                reason = "correspondence.plot-stored-axes"
                Return caption & " unavailable: requires " & request.MinimumDimensions.ToString(CultureInfo.InvariantCulture) & " stored axes; the result has " & model.FactorCount.ToString(CultureInfo.InvariantCulture) & "."
            End If
            If model.HasResolvedRank AndAlso rank < request.MinimumDimensions Then
                reason = "correspondence.plot-rank"
                Return If(title, caption) & " unavailable: this view needs " & request.MinimumDimensions.ToString(CultureInfo.InvariantCulture) &
                    " resolved axes and the fit has " & rank.ToString(CultureInfo.InvariantCulture) & "."
            End If
            If binding IsNot Nothing AndAlso (binding.RowPointShape Is Nothing OrElse Not binding.RowPointShape.Available OrElse
                (request.Kind = MultivariatePlotKind.Correspondence AndAlso (binding.ColumnPointShape Is Nothing OrElse Not binding.ColumnPointShape.Available))) Then
                Return caption & " unavailable: the prepared point shape is unavailable."
            End If
            If request.Kind = MultivariatePlotKind.Contribution Then
                Dim values = If(request.RowContribution, model.RowContribution(request.Axis), model.ColContribution(request.Axis))
                If Not FiniteCorrespondenceValues(values) Then Return caption & " unavailable: stored contribution values are empty or nonfinite."
                Dim labels = ContributionLabels(model, request.RowContribution)
                If labels Is Nothing OrElse labels.Length <> values.Length Then Return caption & " unavailable: stored contribution identities are incomplete."
            Else
                For axis = 0 To request.MinimumDimensions - 1
                    If Not FiniteCorrespondenceValues(model.RowFactors(axis)) OrElse Not FiniteCorrespondenceValues(model.ColFactors(axis)) Then Return caption & " unavailable: stored coordinate values are empty or nonfinite."
                Next
                Dim percent = model.Percents
                If percent Is Nothing OrElse percent.GetLength(0) < 2 OrElse percent.GetLength(1) < 1 OrElse
                    Not FiniteCorrespondenceValue(percent(0,0)) OrElse Not FiniteCorrespondenceValue(percent(1,0)) Then Return caption & " unavailable: stored axis variance captions are unavailable or nonfinite."
            End If
            Return String.Empty
        End Function

        Public Shared Function CorrespondenceContributionDiagnostic(model As CA, axis As Integer, row As Boolean) As String
            Return CorrespondencePlotDiagnostic(New MultivariatePlotIntent(MultivariatePlotKind.Contribution, MultivariatePlotDataRole.CoreContributions, axis:=axis, rowContribution:=row), model)
        End Function

        Public Shared Function CorrespondenceMapDiagnostic(model As CA) As String
            Return CorrespondencePlotDiagnostic(New MultivariatePlotIntent(MultivariatePlotKind.Correspondence, MultivariatePlotDataRole.CoreCorrespondence), model)
        End Function

        Private Shared Function FiniteCorrespondenceValues(values As Double()) As Boolean
            Return values IsNot Nothing AndAlso values.Length > 0 AndAlso values.All(AddressOf FiniteCorrespondenceValue)
        End Function

        Private Shared Function FiniteCorrespondenceValue(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function

        Public Shared Function BiplotName(c As Double) As String
            Return "Biplot scale=" & c.ToString(CultureInfo.CurrentCulture)
        End Function
        Public Shared Function LoadingSeriesName(ordinal As Integer) As String
            Return "Loading_" & ordinal.ToString(CultureInfo.CurrentCulture)
        End Function
        Public Shared Function ShowScoreLegend(groupSeriesCount As Integer) As Boolean
            Return groupSeriesCount > 1
        End Function
        Public Shared Function ShowCorrespondenceRows(model As CA) As Boolean
            Return Not model.IsMultiple
        End Function
        Public Shared Function ContributionName(axis As Integer) As String
            Return "Contribution" & (axis + 1).ToString(CultureInfo.CurrentCulture)
        End Function
        Public Shared Function PercentLabel(value As Double) As String
            'VB Format$ suppresses the sign of zero, including on modern runtimes whose
            'Double custom formatting otherwise retains it. Numerical vectors keep their bits.
            If value = 0.0 Then value = 0.0
            Return value.ToString("#0.0#", CultureInfo.CurrentCulture)
        End Function
        Public Shared Function ComponentCaption(percent As Double, component As Integer, scoreCapitalization As Boolean) As String
            Dim prefix As String = If(component = 0, If(scoreCapitalization, "1St", "1st"), If(component = 1, "2nd", If(scoreCapitalization, "3Rd", "3rd")))
            Return prefix & " Component Scores [" & PercentLabel(percent) & "%]"
        End Function
        Public Shared Function FactorCaption(name As String, percent As Double) As String
            Return name & " [" & PercentLabel(percent) & "%]"
        End Function
        Public Shared Function BiplotDescription(c As Double) As String
            If c = 0.0 Then Return "GH, or column-metric preserving"
            If c = 1.0 Then Return "JK, or row-metric preserving"
            If c = 0.5 Then Return "SQ, or symmetric"
            Return String.Empty
        End Function
        Public Shared Function ScoreLabels(model As PCA, rowLabels As String()) As String()
            Dim n As Integer = model.ObservationCount
            Dim rowIds() As Integer = model.RowIds
            Dim result(n - 1) As String
            If rowLabels IsNot Nothing AndAlso rowLabels.Length <> n Then
                Throw New ArgumentException("PCA row-label count must match the number of observations.", NameOf(rowLabels))
            End If
            For i As Integer = 0 To n - 1
                Dim text As String = String.Empty
                If rowLabels IsNot Nothing AndAlso rowLabels(i) IsNot Nothing Then text = rowLabels(i).Trim()
                If text = String.Empty Then text = rowIds(i).ToString(CultureInfo.CurrentCulture)
                result(i) = text
            Next
            Return result
        End Function
        Public Shared Function NormalizeGroups(groupLabels As String(), expectedCount As Integer) As String()
            If groupLabels Is Nothing Then Return Nothing
            If groupLabels.Length <> expectedCount Then
                Throw New ArgumentException("PCA grouping-label count must match the number of observations.", NameOf(groupLabels))
            End If
            Dim result(expectedCount - 1) As String
            For i As Integer = 0 To expectedCount - 1
                Dim text As String = If(groupLabels(i), String.Empty).Trim()
                If text = String.Empty Then text = "(missing)"
                result(i) = text
            Next
            Return result
        End Function
        ''' <summary>Compatibility projection for callers comparing the archived Windows chart behavior.</summary>
        Public Shared Function ScoreSeries(x As Double(), y As Double(), labels As String(), groups As String(),
                                           Optional ungroupedName As String = "Score plot", Optional modelRowIds As Integer() = Nothing) As IReadOnlyList(Of MultivariatePointSeries)
            Dim result As New List(Of MultivariatePointSeries)
            If groups Is Nothing Then
                Dim ordinals = Enumerable.Range(0, x.Length).ToArray()
                result.Add(New MultivariatePointSeries(ungroupedName, x, y, labels, ordinals, MultivariatePlotDataRole.CoreScores,
                    modelRowIds:=ModelIds(modelRowIds, ordinals)))
                Return result.AsReadOnly()
            End If
            Dim names As New List(Of String), seen As New HashSet(Of String)(StringComparer.Ordinal)
            For Each name As String In groups
                If seen.Add(name) Then names.Add(name)
            Next
            For Each name As String In names
                Dim xs As New List(Of Double), ys As New List(Of Double), texts As New List(Of String), ordinals As New List(Of Integer)
                For i As Integer = 0 To groups.Length - 1
                    'Original /optioncompare:text membership, with ordinal distinct-name discovery.
                    If CultureInfo.CurrentCulture.CompareInfo.Compare(groups(i), name,
                        CompareOptions.IgnoreCase Or CompareOptions.IgnoreKanaType Or CompareOptions.IgnoreWidth) = 0 Then
                        xs.Add(x(i)) : ys.Add(y(i)) : texts.Add(labels(i)) : ordinals.Add(i)
                    End If
                Next
                result.Add(New MultivariatePointSeries(name, xs.ToArray(), ys.ToArray(), texts.ToArray(), ordinals.ToArray(), MultivariatePlotDataRole.CoreScores,
                    modelRowIds:=ModelIds(modelRowIds, ordinals.ToArray())))
            Next
            Return result.AsReadOnly()
        End Function
        ''' <summary>Partitions retained PCA observations in first-seen group order.
        ''' Workbook-derived keys can distinguish two groups with the same displayed name.</summary>
        Public Shared Function PcaGroupPartition(displayNames As String(), keys As String()) As IReadOnlyList(Of (Name As String, Ordinals As Integer()))
            If keys IsNot Nothing AndAlso keys.Length <> displayNames.Length Then
                Throw New ArgumentException("PCA group keys must match the number of observations.", NameOf(keys))
            End If
            Dim groupSlots As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
            Dim names As New List(Of String)
            Dim rows As New List(Of List(Of Integer))
            For i = 0 To displayNames.Length - 1
                Dim key = If(keys Is Nothing, If(displayNames(i), String.Empty), keys(i))
                Dim slot As Integer
                If Not groupSlots.TryGetValue(key, slot) Then
                    slot = rows.Count
                    groupSlots.Add(key, slot)
                    names.Add(displayNames(i))
                    rows.Add(New List(Of Integer))
                End If
                rows(slot).Add(i)
            Next
            Return Array.AsReadOnly(rows.Select(Function(group, index) (Name:=names(index), Ordinals:=group.ToArray())).ToArray())
        End Function
        Public Shared Function PartitionedPcaScoreSeries(x As Double(), y As Double(), labels As String(), groups As String(),
                                                         Optional ungroupedName As String = "Score plot",
                                                         Optional modelRowIds As Integer() = Nothing,
                                                         Optional groupKeys As String() = Nothing) As IReadOnlyList(Of MultivariatePointSeries)
            If groups Is Nothing Then Return ScoreSeries(x, y, labels, Nothing, ungroupedName, modelRowIds)
            If groups.Length <> x.Length Then Throw New ArgumentException("PCA groups must match the number of observations.", NameOf(groups))
            Dim result As New List(Of MultivariatePointSeries)
            For Each group In PcaGroupPartition(groups, groupKeys)
                Dim ordinals = group.Ordinals
                result.Add(New MultivariatePointSeries(group.Name, ordinals.Select(Function(i) x(i)).ToArray(),
                    ordinals.Select(Function(i) y(i)).ToArray(), ordinals.Select(Function(i) labels(i)).ToArray(),
                    ordinals, MultivariatePlotDataRole.CoreScores, modelRowIds:=ModelIds(modelRowIds, ordinals)))
            Next
            Return result.AsReadOnly()
        End Function
        Private Shared Function ModelIds(ids As Integer(), ordinals As Integer()) As Integer?()
            If ids Is Nothing Then Return Nothing
            Return ordinals.Select(Function(i) If(i >= 0 AndAlso i < ids.Length, CType(ids(i), Integer?), Nothing)).ToArray()
        End Function
        Public Shared Function ContributionTitle(axis As Integer) As String
            Return "Contribution Plot: Axis " & (axis + 1).ToString(CultureInfo.CurrentCulture)
        End Function
        Public Shared Function ContributionLabels(model As CA, row As Boolean) As String()
            Return model.PlotLabels(row, String.Concat(Convert.ToChar(13), Convert.ToChar(10)))
        End Function
        Public Shared Function CorrespondenceLabel(model As CA, row As Boolean, ordinal As Integer) As String
            Return model.PlotLabels(row, Nothing)(ordinal)
        End Function
        Public Shared Function CorrespondenceSeries(model As CA, row As Boolean) As MultivariatePointSeries
            Dim x = If(row, model.RowFactors(0), model.ColFactors(0))
            Dim y = If(row, model.RowFactors(1), model.ColFactors(1))
            Return New MultivariatePointSeries(If(row, "Rows", "Columns"), x, y, Nothing,
                Enumerable.Range(0, x.Length).ToArray(), MultivariatePlotDataRole.CoreCorrespondence,
                axisKind:=If(model.IsMultiple, MultivariateSemanticAxis.Categories, If(row, MultivariateSemanticAxis.ContingencyRows, MultivariateSemanticAxis.ContingencyColumns)))
        End Function
        Public Shared Function CorrespondenceCaption(percent As Double, factor As Integer) As String
            Return "Factor " & factor.ToString(CultureInfo.CurrentCulture) & " [" & PercentLabel(percent) & "%]"
        End Function
    End Class

    ''' <summary>Existing layout presentation, with lazy phase-specific series admission.
    ''' Leaf identities retain Core original input ordinals; no physical rows are inferred.</summary>
    Public NotInheritable Class DendrogramChartPresentation
        Public Sub New(geometry As DendrogramChartGeometry, labelMode As DendrogramLabelMode)
            Me.Geometry = geometry : Me.LabelMode = labelMode
        End Sub
        Public ReadOnly Property Geometry As DendrogramChartGeometry
        Public ReadOnly Property LabelMode As DendrogramLabelMode
        Public Function BaseSeries() As MultivariatePointSeries
            Return New MultivariatePointSeries("Dendrogram", Geometry.PolylineX, Geometry.PolylineY, Nothing, Nothing, MultivariatePlotDataRole.CoreDendrogram)
        End Function
        ''' <summary>SourceOrdinals contains the original zero-based cluster slot, not series position.</summary>
        Public Function Clusters() As IReadOnlyList(Of MultivariatePointSeries)
            Dim result As New List(Of MultivariatePointSeries), xs = Geometry.ClusterPolylineX, ys = Geometry.ClusterPolylineY
            If xs IsNot Nothing AndAlso ys IsNot Nothing Then
                For i As Integer = 0 To Math.Min(xs.Count, ys.Count) - 1
                    If xs(i) Is Nothing OrElse ys(i) Is Nothing Then Continue For
                    If xs(i).Length = 0 OrElse ys(i).Length = 0 Then Continue For
                    result.Add(New MultivariatePointSeries("Cluster " & (i + 1).ToString(CultureInfo.CurrentCulture), xs(i), ys(i), Nothing, {i}, MultivariatePlotDataRole.CoreDendrogram, MultivariateOrdinalKind.ClusterSlotZeroBased))
                Next
            End If
            Return result.AsReadOnly()
        End Function
        Public Function CutSeries() As MultivariatePointSeries
            Dim x = Geometry.CutLineX, y = Geometry.CutLineY
            If x Is Nothing OrElse y Is Nothing OrElse x.Length < 2 OrElse y.Length < 2 Then Return Nothing
            Return New MultivariatePointSeries("Cut", x, y, Nothing, Nothing, MultivariatePlotDataRole.CoreDendrogram)
        End Function
        Public Function LeafSeries() As MultivariatePointSeries
            Dim x = Geometry.LeafX, labels = Geometry.LeafLabels
            If LabelMode <> DendrogramLabelMode.DataLabels OrElse x Is Nothing OrElse labels Is Nothing OrElse labels.Length = 0 Then Return Nothing
            Return New MultivariatePointSeries("LeafLabels", x, Geometry.LeafY, labels, Geometry.LeafOriginalRowOrder, MultivariatePlotDataRole.CoreDendrogram, MultivariateOrdinalKind.InputOrdinalOneBased)
        End Function
        Public Shared Function HeightTitle(mode As DendrogramHeightMode, linkage As HierarchicalLinkageMethod,
                                           metric As HierarchicalDistanceMetric) As String
            If mode = DendrogramHeightMode.StepLevels Then Return "Merge step"
            If linkage = HierarchicalLinkageMethod.Ward Then Return "Increase in within-cluster SSE"
            If metric = HierarchicalDistanceMetric.SquaredEuclidean Then Return "Squared Euclidean distance"
            If metric = HierarchicalDistanceMetric.Minkowski Then Return "Minkowski dissimilarity"
            Return "Merge distance"
        End Function

        Public Function DistanceTitle(title As String) As String
            If Not String.IsNullOrWhiteSpace(title) Then Return title
            Return If(Geometry.HeightMode = DendrogramHeightMode.StepLevels, "Merge step", "Distance")
        End Function
    End Class
