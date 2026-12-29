Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Multivariate

''' <summary>Completed display facts from the established multivariate producers. This is not a fitted model.</summary>
Public NotInheritable Class MultivariatePlotViewSnapshot
    Friend Sub New(binding As MultivariatePlotDataProjection, diagnostic As String, series As IEnumerable(Of MultivariatePointSeries),
                   values As Double(), labels As String(), axes As MultivariateAxes, biplot As BiplotCoordinates)
        Me.Binding = binding : Me.Diagnostic = diagnostic
        Me.Series = New List(Of MultivariatePointSeries)(series).AsReadOnly()
        _values = Copy(values) : _labels = Copy(labels) : Me.Axes = axes : Me.Biplot = biplot
    End Sub
    Private ReadOnly _values As Double(), _labels As String()
    Private Shared Function Copy(Of T)(values As T()) As T()
        Return If(values Is Nothing, Nothing, DirectCast(values.Clone(), T()))
    End Function
    Public ReadOnly Property Binding As MultivariatePlotDataProjection
    Public ReadOnly Property Diagnostic As String
    Public ReadOnly Property Available As Boolean
        Get
            Return Diagnostic = String.Empty
        End Get
    End Property
    Public ReadOnly Property Series As IReadOnlyList(Of MultivariatePointSeries)
    Public ReadOnly Property Values As Double()
        Get
            Return Copy(_values)
        End Get
    End Property
    Public ReadOnly Property Labels As String()
        Get
            Return Copy(_labels)
        End Get
    End Property
    Public ReadOnly Property Axes As MultivariateAxes
    Public ReadOnly Property Biplot As BiplotCoordinates
End Class

Public NotInheritable Class CorrespondencePlotSnapshot
    Private ReadOnly _eigen As Double(), _percents As Double(,), _rows As Double(,), _columns As Double(,), _rowLabels As String(), _columnLabels As String()
    Friend Sub New(multiple As Boolean, factors As Integer, eigen As Double(), percents As Double(,), rows As Double(,), columns As Double(,),
                   rowLabels As String(), columnLabels As String(), axes As IEnumerable(Of MultivariateAxisMap), views As IEnumerable(Of MultivariatePlotViewSnapshot))
        IsMultiple = multiple : FactorCount = factors
        _eigen = DirectCast(eigen.Clone(), Double()) : _percents = DirectCast(percents.Clone(), Double(,))
        _rows = DirectCast(rows.Clone(), Double(,)) : _columns = DirectCast(columns.Clone(), Double(,))
        _rowLabels = DirectCast(rowLabels.Clone(), String()) : _columnLabels = DirectCast(columnLabels.Clone(), String())
        Me.Axes = New List(Of MultivariateAxisMap)(axes).AsReadOnly() : Me.Views = New List(Of MultivariatePlotViewSnapshot)(views).AsReadOnly()
    End Sub
    Public ReadOnly Property IsMultiple As Boolean
    Public ReadOnly Property FactorCount As Integer
    Public ReadOnly Property Eigenvalues As Double()
        Get
            Return DirectCast(_eigen.Clone(), Double())
        End Get
    End Property
    ''' <summary>Column 0 is individual inertia; column 1 is cumulative. Neither is recalculated by transport.</summary>
    Public ReadOnly Property Percents As Double(,)
        Get
            Return DirectCast(_percents.Clone(), Double(,))
        End Get
    End Property
    Public ReadOnly Property RowFactors As Double(,)
        Get
            Return DirectCast(_rows.Clone(), Double(,))
        End Get
    End Property
    Public ReadOnly Property ColumnFactors As Double(,)
        Get
            Return DirectCast(_columns.Clone(), Double(,))
        End Get
    End Property
    ''' <summary>Exact legacy display/report labels. In MCA these are category labels, not identities for hidden individual row coordinates.</summary>
    Public ReadOnly Property RowLabels As String()
        Get
            Return DirectCast(_rowLabels.Clone(), String())
        End Get
    End Property
    Public ReadOnly Property ColumnLabels As String()
        Get
            Return DirectCast(_columnLabels.Clone(), String())
        End Get
    End Property
    Public ReadOnly Property Axes As IReadOnlyList(Of MultivariateAxisMap)
    Public ReadOnly Property Views As IReadOnlyList(Of MultivariatePlotViewSnapshot)

    Public Shared Function Capture(model As CA, projection As MultivariateComponentProjection) As CorrespondencePlotSnapshot
        If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
        If projection Is Nothing Then Throw New ArgumentNullException(NameOf(projection))
        If projection.Input.Kind <> If(model.IsMultiple, MultivariateAnalysisKind.MCA, MultivariateAnalysisKind.CA) Then Throw New ArgumentException("Correspondence projection kind does not match the owning model.")
        'MCA rowNames are categories for legacy reports, whereas RowFactors are
        'individual coordinates. Keep those facts separate; never label individuals
        'or invent physical rows from the category label vector.
        Dim factors = model.FactorCount, rowCount = model.RowFactors(0).Length, columnCount = model.ColFactors(0).Length
        Dim rows(rowCount - 1, factors - 1) As Double, columns(columnCount - 1, factors - 1) As Double
        For axis = 0 To factors - 1
            Dim r = model.RowFactors(axis), c = model.ColFactors(axis)
            For index = 0 To r.Length - 1 : rows(index, axis) = r(index) : Next
            For index = 0 To c.Length - 1 : columns(index, axis) = c(index) : Next
        Next
        Dim views As New List(Of MultivariatePlotViewSnapshot)
        For Each binding In projection.PlotData
            Dim request = binding.Request, diagnostic = MultivariateChartPresentation.CorrespondencePlotDiagnostic(request, model, binding)
            Dim series As New List(Of MultivariatePointSeries), values As Double() = Nothing, labels As String() = Nothing, axes As MultivariateAxes = Nothing
            If diagnostic = String.Empty Then
                If request.Kind = MultivariatePlotKind.Correspondence Then
                    'MCA rows stay captured even though hidden; the native axis owner includes them.
                    series.Add(MultivariateChartPresentation.CorrespondenceSeries(model, False))
                    series.Add(MultivariateChartPresentation.CorrespondenceSeries(model, True))
                    axes = MultivariatePlotGeometry.CorrespondenceAxes(model)
                Else
                    values = MultivariatePlotGeometry.Contribution(model, request.Axis, request.RowContribution)
                    labels = MultivariateChartPresentation.ContributionLabels(model, request.RowContribution)
                End If
            End If
            views.Add(New MultivariatePlotViewSnapshot(binding, diagnostic, series, values, labels, axes, Nothing))
        Next
        Return New CorrespondencePlotSnapshot(model.IsMultiple, factors, model.Eigenvalues, model.Percents, rows, columns,
            model.PlotLabels(True, Nothing), model.PlotLabels(False, Nothing), projection.Axes, views)
    End Function
End Class

''' <summary>Completed PCA display matrices and existing geometry; three-dimensional data excludes native camera/render state.</summary>
Public NotInheritable Class ComponentPlotSnapshot
    Private ReadOnly _scores As Double(,), _loadings As Double(,), _eigen As Double(), _individual As Double(), _cumulative As Double(), _ids As Integer(), _variables As String(), _labels As String(), _groups As String()
    Friend Sub New(observations As Integer, variables As Integer, retained As Integer, scores As Double(,), loadings As Double(,), eigen As Double(),
                   individual As Double(), cumulative As Double(), ids As Integer(), names As String(), labels As String(), groups As String(),
                   axes As IEnumerable(Of MultivariateAxisMap), views As IEnumerable(Of MultivariatePlotViewSnapshot))
        ObservationCount = observations : VariableCount = variables : RetainedComponents = retained
        _scores = DirectCast(scores.Clone(), Double(,)) : _loadings = DirectCast(loadings.Clone(), Double(,))
        _eigen = Copy(eigen) : _individual = Copy(individual) : _cumulative = Copy(cumulative)
        _ids = Copy(ids) : _variables = Copy(names) : _labels = Copy(labels) : _groups = Copy(groups)
        Me.Axes = New List(Of MultivariateAxisMap)(axes).AsReadOnly() : Me.Views = New List(Of MultivariatePlotViewSnapshot)(views).AsReadOnly()
    End Sub
    Private Shared Function Copy(Of T)(values As T()) As T()
        Return If(values Is Nothing, Nothing, DirectCast(values.Clone(), T()))
    End Function
    Public ReadOnly Property ObservationCount As Integer
    Public ReadOnly Property VariableCount As Integer
    Public ReadOnly Property RetainedComponents As Integer
    Public ReadOnly Property Scores As Double(,)
        Get
            Return DirectCast(_scores.Clone(), Double(,))
        End Get
    End Property
    Public ReadOnly Property Loadings As Double(,)
        Get
            Return DirectCast(_loadings.Clone(), Double(,))
        End Get
    End Property
    Public ReadOnly Property Eigenvalues As Double()
        Get
            Return Copy(_eigen)
        End Get
    End Property
    Public ReadOnly Property IndividualPercent As Double()
        Get
            Return Copy(_individual)
        End Get
    End Property
    Public ReadOnly Property CumulativePercent As Double()
        Get
            Return Copy(_cumulative)
        End Get
    End Property
    Public ReadOnly Property ModelRowIds As Integer()
        Get
            Return Copy(_ids)
        End Get
    End Property
    Public ReadOnly Property VariableNames As String()
        Get
            Return Copy(_variables)
        End Get
    End Property
    Public ReadOnly Property ObservationLabels As String()
        Get
            Return Copy(_labels)
        End Get
    End Property
    Public ReadOnly Property Groups As String()
        Get
            Return Copy(_groups)
        End Get
    End Property
    Public ReadOnly Property Axes As IReadOnlyList(Of MultivariateAxisMap)
    Public ReadOnly Property Views As IReadOnlyList(Of MultivariatePlotViewSnapshot)

    Public Shared Function Capture(model As PCA, projection As MultivariateComponentProjection) As ComponentPlotSnapshot
        If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
        If projection Is Nothing Then Throw New ArgumentNullException(NameOf(projection))
        If projection.Input.Kind <> MultivariateAnalysisKind.PCA Then Throw New ArgumentException("PCA projection is required.")
        'The v1 snapshot encodes availability from retained dimensions. Refuse a new fit whose requested views need a separate rank check.
        If model.PlotComponentCount < model.NoExtractComponents AndAlso
            projection.PlotData.Any(Function(binding) binding.Request.MinimumDimensions <= model.NoExtractComponents AndAlso
                                        binding.Request.MinimumDimensions > model.PlotComponentCount) Then
            Throw New NotSupportedException("This component snapshot cannot represent a requested PCA view with unresolved retained directions.")
        End If
        Dim scores = model.ReducedDataset, loadings = model.GetLoadings, eigen = model.Eigenvalues
        Dim labels = MultivariateChartPresentation.ScoreLabels(model, projection.Input.RowLabels)
        Dim groups = MultivariateChartPresentation.NormalizeGroups(projection.Input.GroupLabels, model.ObservationCount)
        Dim views As New List(Of MultivariatePlotViewSnapshot)
        For Each binding In projection.PlotData
            Dim request = binding.Request, diagnostic = If(model.NoExtractComponents < request.MinimumDimensions,
                "PCA view unavailable: requires " & request.MinimumDimensions.ToString(Globalization.CultureInfo.InvariantCulture) & " retained components.", String.Empty)
            Dim series As New List(Of MultivariatePointSeries), values As Double() = Nothing, names As String() = Nothing, axes As MultivariateAxes = Nothing, biplot As BiplotCoordinates = Nothing
            If diagnostic = String.Empty Then
                Select Case request.Kind
                    Case MultivariatePlotKind.Scree
                        values = model.PercentExpl : names = model.XaxisComponents.Select(Function(value) value.ToString(Globalization.CultureInfo.CurrentCulture)).ToArray()
                    Case MultivariatePlotKind.Scores2D
                        Dim x = MultivariatePlotGeometry.Column(scores, 0), y = MultivariatePlotGeometry.Column(scores, 1)
                        series.AddRange(MultivariateChartPresentation.PartitionedPcaScoreSeries(x, y, labels, groups, modelRowIds:=model.RowIds))
                        axes = MultivariatePlotGeometry.Axes(x, y)
                    Case MultivariatePlotKind.Loadings2D
                        Dim x = MultivariatePlotGeometry.Column(loadings, 0), y = MultivariatePlotGeometry.Column(loadings, 1)
                        series.Add(New MultivariatePointSeries("Loadings", x, y, model.VariableNames, Enumerable.Range(0, x.Length).ToArray(), MultivariatePlotDataRole.CoreLoadings, axisKind:=MultivariateSemanticAxis.LoadingVariables))
                        axes = MultivariatePlotGeometry.SymmetricAxes(x, y)
                    Case MultivariatePlotKind.Biplot
                        biplot = MultivariatePlotGeometry.Biplot(scores, loadings, eigen, model.ObservationCount, model.VariableCount, request.Scaling)
                        series.AddRange(MultivariateChartPresentation.PartitionedPcaScoreSeries(biplot.ScoreX, biplot.ScoreY, labels, groups, modelRowIds:=model.RowIds))
                        axes = MultivariatePlotGeometry.CombinedAxes(biplot.ScoreX, biplot.ScoreY, biplot.LoadingX, biplot.LoadingY)
                    Case MultivariatePlotKind.Scores3D, MultivariatePlotKind.Loadings3D
                        'All three original columns remain in Scores/Loadings with their binding and labels.
                End Select
            End If
            views.Add(New MultivariatePlotViewSnapshot(binding, diagnostic, series, values, names, axes, biplot))
        Next
        Return New ComponentPlotSnapshot(model.ObservationCount, model.VariableCount, model.NoExtractComponents, scores, loadings, eigen,
            model.PercentExpl, model.PercentExplCum, model.RowIds, model.VariableNames, labels, groups, projection.Axes, views)
    End Function
End Class
