Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.Serialization
Imports BESHStatNG.Core

Partial Public NotInheritable Class PortableOutputCodec
    Private Const CorrespondenceSchema As String = "beshstat.plot.correspondence"
    Private Const ComponentsSchema As String = "beshstat.plot.components"
    Private Shared ReadOnly MultiAxisNames As String() = {"Observations", "ScoreObservations", "InputVariables", "LoadingVariables", "RetainedComponents", "Categories", "VariableCategoryBlocks", "CorrespondenceFactors", "ContingencyRows", "ContingencyColumns", "EigenComponents", "PresentationHeaders", "ObservationIdentity", "ObservationGrouping"}
    Private Shared ReadOnly MultiStateNames As String() = {"Known", "Unavailable", "Ambiguous"}
    Private Shared ReadOnly MultiRoleNames As String() = {"CoreEigenvalues", "CoreScores", "CoreLoadings", "CoreBiplot", "CoreCorrespondence", "CoreContributions", "CoreDendrogram"}
    Private Shared ReadOnly MultiKindNames As String() = {"Scree", "Scores2D", "Loadings2D", "Biplot", "Scores3D", "Loadings3D", "Correspondence", "Contribution", "Dendrogram"}
    Private Shared ReadOnly MultiOrdinalNames As String() = {"ModelPositionZeroBased", "ClusterSlotZeroBased", "InputOrdinalOneBased"}

    Public Shared Function WriteCorrespondence(data As CorrespondencePlotSnapshot) As String
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        Dim b As New Budget(), wire As New WireCorrespondence With {.Multiple = data.IsMultiple, .Factors = data.FactorCount,
            .Eigen = MultiNumbers(data.Eigenvalues, b), .Percents = MultiMatrix(data.Percents, b), .Rows = MultiMatrix(data.RowFactors, b), .Columns = MultiMatrix(data.ColumnFactors, b),
            .RowLabels = MultiTexts(data.RowLabels, b), .ColumnLabels = MultiTexts(data.ColumnLabels, b), .Axes = MultiAxes(data.Axes, b), .Views = MultiViews(data.Views, b)}
        Return Serialize(New WireMultiEnvelope With {.Schema = CorrespondenceSchema, .Version = 1, .TextEncoding = TextEncoding, .Correspondence = wire})
    End Function

    Public Shared Function ReadCorrespondence(json As String) As CorrespondencePlotSnapshot
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
            Dim e = Deserialize(Of WireMultiEnvelope)(json, "multi-envelope", AddressOf MultiMemberShape)
            ValidateEnvelope(e.Schema, e.Version, e.TextEncoding, CorrespondenceSchema)
            If e.Correspondence Is Nothing OrElse e.Components IsNot Nothing Then Throw Invalid("Invalid correspondence profile union.")
            Dim d = e.Correspondence, b As New Budget(), eigen = MultiReadNumbers(d.Eigen, b), percents = MultiReadMatrix(d.Percents, b)
            Dim rows = MultiReadMatrix(d.Rows, b), columns = MultiReadMatrix(d.Columns, b), rowLabels = MultiReadTexts(d.RowLabels, b), columnLabels = MultiReadTexts(d.ColumnLabels, b)
            If d.Factors < 1 OrElse eigen.Length <> d.Factors OrElse percents.GetLength(0) <> d.Factors OrElse percents.GetLength(1) <> 2 OrElse
                rows.GetLength(1) <> d.Factors OrElse columns.GetLength(1) <> d.Factors OrElse rowLabels Is Nothing OrElse columnLabels Is Nothing OrElse
                (Not d.Multiple AndAlso rowLabels.Length <> rows.GetLength(0)) OrElse columnLabels.Length <> columns.GetLength(0) Then Throw Invalid("Invalid correspondence display shape.")
            Dim axes = MultiReadAxes(d.Axes, b), views = MultiReadViews(d.Views, b)
            For Each view In views
                Dim request = view.Binding.Request
                If request.Kind <> MultivariatePlotKind.Correspondence AndAlso request.Kind <> MultivariatePlotKind.Contribution Then Throw Invalid("Non-correspondence view in correspondence profile.")
                If view.Available AndAlso d.Factors < request.MinimumDimensions Then Throw Invalid("Correspondence view exceeds stored factor dimensions.")
                If view.Available AndAlso request.Kind = MultivariatePlotKind.Correspondence Then
                    If view.Series.Count <> 2 OrElse view.Axes Is Nothing OrElse view.Biplot IsNot Nothing OrElse view.Values IsNot Nothing OrElse view.Labels IsNot Nothing OrElse
                        view.Binding.DisplayRows = d.Multiple Then Throw Invalid("Invalid correspondence map facts.")
                    MultiMatchColumnSeries(view.Series(0), columns) : MultiMatchColumnSeries(view.Series(1), rows)
                ElseIf view.Available Then
                    Dim count = If(request.RowContribution, rows.GetLength(0), columns.GetLength(0))
                    If view.Values Is Nothing OrElse view.Values.Length <> count OrElse view.Labels Is Nothing OrElse view.Labels.Length <> count OrElse
                        view.Series.Count <> 0 OrElse view.Axes IsNot Nothing OrElse view.Biplot IsNot Nothing Then Throw Invalid("Invalid contribution view facts.")
                End If
            Next
            Return New CorrespondencePlotSnapshot(d.Multiple, d.Factors, eigen, percents, rows, columns, rowLabels, columnLabels, axes, views)
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable correspondence payload.", ex)
        End Try
    End Function

    Public Shared Function WriteComponents(data As ComponentPlotSnapshot) As String
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        Dim b As New Budget(), wire As New WireComponents With {.Observations = data.ObservationCount, .Variables = data.VariableCount, .Retained = data.RetainedComponents,
            .Scores = MultiMatrix(data.Scores, b), .Loadings = MultiMatrix(data.Loadings, b), .Eigen = MultiNumbers(data.Eigenvalues, b),
            .Individual = MultiNumbers(data.IndividualPercent, b), .Cumulative = MultiNumbers(data.CumulativePercent, b),
            .Ids = MultiIntegers(data.ModelRowIds, b), .Names = MultiTexts(data.VariableNames, b), .Labels = MultiTexts(data.ObservationLabels, b), .Groups = MultiTexts(data.Groups, b),
            .Axes = MultiAxes(data.Axes, b), .Views = MultiViews(data.Views, b)}
        Return Serialize(New WireMultiEnvelope With {.Schema = ComponentsSchema, .Version = 1, .TextEncoding = TextEncoding, .Components = wire})
    End Function

    Public Shared Function ReadComponents(json As String) As ComponentPlotSnapshot
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
            Dim e = Deserialize(Of WireMultiEnvelope)(json, "multi-envelope", AddressOf MultiMemberShape)
            ValidateEnvelope(e.Schema, e.Version, e.TextEncoding, ComponentsSchema)
            If e.Components Is Nothing OrElse e.Correspondence IsNot Nothing Then Throw Invalid("Invalid component profile union.")
            Dim d = e.Components, b As New Budget(), scores = MultiReadMatrix(d.Scores, b), loadings = MultiReadMatrix(d.Loadings, b)
            Dim eigen = MultiReadNumbers(d.Eigen, b), individual = MultiReadNumbers(d.Individual, b), cumulative = MultiReadNumbers(d.Cumulative, b)
            Dim ids = MultiReadIntegers(d.Ids, b), names = MultiReadTexts(d.Names, b), labels = MultiReadTexts(d.Labels, b), groups = MultiReadTexts(d.Groups, b)
            If d.Observations < 1 OrElse d.Variables < 1 OrElse d.Retained < 1 OrElse d.Retained > d.Variables OrElse
                scores.GetLength(0) <> d.Observations OrElse scores.GetLength(1) <> d.Retained OrElse loadings.GetLength(0) <> d.Variables OrElse loadings.GetLength(1) <> d.Retained OrElse
                eigen.Length <> d.Variables OrElse individual.Length <> eigen.Length OrElse cumulative.Length <> eigen.Length OrElse
                ids Is Nothing OrElse ids.Length <> d.Observations OrElse names Is Nothing OrElse names.Length <> d.Variables OrElse
                labels Is Nothing OrElse labels.Length <> d.Observations OrElse (groups IsNot Nothing AndAlso groups.Length <> d.Observations) Then Throw Invalid("Invalid component display shape.")
            Dim axes = MultiReadAxes(d.Axes, b), views = MultiReadViews(d.Views, b)
            For Each view In views
                Dim request = view.Binding.Request
                If request.Kind = MultivariatePlotKind.Correspondence OrElse request.Kind = MultivariatePlotKind.Contribution OrElse request.Kind = MultivariatePlotKind.Dendrogram Then Throw Invalid("Non-PCA view in component profile.")
                If view.Available <> (d.Retained >= request.MinimumDimensions) Then Throw Invalid("PCA view availability disagrees with retained dimensions.")
                If view.Available AndAlso request.Kind = MultivariatePlotKind.Biplot Then
                    If view.Biplot Is Nothing OrElse view.Axes Is Nothing OrElse view.Biplot.ScoreX.Length <> d.Observations OrElse view.Biplot.LoadingX.Length <> d.Variables Then Throw Invalid("Invalid stored biplot dimensions.")
                End If
            Next
            Return New ComponentPlotSnapshot(d.Observations, d.Variables, d.Retained, scores, loadings, eigen, individual, cumulative, ids, names, labels, groups, axes, views)
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable component payload.", ex)
        End Try
    End Function

    Private Shared Function MultiToken(value As Integer, names As String()) As String
        If value < 0 OrElse value >= names.Length Then Throw Invalid("Unsupported multivariate enum value.")
        Return names(value)
    End Function
    Private Shared Sub MultiMatchColumnSeries(series As MultivariatePointSeries, matrix As Double(,))
        Dim x = series.XValues, y = series.YValues
        If matrix.GetLength(1) < 2 OrElse x.Length <> matrix.GetLength(0) OrElse y.Length <> matrix.GetLength(0) Then Throw Invalid("Correspondence point and matrix shape mismatch.")
        For index = 0 To x.Length - 1
            If DoubleBits(x(index)) <> DoubleBits(matrix(index, 0)) OrElse DoubleBits(y(index)) <> DoubleBits(matrix(index, 1)) Then Throw Invalid("Correspondence point and matrix bits disagree.")
        Next
    End Sub
    Private Shared Function MultiEnum(value As String, names As String()) As Integer
        Dim index = Array.IndexOf(names, value)
        If index < 0 Then Throw Invalid("Unsupported multivariate enum token.")
        Return index
    End Function
    Private Shared Function MultiNumbers(values As Double(), b As Budget) As String()
        If values Is Nothing Then Return Nothing
        b.AddValues(values.Length) : Return EncodeDoubles(values)
    End Function
    Private Shared Function MultiReadNumbers(values As String(), b As Budget) As Double()
        If values Is Nothing Then Throw Invalid("Missing required multivariate numeric vector.")
        b.AddValues(values.Length) : Return DecodeDoubles(values)
    End Function
    Private Shared Function MultiIntegers(values As Integer(), b As Budget) As Integer()
        If values Is Nothing Then Return Nothing
        b.AddMetadata(values.Length) : Return DirectCast(values.Clone(), Integer())
    End Function
    Private Shared Function MultiReadIntegers(values As Integer(), b As Budget) As Integer()
        Return MultiIntegers(values, b)
    End Function
    Private Shared Function MultiTexts(values As String(), b As Budget) As WireMultiText()
        If values Is Nothing Then Return Nothing
        b.AddMetadata(values.Length)
        Return values.Select(Function(value) New WireMultiText With {.Value = If(value Is Nothing, Nothing, EncodeText(value, b))}).ToArray()
    End Function
    Private Shared Function MultiReadTexts(values As WireMultiText(), b As Budget) As String()
        If values Is Nothing Then Return Nothing
        b.AddMetadata(values.Length)
        Return values.Select(Function(value)
            If value Is Nothing Then Throw Invalid("Null multivariate text record.")
            Return If(value.Value Is Nothing, Nothing, DecodeText(value.Value, b))
        End Function).ToArray()
    End Function
    Private Shared Function MultiMatrix(values As Double(,), b As Budget) As WireMultiMatrix
        If values Is Nothing Then Throw Invalid("Missing required multivariate matrix.")
        ValidateDimensions(values.GetLength(0), values.GetLength(1)) : b.AddValues(values.LongLength)
        Return New WireMultiMatrix With {.Rows = values.GetLength(0), .Columns = values.GetLength(1), .Values = EncodeDoubles(values.Cast(Of Double)().ToArray())}
    End Function
    Private Shared Function MultiReadMatrix(w As WireMultiMatrix, b As Budget) As Double(,)
        If w Is Nothing OrElse w.Values Is Nothing Then Throw Invalid("Missing multivariate matrix.")
        ValidateDimensions(w.Rows, w.Columns)
        If w.Values.LongLength <> CLng(w.Rows) * w.Columns Then Throw Invalid("Multivariate matrix shape mismatch.")
        b.AddValues(w.Values.LongLength)
        Dim values(w.Rows - 1, w.Columns - 1) As Double, index = 0
        For row = 0 To w.Rows - 1
            For column = 0 To w.Columns - 1
                values(row, column) = ReadDouble(w.Values(index)) : index += 1
            Next
        Next
        Return values
    End Function
    Private Shared Function MultiAxes(values As IEnumerable(Of MultivariateAxisMap), b As Budget) As WireMultiAxis()
        Dim array = values.ToArray() : b.AddMetadata(array.Length)
        Return array.Select(Function(axis)
            If axis Is Nothing Then Throw Invalid("Null semantic axis.")
            b.AddMetadata(axis.Items.Count)
            Return New WireMultiAxis With {.Kind = MultiToken(CInt(axis.Kind), MultiAxisNames), .Items = axis.Items.Select(Function(item)
                If item Is Nothing Then Throw Invalid("Null semantic axis item.")
                Return New WireMultiAxisItem With {.Index = item.ResultIndex, .Name = If(item.Name Is Nothing, Nothing, EncodeText(item.Name, b)), .Position = item.SourcePosition,
                    .RowId = item.SourceRowId, .Key = If(item.SourceKey Is Nothing, Nothing, EncodeText(item.SourceKey, b)), .Label = If(item.DisplayLabel Is Nothing, Nothing, EncodeText(item.DisplayLabel, b)), .State = MultiToken(CInt(item.State), MultiStateNames)}
            End Function).ToArray()}
        End Function).ToArray()
    End Function
    Private Shared Function MultiReadAxes(values As WireMultiAxis(), b As Budget) As MultivariateAxisMap()
        If values Is Nothing Then Throw Invalid("Missing semantic axes.")
        b.AddMetadata(values.Length)
        Return values.Select(Function(axis)
            If axis Is Nothing OrElse axis.Items Is Nothing Then Throw Invalid("Missing semantic axis items.")
            b.AddMetadata(axis.Items.Length)
            Return New MultivariateAxisMap(CType(MultiEnum(axis.Kind, MultiAxisNames), MultivariateSemanticAxis), axis.Items.Select(Function(item)
                If item Is Nothing Then Throw Invalid("Null semantic axis item.")
                Return New MultivariateAxisItem(item.Index, If(item.Name Is Nothing, Nothing, DecodeText(item.Name, b)), item.Position, item.RowId,
                    If(item.Key Is Nothing, Nothing, DecodeText(item.Key, b)), If(item.Label Is Nothing, Nothing, DecodeText(item.Label, b)), CType(MultiEnum(item.State, MultiStateNames), MultivariateMappingState))
            End Function))
        End Function).ToArray()
    End Function
    Private Shared Function MultiShape(value As MultivariateArrayShape) As WireMultiShape
        If value Is Nothing Then Return Nothing
        ValidateDimensions(value.Rows, value.Columns)
        Return New WireMultiShape With {.Rows = value.Rows, .Columns = value.Columns, .Available = value.Available}
    End Function
    Private Shared Function MultiReadShape(value As WireMultiShape) As MultivariateArrayShape
        If value Is Nothing Then Return Nothing
        ValidateDimensions(value.Rows, value.Columns)
        Return New MultivariateArrayShape(value.Rows, value.Columns, value.Available)
    End Function
    Private Shared Function MultiSeries(s As MultivariatePointSeries, b As Budget) As WireMultiSeries
        If s Is Nothing Then Throw Invalid("Null multivariate point series.")
        Dim ids = s.ModelRowIds
        If ids IsNot Nothing Then b.AddMetadata(ids.Length)
        Return New WireMultiSeries With {.Name = If(s.Name Is Nothing, Nothing, EncodeText(s.Name, b)), .X = MultiNumbers(s.XValues, b), .Y = MultiNumbers(s.YValues, b),
            .Labels = MultiTexts(s.Labels, b), .Ordinals = MultiIntegers(s.SourceOrdinals, b), .Ids = If(ids Is Nothing, Nothing, ids.Select(Function(value) New WireMultiId With {.Value = value}).ToArray()),
            .Role = MultiToken(CInt(s.Role), MultiRoleNames), .OrdinalKind = MultiToken(CInt(s.OrdinalKind), MultiOrdinalNames),
            .AxisKind = If(s.SourceAxis Is Nothing, Nothing, MultiToken(CInt(s.SourceAxis.Kind), MultiAxisNames))}
    End Function
    Private Shared Function MultiReadSeries(s As WireMultiSeries, b As Budget) As MultivariatePointSeries
        If s Is Nothing Then Throw Invalid("Null multivariate point series.")
        Dim x = MultiReadNumbers(s.X, b), y = MultiReadNumbers(s.Y, b), labels = MultiReadTexts(s.Labels, b), ordinals = MultiReadIntegers(s.Ordinals, b), ids As Integer?() = Nothing
        If s.Ids IsNot Nothing Then
            b.AddMetadata(s.Ids.Length)
            ids = s.Ids.Select(Function(value)
                If value Is Nothing Then Throw Invalid("Null model ID wrapper.")
                Return value.Value
            End Function).ToArray()
        End If
        If x.Length <> y.Length OrElse ordinals Is Nothing OrElse ordinals.Length <> x.Length OrElse (labels IsNot Nothing AndAlso labels.Length <> x.Length) OrElse
            (ids IsNot Nothing AndAlso ids.Length <> x.Length) Then Throw Invalid("Multivariate point shape mismatch.")
        Dim ordinal = CType(MultiEnum(s.OrdinalKind, MultiOrdinalNames), MultivariateOrdinalKind)
        If (ordinal = MultivariateOrdinalKind.ClusterSlotZeroBased) <> (s.AxisKind Is Nothing) Then Throw Invalid("Multivariate source axis availability mismatch.")
        If ordinal = MultivariateOrdinalKind.InputOrdinalOneBased AndAlso s.AxisKind <> "Observations" Then Throw Invalid("Multivariate leaf source axis must be Observations.")
        Return New MultivariatePointSeries(If(s.Name Is Nothing, Nothing, DecodeText(s.Name, b)), x, y, labels, ordinals,
            CType(MultiEnum(s.Role, MultiRoleNames), MultivariatePlotDataRole), ordinal,
            If(s.AxisKind Is Nothing, MultivariateSemanticAxis.ScoreObservations, CType(MultiEnum(s.AxisKind, MultiAxisNames), MultivariateSemanticAxis)), ids)
    End Function
    Private Shared Function MultiViews(values As IEnumerable(Of MultivariatePlotViewSnapshot), b As Budget) As WireMultiView()
        Dim array = values.ToArray()
        If array.Length > MaximumArtifacts Then Throw Invalid("Too many multivariate views.")
        b.AddMetadata(array.Length)
        Return array.Select(Function(view)
            If view Is Nothing OrElse view.Binding Is Nothing OrElse view.Binding.Request Is Nothing Then Throw Invalid("Missing multivariate view binding.")
            Dim binding = view.Binding, request = binding.Request, axes = view.Axes, coordinates = view.Biplot
            b.AddMetadata(view.Series.Count)
            Return New WireMultiView With {.Kind = MultiToken(CInt(request.Kind), MultiKindNames), .Role = MultiToken(CInt(request.DataRole), MultiRoleNames), .Scaling = DoubleBits(request.Scaling),
                .Axis = request.Axis, .Row = request.RowContribution, .MinimumDimensions = request.MinimumDimensions,
                .RowAxis = MultiToken(CInt(binding.RowAxis), MultiAxisNames), .ColumnAxis = MultiToken(CInt(binding.ColumnAxis), MultiAxisNames), .RowShape = MultiShape(binding.RowPointShape), .ColumnShape = MultiShape(binding.ColumnPointShape), .DisplayRows = binding.DisplayRows,
                .Diagnostic = EncodeText(view.Diagnostic, b), .Available = view.Available, .Series = view.Series.Select(Function(series) MultiSeries(series, b)).ToArray(), .Values = MultiNumbers(view.Values, b), .Labels = MultiTexts(view.Labels, b),
                .Axes = If(axes Is Nothing, Nothing, New WireMultiAxes With {.Xmin = DoubleBits(axes.X.Min), .Xmax = DoubleBits(axes.X.Max), .Xmajor = DoubleBits(axes.X.Scale), .Ymin = DoubleBits(axes.Y.Min), .Ymax = DoubleBits(axes.Y.Max), .Ymajor = DoubleBits(axes.Y.Scale)}),
                .Biplot = If(coordinates Is Nothing, Nothing, New WireMultiBiplot With {.ScoreX = MultiNumbers(coordinates.ScoreX, b), .ScoreY = MultiNumbers(coordinates.ScoreY, b), .LoadingX = MultiNumbers(coordinates.LoadingX, b), .LoadingY = MultiNumbers(coordinates.LoadingY, b)})}
        End Function).ToArray()
    End Function
    Private Shared Function MultiReadViews(values As WireMultiView(), b As Budget) As MultivariatePlotViewSnapshot()
        If values Is Nothing OrElse values.Length > MaximumArtifacts Then Throw Invalid("Invalid multivariate views.")
        b.AddMetadata(values.Length)
        Return values.Select(Function(view)
            If view Is Nothing OrElse view.Series Is Nothing Then Throw Invalid("Missing multivariate view.")
            If view.Axis < 0 OrElse view.Axis > MaximumValues Then Throw Invalid("Invalid multivariate request axis.")
            Dim request As New MultivariatePlotIntent(CType(MultiEnum(view.Kind, MultiKindNames), MultivariatePlotKind), CType(MultiEnum(view.Role, MultiRoleNames), MultivariatePlotDataRole), ReadDouble(view.Scaling), view.Axis, view.Row)
            Dim diagnostic = DecodeText(view.Diagnostic, b)
            If request.MinimumDimensions <> view.MinimumDimensions OrElse (diagnostic = String.Empty) <> view.Available Then Throw Invalid("Inconsistent multivariate view flags.")
            Dim binding As New MultivariatePlotDataProjection(request, CType(MultiEnum(view.RowAxis, MultiAxisNames), MultivariateSemanticAxis), CType(MultiEnum(view.ColumnAxis, MultiAxisNames), MultivariateSemanticAxis), MultiReadShape(view.RowShape), MultiReadShape(view.ColumnShape), view.DisplayRows)
            b.AddMetadata(view.Series.Length)
            Dim axes As MultivariateAxes = Nothing, coordinates As BiplotCoordinates = Nothing
            If view.Axes IsNot Nothing Then
                Dim a = view.Axes
                axes = New MultivariateAxes(New ChartAxisScaleResult(ReadDouble(a.Xmin), ReadDouble(a.Xmax), ReadDouble(a.Xmajor)), New ChartAxisScaleResult(ReadDouble(a.Ymin), ReadDouble(a.Ymax), ReadDouble(a.Ymajor)))
            End If
            If view.Biplot IsNot Nothing Then
                Dim c = view.Biplot, sx = MultiReadNumbers(c.ScoreX, b), sy = MultiReadNumbers(c.ScoreY, b), lx = MultiReadNumbers(c.LoadingX, b), ly = MultiReadNumbers(c.LoadingY, b)
                If sx.Length <> sy.Length OrElse lx.Length <> ly.Length Then Throw Invalid("Biplot coordinate shape mismatch.")
                coordinates = New BiplotCoordinates(sx, sy, lx, ly)
            End If
            If Not view.Available AndAlso (view.Series.Length <> 0 OrElse view.Values IsNot Nothing OrElse view.Labels IsNot Nothing OrElse axes IsNot Nothing OrElse coordinates IsNot Nothing) Then Throw Invalid("Unavailable multivariate view carries fabricated geometry.")
            Return New MultivariatePlotViewSnapshot(binding, diagnostic, view.Series.Select(Function(series) MultiReadSeries(series, b)),
                If(view.Values Is Nothing, Nothing, MultiReadNumbers(view.Values, b)), MultiReadTexts(view.Labels, b), axes, coordinates)
        End Function).ToArray()
    End Function
    Private Shared Function MultiMemberShape(owner As String, member As String) As String
        Select Case owner
            Case "multi-envelope"
                Select Case member
                    Case "schema" : Return "string"
                    Case "version" : Return "number"
                    Case "textEncoding" : Return "string"
                    Case "correspondence" : Return "object:multi-correspondence?"
                    Case "components" : Return "object:multi-components?"
                End Select
            Case "multi-correspondence"
                Select Case member
                    Case "multiple" : Return "boolean"
                    Case "factors" : Return "number"
                    Case "eigen" : Return "array:string"
                    Case "percents" : Return "object:multi-matrix"
                    Case "rows" : Return "object:multi-matrix"
                    Case "columns" : Return "object:multi-matrix"
                    Case "rowLabels" : Return "array:multi-text"
                    Case "columnLabels" : Return "array:multi-text"
                    Case "axes" : Return "array:multi-axis"
                    Case "views" : Return "array:multi-view"
                End Select
            Case "multi-components"
                Select Case member
                    Case "observations" : Return "number"
                    Case "variables" : Return "number"
                    Case "retained" : Return "number"
                    Case "scores" : Return "object:multi-matrix"
                    Case "loadings" : Return "object:multi-matrix"
                    Case "eigen" : Return "array:string"
                    Case "individual" : Return "array:string"
                    Case "cumulative" : Return "array:string"
                    Case "ids" : Return "array:number?"
                    Case "names" : Return "array:multi-text?"
                    Case "labels" : Return "array:multi-text?"
                    Case "groups" : Return "array:multi-text?"
                    Case "axes" : Return "array:multi-axis"
                    Case "views" : Return "array:multi-view"
                End Select
            Case "multi-text"
                Select Case member
                    Case "value" : Return "string?"
                End Select
            Case "multi-id"
                Select Case member
                    Case "value" : Return "number?"
                End Select
            Case "multi-matrix"
                Select Case member
                    Case "rows" : Return "number"
                    Case "columns" : Return "number"
                    Case "values" : Return "array:string"
                End Select
            Case "multi-axis"
                Select Case member
                    Case "kind" : Return "string"
                    Case "items" : Return "array:multi-axis-item"
                End Select
            Case "multi-axis-item"
                Select Case member
                    Case "index" : Return "number"
                    Case "name" : Return "string?"
                    Case "position" : Return "number?"
                    Case "rowId" : Return "number?"
                    Case "key" : Return "string?"
                    Case "label" : Return "string?"
                    Case "state" : Return "string"
                End Select
            Case "multi-shape"
                Select Case member
                    Case "rows" : Return "number"
                    Case "columns" : Return "number"
                    Case "available" : Return "boolean"
                End Select
            Case "multi-series"
                Select Case member
                    Case "name" : Return "string?"
                    Case "x" : Return "array:string"
                    Case "y" : Return "array:string"
                    Case "labels" : Return "array:multi-text?"
                    Case "ordinals" : Return "array:number"
                    Case "ids" : Return "array:multi-id?"
                    Case "role" : Return "string"
                    Case "ordinalKind" : Return "string"
                    Case "axisKind" : Return "string?"
                End Select
            Case "multi-axes"
                Select Case member
                    Case "xmin" : Return "string"
                    Case "xmax" : Return "string"
                    Case "xmajor" : Return "string"
                    Case "ymin" : Return "string"
                    Case "ymax" : Return "string"
                    Case "ymajor" : Return "string"
                End Select
            Case "multi-biplot"
                Select Case member
                    Case "scoreX" : Return "array:string"
                    Case "scoreY" : Return "array:string"
                    Case "loadingX" : Return "array:string"
                    Case "loadingY" : Return "array:string"
                End Select
            Case "multi-view"
                Select Case member
                    Case "kind" : Return "string"
                    Case "role" : Return "string"
                    Case "scaling" : Return "string"
                    Case "axis" : Return "number"
                    Case "row" : Return "boolean"
                    Case "minimumDimensions" : Return "number"
                    Case "rowAxis" : Return "string"
                    Case "columnAxis" : Return "string"
                    Case "rowShape" : Return "object:multi-shape?"
                    Case "columnShape" : Return "object:multi-shape?"
                    Case "displayRows" : Return "boolean"
                    Case "diagnostic" : Return "string"
                    Case "available" : Return "boolean"
                    Case "series" : Return "array:multi-series"
                    Case "values" : Return "array:string?"
                    Case "labels" : Return "array:multi-text?"
                    Case "axes" : Return "object:multi-axes?"
                    Case "biplot" : Return "object:multi-biplot?"
                End Select
        End Select
        Return Nothing
    End Function

    <DataContract(Name:="multi-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireMultiEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="correspondence", Order:=3, IsRequired:=True)> Public Property Correspondence As WireCorrespondence
        <DataMember(Name:="components", Order:=4, IsRequired:=True)> Public Property Components As WireComponents
    End Class

    <DataContract(Name:="multi-correspondence", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireCorrespondence
        <DataMember(Name:="multiple", Order:=0, IsRequired:=True)> Public Property Multiple As Boolean
        <DataMember(Name:="factors", Order:=1, IsRequired:=True)> Public Property Factors As Integer
        <DataMember(Name:="eigen", Order:=2, IsRequired:=True)> Public Property Eigen As String()
        <DataMember(Name:="percents", Order:=3, IsRequired:=True)> Public Property Percents As WireMultiMatrix
        <DataMember(Name:="rows", Order:=4, IsRequired:=True)> Public Property Rows As WireMultiMatrix
        <DataMember(Name:="columns", Order:=5, IsRequired:=True)> Public Property Columns As WireMultiMatrix
        <DataMember(Name:="rowLabels", Order:=6, IsRequired:=True)> Public Property RowLabels As WireMultiText()
        <DataMember(Name:="columnLabels", Order:=7, IsRequired:=True)> Public Property ColumnLabels As WireMultiText()
        <DataMember(Name:="axes", Order:=8, IsRequired:=True)> Public Property Axes As WireMultiAxis()
        <DataMember(Name:="views", Order:=9, IsRequired:=True)> Public Property Views As WireMultiView()
    End Class

    <DataContract(Name:="multi-components", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireComponents
        <DataMember(Name:="observations", Order:=0, IsRequired:=True)> Public Property Observations As Integer
        <DataMember(Name:="variables", Order:=1, IsRequired:=True)> Public Property Variables As Integer
        <DataMember(Name:="retained", Order:=2, IsRequired:=True)> Public Property Retained As Integer
        <DataMember(Name:="scores", Order:=3, IsRequired:=True)> Public Property Scores As WireMultiMatrix
        <DataMember(Name:="loadings", Order:=4, IsRequired:=True)> Public Property Loadings As WireMultiMatrix
        <DataMember(Name:="eigen", Order:=5, IsRequired:=True)> Public Property Eigen As String()
        <DataMember(Name:="individual", Order:=6, IsRequired:=True)> Public Property Individual As String()
        <DataMember(Name:="cumulative", Order:=7, IsRequired:=True)> Public Property Cumulative As String()
        <DataMember(Name:="ids", Order:=8, IsRequired:=True)> Public Property Ids As Integer()
        <DataMember(Name:="names", Order:=9, IsRequired:=True)> Public Property Names As WireMultiText()
        <DataMember(Name:="labels", Order:=10, IsRequired:=True)> Public Property Labels As WireMultiText()
        <DataMember(Name:="groups", Order:=11, IsRequired:=True)> Public Property Groups As WireMultiText()
        <DataMember(Name:="axes", Order:=12, IsRequired:=True)> Public Property Axes As WireMultiAxis()
        <DataMember(Name:="views", Order:=13, IsRequired:=True)> Public Property Views As WireMultiView()
    End Class

    <DataContract(Name:="multi-text", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireMultiText
        <DataMember(Name:="value", Order:=0, IsRequired:=True)> Public Property Value As String
    End Class

    <DataContract(Name:="multi-id", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireMultiId
        <DataMember(Name:="value", Order:=0, IsRequired:=True)> Public Property Value As Integer?
    End Class

    <DataContract(Name:="multi-matrix", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireMultiMatrix
        <DataMember(Name:="rows", Order:=0, IsRequired:=True)> Public Property Rows As Integer
        <DataMember(Name:="columns", Order:=1, IsRequired:=True)> Public Property Columns As Integer
        <DataMember(Name:="values", Order:=2, IsRequired:=True)> Public Property Values As String()
    End Class

    <DataContract(Name:="multi-axis", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireMultiAxis
        <DataMember(Name:="kind", Order:=0, IsRequired:=True)> Public Property Kind As String
        <DataMember(Name:="items", Order:=1, IsRequired:=True)> Public Property Items As WireMultiAxisItem()
    End Class

    <DataContract(Name:="multi-axis-item", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireMultiAxisItem
        <DataMember(Name:="index", Order:=0, IsRequired:=True)> Public Property Index As Integer
        <DataMember(Name:="name", Order:=1, IsRequired:=True)> Public Property Name As String
        <DataMember(Name:="position", Order:=2, IsRequired:=True)> Public Property Position As Integer?
        <DataMember(Name:="rowId", Order:=3, IsRequired:=True)> Public Property RowId As Integer?
        <DataMember(Name:="key", Order:=4, IsRequired:=True)> Public Property Key As String
        <DataMember(Name:="label", Order:=5, IsRequired:=True)> Public Property Label As String
        <DataMember(Name:="state", Order:=6, IsRequired:=True)> Public Property State As String
    End Class

    <DataContract(Name:="multi-shape", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireMultiShape
        <DataMember(Name:="rows", Order:=0, IsRequired:=True)> Public Property Rows As Integer
        <DataMember(Name:="columns", Order:=1, IsRequired:=True)> Public Property Columns As Integer
        <DataMember(Name:="available", Order:=2, IsRequired:=True)> Public Property Available As Boolean
    End Class

    <DataContract(Name:="multi-series", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireMultiSeries
        <DataMember(Name:="name", Order:=0, IsRequired:=True)> Public Property Name As String
        <DataMember(Name:="x", Order:=1, IsRequired:=True)> Public Property X As String()
        <DataMember(Name:="y", Order:=2, IsRequired:=True)> Public Property Y As String()
        <DataMember(Name:="labels", Order:=3, IsRequired:=True)> Public Property Labels As WireMultiText()
        <DataMember(Name:="ordinals", Order:=4, IsRequired:=True)> Public Property Ordinals As Integer()
        <DataMember(Name:="ids", Order:=5, IsRequired:=True)> Public Property Ids As WireMultiId()
        <DataMember(Name:="role", Order:=6, IsRequired:=True)> Public Property Role As String
        <DataMember(Name:="ordinalKind", Order:=7, IsRequired:=True)> Public Property OrdinalKind As String
        <DataMember(Name:="axisKind", Order:=8, IsRequired:=True)> Public Property AxisKind As String
    End Class

    <DataContract(Name:="multi-axes", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireMultiAxes
        <DataMember(Name:="xmin", Order:=0, IsRequired:=True)> Public Property Xmin As String
        <DataMember(Name:="xmax", Order:=1, IsRequired:=True)> Public Property Xmax As String
        <DataMember(Name:="xmajor", Order:=2, IsRequired:=True)> Public Property Xmajor As String
        <DataMember(Name:="ymin", Order:=3, IsRequired:=True)> Public Property Ymin As String
        <DataMember(Name:="ymax", Order:=4, IsRequired:=True)> Public Property Ymax As String
        <DataMember(Name:="ymajor", Order:=5, IsRequired:=True)> Public Property Ymajor As String
    End Class

    <DataContract(Name:="multi-biplot", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireMultiBiplot
        <DataMember(Name:="scoreX", Order:=0, IsRequired:=True)> Public Property ScoreX As String()
        <DataMember(Name:="scoreY", Order:=1, IsRequired:=True)> Public Property ScoreY As String()
        <DataMember(Name:="loadingX", Order:=2, IsRequired:=True)> Public Property LoadingX As String()
        <DataMember(Name:="loadingY", Order:=3, IsRequired:=True)> Public Property LoadingY As String()
    End Class

    <DataContract(Name:="multi-view", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireMultiView
        <DataMember(Name:="kind", Order:=0, IsRequired:=True)> Public Property Kind As String
        <DataMember(Name:="role", Order:=1, IsRequired:=True)> Public Property Role As String
        <DataMember(Name:="scaling", Order:=2, IsRequired:=True)> Public Property Scaling As String
        <DataMember(Name:="axis", Order:=3, IsRequired:=True)> Public Property Axis As Integer
        <DataMember(Name:="row", Order:=4, IsRequired:=True)> Public Property Row As Boolean
        <DataMember(Name:="minimumDimensions", Order:=5, IsRequired:=True)> Public Property MinimumDimensions As Integer
        <DataMember(Name:="rowAxis", Order:=6, IsRequired:=True)> Public Property RowAxis As String
        <DataMember(Name:="columnAxis", Order:=7, IsRequired:=True)> Public Property ColumnAxis As String
        <DataMember(Name:="rowShape", Order:=8, IsRequired:=True)> Public Property RowShape As WireMultiShape
        <DataMember(Name:="columnShape", Order:=9, IsRequired:=True)> Public Property ColumnShape As WireMultiShape
        <DataMember(Name:="displayRows", Order:=10, IsRequired:=True)> Public Property DisplayRows As Boolean
        <DataMember(Name:="diagnostic", Order:=11, IsRequired:=True)> Public Property Diagnostic As String
        <DataMember(Name:="available", Order:=12, IsRequired:=True)> Public Property Available As Boolean
        <DataMember(Name:="series", Order:=13, IsRequired:=True)> Public Property Series As WireMultiSeries()
        <DataMember(Name:="values", Order:=14, IsRequired:=True)> Public Property Values As String()
        <DataMember(Name:="labels", Order:=15, IsRequired:=True)> Public Property Labels As WireMultiText()
        <DataMember(Name:="axes", Order:=16, IsRequired:=True)> Public Property Axes As WireMultiAxes
        <DataMember(Name:="biplot", Order:=17, IsRequired:=True)> Public Property Biplot As WireMultiBiplot
    End Class
End Class
