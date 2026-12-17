Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.Serialization

Partial Public NotInheritable Class PortableOutputCodec
    Friend Const TheilSenTableId As String = "table-theil-sen-simple-regression"
    Private Const TheilSenMethod As String = "theil-sen-separate-medians"
    Private Shared ReadOnly TheilSenRows As String() = {TheilSenApplicationService.ReportTitle,
        "Number of data points", "Number of X-ties", "Median slope", "Intercept", "Equation",
        "Slope confidence lower", "Slope confidence upper", "Significance level", "Valid slopes"}

    Friend Shared Sub ValidateRankOutput(document As OutputDocument)
        If document.Kendall IsNot Nothing OrElse document.TheilSen IsNot Nothing Then
            If (document.Kendall IsNot Nothing AndAlso document.TheilSen IsNot Nothing) OrElse
                document.PairedWitness IsNot Nothing OrElse document.Spearman IsNot Nothing OrElse
                document.Wilcoxon IsNot Nothing OrElse document.BlockedSubjects IsNot Nothing OrElse document.OutlierWitness IsNot Nothing Then
                Throw Invalid("A rank analysis requires its own document.")
            End If
        End If
        ValidateKendallOutput(document)
        ValidateTheilSenOutput(document)
    End Sub

    Friend Shared Function CaptureTheilSenWitness(detail As TheilSenAnalysisResult, includePlot As Boolean) As TheilSenWitness
        Dim budget As New Budget()
        Dim result As New TheilSenWitness With {
            .Version = 2, .Method = TheilSenMethod, .Input = CaptureRankInput(detail.Input, budget),
            .Alpha = DoubleBits(detail.Options.Alpha), .XTies = CInt(detail.XTies), .Slope = If(TheilSenApplicationService.Finite(detail.Slope), DoubleBits(detail.Slope), Nothing),
            .Intercept = If(TheilSenApplicationService.Finite(detail.Intercept), DoubleBits(detail.Intercept), Nothing),
            .Equation = If(detail.Equation Is Nothing, Nothing, EncodeText(detail.Equation, budget)),
            .Interval = If(detail.ConfidenceLower.HasValue, "approximate", "unavailable"), .PlotState = If(detail.PlotArtifact Is Nothing, "unavailable", If(includePlot, "included", "table-only")),
            .IncludeDescriptive = detail.Options.IncludeDescriptive
        }
        If detail.ConfidenceLower.HasValue Then
            result.Limits = {DoubleBits(detail.ConfidenceLower.Value), DoubleBits(detail.ConfidenceUpper.Value)}
        End If
        If detail.PlotArtifact IsNot Nothing Then
            result.Endpoints = detail.PlotArtifact.Data.ScatterGeometry.Series(1).YValues.Select(AddressOf DoubleBits).ToArray()
        End If
        If result.IncludeDescriptive Then
            result.Descriptive = CaptureTable(New OutputTableArtifact("table-1", detail.Tables(1).Model), budget)
        End If
        Return result
    End Function

    Private Shared Sub ValidateTheilSenOutput(document As OutputDocument)
        Dim tables = document.Artifacts.OfType(Of OutputTableArtifact)().ToArray()
        Dim plots = document.Artifacts.OfType(Of OutputPlotArtifact)().ToArray()
        Dim witness = document.TheilSen
        If witness Is Nothing Then
            If tables.Any(Function(table) table.Id = TheilSenTableId OrElse (table.Model.RowCount > 0 AndAlso table.Model.ColumnCount > 0 AndAlso
                     Object.Equals(table.Model.Values(0, 0), TheilSenApplicationService.ReportTitle))) OrElse
                plots.Any(Function(plot) plot.ReferenceKey = TheilSenApplicationService.PlotKey OrElse plot.Data?.Kind = "theil-sen-scatter") Then
                Throw Invalid("Theil-Sen output requires a completed model witness.")
            End If
            Return
        End If
        Dim corrected = witness.Version = 2
        If (Not corrected AndAlso witness.Version <> 1) OrElse witness.Method <> TheilSenMethod OrElse
            (Not corrected AndAlso (witness.Interval <> "withheld" OrElse witness.Limits IsNot Nothing OrElse witness.Endpoints IsNot Nothing)) OrElse
            (corrected AndAlso witness.Interval <> "approximate" AndAlso witness.Interval <> "unavailable") Then
            Throw Invalid("Invalid Theil-Sen method or interval availability.")
        End If
        Dim budget As New Budget()
        Dim pairs = ReadRankInput(witness.Input, budget)
        Dim x = pairs(0), y = pairs(1)
        Dim tied = x.GroupBy(Function(value) value).Sum(Function(group) CLng(group.Count()) * (group.Count() - 1L) \ 2L)
        Dim valid = CLng(x.Length) * (x.Length - 1L) \ 2L - tied
        Dim slope = ReadTheilSenFinite(witness.Slope), intercept = ReadTheilSenFinite(witness.Intercept), alpha = ReadDouble(witness.Alpha)
        Dim pointFit = slope.HasValue AndAlso intercept.HasValue
        If witness.Version = 1 AndAlso Not pointFit Then Throw Invalid("Missing Theil-Sen coefficients.")
        If (witness.Equation IsNot Nothing) <> pointFit OrElse (Not pointFit AndAlso witness.PlotState <> "unavailable") Then
            Throw Invalid("Theil-Sen equation or plot availability disagrees with the fit.")
        End If
        Dim limits = ReadTheilSenPair(witness.Limits, witness.Interval = "approximate")
        If limits(0) > limits(1) OrElse (slope.HasValue AndAlso (limits(0) > slope OrElse limits(1) < slope)) Then
            Throw Invalid("Theil-Sen confidence limits contradict the slope.")
        End If
        If limits(0).HasValue Then
            Dim n = CLng(x.Length)
            If n * (n - 1L) * (2L * n + 5L) <= TheilSenTieSum(x) + TheilSenTieSum(y) Then
                Throw Invalid("Theil-Sen confidence limits require positive Sen variance.")
            End If
        End If
        Dim endpoints = ReadTheilSenPair(witness.Endpoints, corrected AndAlso (witness.PlotState = "included" OrElse witness.PlotState = "table-only"))
        If x.Length < 2 OrElse x.Length > 2000 OrElse valid < 1 OrElse tied <> witness.XTies OrElse
            Not NormalFinite(alpha) OrElse
            alpha < 0.001R OrElse alpha > 0.999R Then Throw Invalid("Theil-Sen pair counts or fitted values are invalid.")
        If endpoints(0).HasValue Then
            Dim direction = endpoints(1).Value.CompareTo(endpoints(0).Value)
            If direction <> 0 AndAlso direction <> Math.Sign(slope.Value) Then Throw Invalid("Theil-Sen fitted endpoints contradict the slope direction.")
        End If
        If tables.Length <> If(witness.IncludeDescriptive, 2, 1) OrElse tables(0).Id <> TheilSenTableId Then
            Throw Invalid("Unexpected Theil-Sen table order.")
        End If
        Dim tableModel = tables(0).Model
        If tableModel.RowCount <> TheilSenRows.Length OrElse tableModel.ColumnCount <> 2 OrElse
            tableModel.TitleRows <> 1 OrElse tableModel.HeaderTopRows <> 0 OrElse tableModel.HeaderLeftColumns <> 1 OrElse
            tableModel.FooterRows <> 0 OrElse tableModel.PvalueCells.Any() OrElse tableModel.PvalueColumns.Any() Then
            Throw Invalid("Invalid Theil-Sen report structure.")
        End If
        Dim equation = If(witness.Equation Is Nothing, Nothing, DecodeText(witness.Equation, budget))
        Dim expected As Object() = {Nothing, x.Length, tied, slope, intercept, equation, limits(0), limits(1), alpha, valid}
        For row = 0 To TheilSenRows.Length - 1
            Dim label = If(corrected AndAlso row = 6, TheilSenApplicationService.LowerLabel,
                           If(corrected AndAlso row = 7, TheilSenApplicationService.UpperLabel, TheilSenRows(row)))
            If Not Object.Equals(tableModel.Values(row, 0), label) OrElse
                Not Object.Equals(tableModel.Values(row, 1), expected(row)) Then Throw Invalid("Theil-Sen report contradicts the completed model.")
        Next
        Dim xName = DecodeText(witness.Input.FirstName, budget), yName = DecodeText(witness.Input.SecondName, budget)
        If witness.IncludeDescriptive Then
            If tables(1).Id <> "table-1" OrElse witness.Descriptive Is Nothing Then Throw Invalid("Missing Theil-Sen descriptives.")
            ValidateSpearmanDescriptive(tables(1), witness.Descriptive, {yName, xName}, {y, x}, budget)
        ElseIf witness.Descriptive IsNot Nothing Then
            Throw Invalid("Unexpected Theil-Sen descriptives.")
        End If
        Select Case witness.PlotState
            Case "table-only", "unavailable"
                If plots.Length <> 0 Then Throw Invalid("Theil-Sen plot availability disagrees with the document.")
            Case "included"
                If plots.Length <> 1 Then Throw Invalid("Theil-Sen requires one fitted plot.")
                ValidateTheilSenPlot(plots(0), witness, xName, yName, x, y, slope.Value, intercept.Value, endpoints)
            Case Else
                Throw Invalid("Unknown Theil-Sen plot state.")
        End Select
    End Sub

    Private Shared Sub ValidateTheilSenPlot(artifact As OutputPlotArtifact, witness As TheilSenWitness, xName As String, yName As String,
                                           x As Double(), y As Double(), slope As Double, intercept As Double, endpoints As Double?())
        Dim plot = artifact.Data?.ScatterGeometry
        If artifact.ReferenceKey <> TheilSenApplicationService.PlotKey OrElse artifact.Id <> "plot-" & artifact.ReferenceKey OrElse
            artifact.Data?.Kind <> "theil-sen-scatter" OrElse plot Is Nothing OrElse Not plot.Available OrElse plot.Logarithmic OrElse
            plot.Key <> artifact.ReferenceKey OrElse plot.Title <> TheilSenApplicationService.PlotTitle OrElse
            plot.XAxisTitle <> xName OrElse plot.YAxisTitle <> yName OrElse plot.Series.Count <> 2 Then
            Throw Invalid("Theil-Sen plot axes or identity disagree with the completed model.")
        End If
        Dim observed = plot.Series(0), fitted = plot.Series(1)
        Dim xmin = x.Min(), xmax = x.Max()
        Dim line = If(witness.Version = 2, {endpoints(0).Value, endpoints(1).Value},
                      {intercept + slope * xmin, intercept + slope * xmax})
        Dim labels = witness.Input.Pairs.Select(Function(pair) TheilSenApplicationService.PointLabel(pair.First.WorksheetRow, pair.Ordinal))
        If observed.Name <> "Observed pairs" OrElse Not observed.Markers OrElse observed.Connect OrElse observed.Dashed OrElse
            Not observed.XValues.SequenceEqual(x) OrElse Not observed.YValues.SequenceEqual(y) OrElse Not observed.Labels.SequenceEqual(labels) OrElse
            fitted.Name <> "Nonparametric Fit" OrElse fitted.Markers OrElse Not fitted.Connect OrElse fitted.Dashed OrElse fitted.Labels.Length <> 0 OrElse
            Not fitted.XValues.SequenceEqual({xmin, xmax}) OrElse
            Not fitted.YValues.SequenceEqual(line) Then
            Throw Invalid("Theil-Sen plot disagrees with the admitted rows or fitted endpoints.")
        End If
    End Sub

    Private Shared Function TheilSenTieSum(values As Double()) As Long
        Return values.GroupBy(Function(value) value).Sum(
            Function(group)
                Dim count = CLng(group.Count())
                Return count * (count - 1L) * (2L * count + 5L)
            End Function)
    End Function

    Private Shared Function ReadTheilSenPair(bits As String(), expected As Boolean) As Double?()
        If (bits IsNot Nothing) <> expected Then Throw Invalid("Theil-Sen numeric availability disagrees.")
        If bits Is Nothing Then Return {Nothing, Nothing}
        If bits.Length <> 2 OrElse bits(0) Is Nothing OrElse bits(1) Is Nothing Then Throw Invalid("Theil-Sen numeric pair is incomplete.")
        Return {ReadTheilSenFinite(bits(0)), ReadTheilSenFinite(bits(1))}
    End Function

    Private Shared Function ReadTheilSenFinite(bits As String) As Double?
        If bits Is Nothing Then Return Nothing
        Dim value = ReadDouble(bits)
        If Not NormalFinite(value) Then Throw Invalid("Theil-Sen numeric value must be finite.")
        Return value
    End Function

    Private Shared Function TheilSenMemberShape(owner As String, name As String) As String
        If owner <> "theil-sen-witness" Then Return Nothing
        Select Case name
            Case "version", "xTies" : Return "number"
            Case "method", "alpha", "interval", "plotState" : Return "string"
            Case "slope", "intercept", "equation" : Return "string?"
            Case "input" : Return "object:rank-input"
            Case "includeDescriptive" : Return "boolean"
            Case "descriptive" : Return "object:table?"
            Case "limits", "endpoints" : Return "array:string?"
        End Select
        Return Nothing
    End Function

    <DataContract(Name:="theil-sen-witness", Namespace:=ContractNamespace)>
    Friend NotInheritable Class TheilSenWitness
        <DataMember(Name:="version", Order:=0, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="method", Order:=1, IsRequired:=True)> Public Property Method As String
        <DataMember(Name:="input", Order:=2, IsRequired:=True)> Public Property Input As RankInputWitness
        <DataMember(Name:="alpha", Order:=3, IsRequired:=True)> Public Property Alpha As String
        <DataMember(Name:="xTies", Order:=4, IsRequired:=True)> Public Property XTies As Integer
        <DataMember(Name:="slope", Order:=5, IsRequired:=True)> Public Property Slope As String
        <DataMember(Name:="intercept", Order:=6, IsRequired:=True)> Public Property Intercept As String
        <DataMember(Name:="equation", Order:=7, IsRequired:=True)> Public Property Equation As String
        <DataMember(Name:="interval", Order:=8, IsRequired:=True)> Public Property Interval As String
        <DataMember(Name:="plotState", Order:=9, IsRequired:=True)> Public Property PlotState As String
        <DataMember(Name:="includeDescriptive", Order:=10, IsRequired:=True)> Public Property IncludeDescriptive As Boolean
        <DataMember(Name:="descriptive", Order:=11, IsRequired:=True)> Public Property Descriptive As WireTable
        <DataMember(Name:="limits", Order:=12, EmitDefaultValue:=False)> Public Property Limits As String()
        <DataMember(Name:="endpoints", Order:=13, EmitDefaultValue:=False)> Public Property Endpoints As String()
    End Class
End Class
