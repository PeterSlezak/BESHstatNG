Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Runtime.Serialization
Imports System.Runtime.Serialization.Json
Imports System.Text
Imports System.Threading
Imports System.Xml
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Agreement

''' <summary>
''' Opt-in version-one transport for the existing output document and scatter specification.
''' It does not change legacy emitters, evaluate inference, render charts or activate a host.
''' Semantic text is lossless UTF-16LE base64; floating values are exact IEEE bit strings.
''' Unknown ordinary members are ignored for forward metadata compatibility; duplicate members,
''' CLR type hints, malformed required members, unsupported schemas/versions and resource excess reject.
''' </summary>
Partial Public NotInheritable Class PortableOutputCodec
    Public Const MaximumCharacters As Integer = 8388608
    Public Const MaximumArtifacts As Integer = 1024
    Public Const MaximumValues As Integer = 100000
    Public Const MaximumDepth As Integer = 32

    Private Const DocumentSchema As String = "beshstat.output.document"
    Private Const PlotSchema As String = "beshstat.plot.scatter"
    Private Const TextEncoding As String = "utf16le-base64"
    Private Const ContractNamespace As String = "urn:beshstat:portable-output:v1"
    Private Const MaximumGraphItems As Integer = 1500000
    Private Shared ReadOnly Utf8 As New UTF8Encoding(False, True)
    Private Shared ReadOnly Invariant As CultureInfo = CultureInfo.InvariantCulture

    Private Sub New()
    End Sub

    ''' <summary>Writes an independent typed snapshot, retaining original CLR scalar types and table annotations.</summary>
    Public Shared Function WriteDocument(document As OutputDocument) As String
        Return WriteDocumentCore(document, validateRegressionBindings:=True)
    End Function

    Friend Shared Function WriteWorksheetPage(document As OutputDocument) As String
        Return WriteDocumentCore(document, validateRegressionBindings:=False)
    End Function

    Private Shared Function WriteDocumentCore(document As OutputDocument, validateRegressionBindings As Boolean) As String
        If document Is Nothing Then Throw New ArgumentNullException(NameOf(document))
        If document.Artifacts.Count > MaximumArtifacts Then Throw Invalid("Too many artifacts.")
        ValidateOutlierAnnotations(document)
        ValidateSymmetryOutput(document)
        ValidateCochranOutput(document)
        ValidatePairedTTestOutput(document)
        ValidateSpearmanOutput(document)
        ValidateWilcoxonOutput(document)
        ValidateRankOutput(document)
        ValidateBlockedSubjects(document)
        ValidateCategoricalOutput(document)
        ValidateAgreementOutput(document)
        ValidateSampleSizeOutput(document)
        If validateRegressionBindings Then ValidateRegressionDiagnosticOutput(document)
        Dim outliers = SelectPortableOutlierWitness(document)
        Dim budget As New Budget(), artifacts As New List(Of WireArtifact)()
        For Each artifact In document.Artifacts
            Dim item As New WireArtifact With {.Id = EncodeText(artifact.Id, budget), .Caption = EncodeText(artifact.Caption, budget)}
            Select Case artifact.Kind
                Case OutputArtifactKind.Table
                    Dim table = TryCast(artifact, OutputTableArtifact)
                    If table Is Nothing Then Throw Invalid("Unsupported table artifact.")
                    item.Kind = "table" : item.Table = CaptureTable(table, budget)
                Case OutputArtifactKind.Diagnostic
                    Dim diagnostic = TryCast(artifact, OutputDiagnosticArtifact)
                    If diagnostic Is Nothing Then Throw Invalid("Unsupported diagnostic artifact.")
                    item.Kind = "diagnostic"
                    item.Diagnostic = New WireDiagnostic With {.Severity = CInt(diagnostic.Severity), .Code = EncodeText(diagnostic.Code, budget),
                        .Message = EncodeText(diagnostic.Message, budget), .FieldPath = EncodeText(diagnostic.FieldPath, budget)}
                Case OutputArtifactKind.Plot
                    Dim plot = TryCast(artifact, OutputPlotArtifact)
                    If plot Is Nothing Then Throw Invalid("Unsupported plot reference artifact.")
                    item.Kind = "plot"
                    item.Reference = New WireReference With {.Key = EncodeText(plot.ReferenceKey, budget),
                        .Purpose = EncodeText(plot.Purpose, budget), .Description = EncodeText(plot.Description, budget)}
                    If plot.Data IsNot Nothing Then
                        If Not plot.Data.TransportAvailable Then Throw Invalid("Supplementary plot data exceeds the portable transport limits.")
                        ValidateSupplementaryPlotData(plot.Id, plot.Data.Kind, plot.Data.Payload, plot.Data.GeometryPayload,
                            plot.Data.Available, plot.Data.Diagnostic, plot.Data.Sources, plot.ReferenceKey)
                        item.Reference.Data = New WirePlotData With {.Version = plot.Data.Version, .Kind = plot.Data.Kind,
                            .Payload = EncodeText(plot.Data.Payload, budget), .Geometry = EncodeText(plot.Data.GeometryPayload, budget),
                            .Available = plot.Data.Available, .Diagnostic = EncodeText(plot.Data.Diagnostic, budget),
                            .Sources = CapturePlotSources(plot.Data.Sources, budget)}
                    End If
                Case Else
                    Throw Invalid("Unknown artifact kind.")
            End Select
            artifacts.Add(item)
        Next
        Dim version = If(outliers IsNot Nothing OrElse document.Wilcoxon IsNot Nothing OrElse document.BlockedSubjects IsNot Nothing OrElse
            document.Kendall IsNot Nothing OrElse document.TheilSen IsNot Nothing, 3,
            If(document.Artifacts.OfType(Of OutputPlotArtifact)().Any(Function(p) p.Data IsNot Nothing), 2, 1))
        Return Serialize(New WireDocument With {.Schema = DocumentSchema, .Version = version, .TextEncoding = TextEncoding,
            .Artifacts = artifacts.ToArray(), .OutlierAnnotations = outliers, .PairedTTest = document.PairedWitness,
            .Spearman = document.Spearman, .Wilcoxon = document.Wilcoxon, .BlockedSubjects = document.BlockedSubjects,
            .Kendall = document.Kendall, .TheilSen = document.TheilSen})
    End Function

    ''' <summary>Reads through the existing constructors; malformed wire throws FormatException, null API input ArgumentNullException.</summary>
    Public Shared Function ReadDocument(json As String) As OutputDocument
        Return ReadDocumentCore(json, validateRegressionBindings:=True)
    End Function

    Friend Shared Function ReadWorksheetPage(json As String) As OutputDocument
        Return ReadDocumentCore(json, validateRegressionBindings:=False)
    End Function

    Private Shared Function ReadDocumentCore(json As String, validateRegressionBindings As Boolean) As OutputDocument
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
        Dim wire = Deserialize(Of WireDocument)(json)
        If wire.Schema <> DocumentSchema OrElse wire.Version < 1 OrElse wire.Version > 3 OrElse
            wire.TextEncoding <> TextEncoding OrElse (wire.Version = 3) <>
            (wire.OutlierAnnotations IsNot Nothing OrElse wire.Wilcoxon IsNot Nothing OrElse wire.BlockedSubjects IsNot Nothing OrElse
             wire.Kendall IsNot Nothing OrElse wire.TheilSen IsNot Nothing) Then
            Throw Invalid("Unsupported document schema, version or text encoding.")
        End If
        If wire.OutlierAnnotations IsNot Nothing AndAlso wire.OutlierAnnotations.Method = "None" Then Throw Invalid("An outlier annotation witness requires an inference method.")
        If wire.Artifacts Is Nothing OrElse wire.Artifacts.Length > MaximumArtifacts Then Throw Invalid("Invalid artifact array.")
        Dim budget As New Budget(), artifacts As New List(Of OutputArtifact)()
        For Each item In wire.Artifacts
            If item Is Nothing Then Throw Invalid("Null artifact.")
            Dim id = DecodeText(item.Id, budget), caption = DecodeText(item.Caption, budget)
            Select Case item.Kind
                Case "table"
                    If item.Table Is Nothing OrElse item.Diagnostic IsNot Nothing OrElse item.Reference IsNot Nothing Then Throw Invalid("Invalid table union.")
                    artifacts.Add(New OutputTableArtifact(id, RestoreTable(item.Table, budget), caption))
                Case "diagnostic"
                    If item.Diagnostic Is Nothing OrElse item.Table IsNot Nothing OrElse item.Reference IsNot Nothing OrElse caption <> String.Empty Then Throw Invalid("Invalid diagnostic union.")
                    Dim d = item.Diagnostic
                    artifacts.Add(New OutputDiagnosticArtifact(id, CType(d.Severity, OutputDiagnosticSeverity), DecodeText(d.Code, budget),
                        DecodeText(d.Message, budget), DecodeText(d.FieldPath, budget)))
                Case "plot"
                    If item.Reference Is Nothing OrElse item.Table IsNot Nothing OrElse item.Diagnostic IsNot Nothing Then Throw Invalid("Invalid plot reference union.")
                    If item.Reference.Data Is Nothing Then
                        artifacts.Add(New OutputPlotArtifact(id, DecodeText(item.Reference.Key, budget), DecodeText(item.Reference.Purpose, budget),
                            caption, DecodeText(item.Reference.Description, budget)))
                    Else
                        If wire.Version = 1 Then Throw Invalid("Typed plot data requires a typed document version.")
                        Dim data = item.Reference.Data
                        If data.Version <> 1 Then Throw Invalid("Unsupported supplementary plot data version.")
                        Dim payload = DecodeText(data.Payload, budget), geometry = DecodeText(data.Geometry, budget), diagnostic = DecodeText(data.Diagnostic, budget)
                        Dim sources = RestorePlotSources(data.Sources, budget).ToArray()
                        Dim referenceKey = DecodeText(item.Reference.Key, budget)
                        ValidateSupplementaryPlotData(id, data.Kind, payload, geometry, data.Available, diagnostic, sources, referenceKey)
                        artifacts.Add(New OutputPlotArtifact(id, referenceKey, DecodeText(item.Reference.Purpose, budget),
                            New OutputPlotData(data.Kind, payload, geometry, data.Available, diagnostic, sources), caption, DecodeText(item.Reference.Description, budget)))
                    End If
                Case Else
                    Throw Invalid("Unknown artifact kind.")
            End Select
        Next
        If wire.Version = 2 AndAlso Not artifacts.OfType(Of OutputPlotArtifact)().Any(Function(p) p.Data IsNot Nothing) Then Throw Invalid("Document version two requires typed plot data.")
        Dim document As New OutputDocument(artifacts, wire.OutlierAnnotations, wire.PairedTTest, wire.Spearman, wire.Wilcoxon, wire.BlockedSubjects, wire.Kendall, wire.TheilSen)
        ValidateOutlierAnnotations(document)
        ValidateSymmetryOutput(document)
        ValidateCochranOutput(document)
        ValidatePairedTTestOutput(document)
        ValidateSpearmanOutput(document)
        ValidateWilcoxonOutput(document)
        ValidateRankOutput(document)
        ValidateBlockedSubjects(document)
        ValidateCategoricalOutput(document)
        ValidateAgreementOutput(document)
        ValidateSampleSizeOutput(document)
        If validateRegressionBindings Then ValidateRegressionDiagnosticOutput(document)
        Return document
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable output document.", ex)
        End Try
    End Function

    Private Shared Sub ValidateCategoricalOutput(document As OutputDocument)
        Const prefix As String = "table-contingency."
        Dim tables = document.Artifacts.OfType(Of OutputTableArtifact)().ToArray()
        Dim categorical = tables.Where(Function(table) table.Id.StartsWith(prefix, StringComparison.Ordinal)).ToArray()
        Dim plots = document.Artifacts.OfType(Of OutputPlotArtifact)().
            Where(Function(plot) plot.Data IsNot Nothing AndAlso plot.Data.Kind = "categorical-scatter").ToArray()
        If categorical.Length = 0 AndAlso plots.Length = 0 Then Return
        If categorical.Length = 0 OrElse categorical.Length <> tables.Length Then Throw Invalid("Categorical output requires one typed table family.")
        Dim first = categorical(0).Id
        Dim ids = {AnalysisIds.TwoByTwoTable, AnalysisIds.Proportions, AnalysisIds.RxCTable, AnalysisIds.MantelHaenszel}
        Dim method = ids.FirstOrDefault(Function(id) first = "table-" & id & "-0")
        If method Is Nothing OrElse Not categorical.Select(Function(table) table.Id).
            SequenceEqual(Enumerable.Range(0, categorical.Length).Select(Function(i) "table-" & method & "-" & i.ToString(CultureInfo.InvariantCulture))) Then
            Throw Invalid("Invalid categorical method table identity.")
        End If
        For Each plot In plots
            Dim ordinal = plot.ReferenceKey.StartsWith("ordinal.", StringComparison.Ordinal)
            If (ordinal AndAlso method <> AnalysisIds.RxCTable) OrElse (Not ordinal AndAlso method <> AnalysisIds.TwoByTwoTable) Then
                Throw Invalid("Categorical plot belongs to a different analysis.")
            End If
        Next
    End Sub

    Private Shared Sub ValidateAgreementOutput(document As OutputDocument)
        Const prefix As String = "table-agreement."
        Dim tables = document.Artifacts.OfType(Of OutputTableArtifact)().ToArray()
        Dim agreement = tables.Where(Function(table) table.Id.StartsWith(prefix, StringComparison.Ordinal)).ToArray()
        Dim plots = document.Artifacts.OfType(Of OutputPlotArtifact)().
            Where(Function(plot) {"passing-bablok-fit", "deming-fit", "bland-altman-limits", LinApplicationService.PlotKey}.Contains(plot.ReferenceKey) OrElse
                (plot.Data IsNot Nothing AndAlso plot.Data.Kind = "agreement-scatter")).ToArray()
        If agreement.Length = 0 AndAlso plots.Length = 0 Then Return
        If agreement.Length = 0 OrElse agreement.Length <> tables.Length Then Throw Invalid("Agreement output requires one typed table family.")
        Dim method = {AnalysisIds.PassingBablok, AnalysisIds.Icc, AnalysisIds.Deming, AnalysisIds.BlandAltman, AnalysisIds.Kappa, AnalysisIds.LinConcordance}.
            FirstOrDefault(Function(id) agreement(0).Id = "table-" & id & "-0")
        If method Is Nothing OrElse Not agreement.Select(Function(table) table.Id).
            SequenceEqual(Enumerable.Range(0, agreement.Length).Select(Function(i) "table-" & method & "-" & i.ToString(CultureInfo.InvariantCulture))) Then
            Throw Invalid("Invalid agreement method table identity.")
        End If
        For Each table In agreement
            Dim values = table.Model.Values
            Dim trend = method = AnalysisIds.BlandAltman AndAlso Object.Equals(values(0, 0), "Proportional Bias Check")
            Dim probabilityColumn = If(method = AnalysisIds.Kappa AndAlso Object.Equals(values(0, 0), "Hypothesis Test"), 2,
                If(method = AnalysisIds.LinConcordance AndAlso Object.Equals(values(0, 0), "Approximate Hypothesis Test"), 3, 0))
            If probabilityColumn > 0 Then ValidateAgreementProbability(table.Model, probabilityColumn)
            If (probabilityColumn = 0 AndAlso table.Model.PvalueColumns.Count <> 0) OrElse (Not trend AndAlso table.Model.PvalueCells.Count <> 0) OrElse
                (trend AndAlso (table.Model.PvalueCells.Count <> 1 OrElse values.GetLength(0) < 6 OrElse
                values.GetLength(1) <> 3 OrElse Not Object.Equals(values(5, 0), "Two-sided p-value") OrElse
                table.Model.PvalueCells(0).BodyRow <> 4 OrElse table.Model.PvalueCells(0).BodyColumn <> 1)) Then
                Throw Invalid("Invalid agreement p-value roles.")
            End If
            For Each value As Object In values
                If (TypeOf value Is Double OrElse TypeOf value Is Single) AndAlso
                    (Double.IsNaN(CDbl(value)) OrElse Double.IsInfinity(CDbl(value))) Then
                    Throw Invalid("Agreement output requires finite measurements and interval limits.")
                End If
            Next
        Next
        Dim plotKey = If(method = AnalysisIds.PassingBablok, "passing-bablok-fit",
            If(method = AnalysisIds.Deming, "deming-fit", If(method = AnalysisIds.BlandAltman, "bland-altman-limits",
                If(method = AnalysisIds.LinConcordance, LinApplicationService.PlotKey, Nothing))))
        If plots.Length > 1 OrElse (plots.Length = 1 AndAlso (plotKey Is Nothing OrElse plots(0).ReferenceKey <> plotKey OrElse
            plots(0).Data Is Nothing OrElse plots(0).Data.Kind <> "agreement-scatter")) OrElse
            document.Artifacts.OfType(Of OutputPlotArtifact)().Count() <> plots.Length Then
            Throw Invalid("Plot does not belong to this agreement method.")
        End If
        If method = AnalysisIds.PassingBablok Then
            If agreement.Length < 2 OrElse agreement.Length > 3 Then Throw Invalid("Missing Passing-Bablok coefficient table.")
            Dim coefficients = agreement(1).Model.Values
            If coefficients.GetLength(0) <> If(agreement.Length = 3, 5, 4) OrElse coefficients.GetLength(1) <> 6 OrElse
                Not Object.Equals(coefficients(2, 0), "Slope") OrElse Not Object.Equals(coefficients(3, 0), "Intercept") Then
                Throw Invalid("Invalid Passing-Bablok coefficient rows.")
            End If
            ValidateAgreementInterval(coefficients, 2, 5, allowUnbounded:=True)
            ValidateAgreementInterval(coefficients, 3, 5, allowUnbounded:=True)
            If plots.Length = 1 AndAlso plots(0).Data.Available Then
                Dim information = agreement(0).Model.Values
                Dim spec = plots(0).Data.ScatterGeometry
                If information.GetLength(0) <> 4 OrElse information.GetLength(1) <> 2 OrElse
                    Not Object.Equals(information(1, 1), spec.YAxisTitle) OrElse Not Object.Equals(information(2, 1), spec.XAxisTitle) OrElse
                    Not Object.Equals(information(3, 1), spec.Series(0).XValues.Length) OrElse
                    Not TypeOf coefficients(2, 1) Is Double OrElse Not TypeOf coefficients(3, 1) Is Double Then
                    Throw Invalid("Passing-Bablok plot contradicts the stored fit or observation roles.")
                End If
                Dim fitted = spec.Series(1), x = fitted.XValues
                Dim expected = ChartReferenceSeries.Affine(x(0), x(1), CDbl(coefficients(3, 1)), CDbl(coefficients(2, 1)))
                If x(0) <> spec.Series(0).XValues.Min() OrElse x(1) <> spec.Series(0).XValues.Max() OrElse
                    Not fitted.YValues.SequenceEqual(expected.YValues) Then Throw Invalid("Passing-Bablok lines contradict the stored fit.")
            End If
        ElseIf method = AnalysisIds.Deming OrElse method = AnalysisIds.BlandAltman Then
            ValidateNewAgreementOutput(agreement, If(plots.Length = 1, plots(0).Data.ScatterGeometry, Nothing), method)
        ElseIf method = AnalysisIds.Kappa Then
            ValidateKappaOutput(agreement)
        ElseIf method = AnalysisIds.LinConcordance Then
            ValidateLinOutput(agreement, If(plots.Length = 1, plots(0).Data.ScatterGeometry, Nothing))
        Else
            If agreement.Length <> 1 Then Throw Invalid("Invalid ICC table family.")
            Dim values = agreement(0).Model.Values
            If values.GetLength(1) <> 5 OrElse (values.GetLength(0) <> 2 AndAlso values.GetLength(0) <> 4) OrElse
                Not Object.Equals(values(0, 0), "Intraclass correlation coefficient") OrElse
                Not TypeOf values(1, 0) Is String OrElse Not DirectCast(values(1, 0), String).StartsWith("ICC(", StringComparison.Ordinal) Then
                Throw Invalid("Invalid ICC coefficient rows.")
            End If
            ValidateAgreementInterval(values, 1, 4)
            If values.GetLength(0) = 4 Then
                If Not Object.Equals(values(2, 0), "Repeatability coefficient") OrElse
                    Not Object.Equals(values(3, 0), "SEM (standard error of measurement)") OrElse
                    values(3, 2) IsNot Nothing OrElse values(3, 3) IsNot Nothing Then Throw Invalid("Invalid ICC supplement rows.")
                ValidateAgreementInterval(values, 2, 4)
            End If
        End If
    End Sub

    Private Shared Sub ValidateAgreementProbability(model As ResultTableOutputModel, column As Integer)
        Dim cells = model.Values
        If model.RowCount <> 3 OrElse model.ColumnCount <> 3 OrElse Not Object.Equals(cells(1, column - 1), "Two-sided p-value") Then
            Throw Invalid("Invalid agreement hypothesis table.")
        End If
        Dim p = cells(2, column - 1)
        Dim z = cells(2, column - 2)
        If p Is Nothing Then
            If model.PvalueColumns.Count <> 0 Then Throw Invalid("Unavailable agreement probability has a numeric role.")
        ElseIf Not TypeOf p Is Double OrElse Not TypeOf z Is Double OrElse CDbl(p) < 0.0R OrElse CDbl(p) > 1.0R OrElse
            ((CDbl(p) = 0.0R) <> (Math.Abs(CDbl(z)) >= AgreementHelpers.FirstZeroNormalProbabilityZ)) OrElse
            Not model.PvalueColumns.SequenceEqual({column}) Then
            Throw Invalid("Invalid agreement probability.")
        End If
    End Sub

    Private Shared Sub ValidateFittedAgreementInterval(summary As Object(,))
        ValidateAgreementInterval(summary, 2, 6)
        If (summary(2, 2) IsNot Nothing AndAlso summary(2, 6) IsNot Nothing) OrElse
            (summary(2, 4) IsNot Nothing AndAlso (Not TypeOf summary(2, 4) Is Double OrElse CDbl(summary(2, 4)) < 0.0R)) Then
            Throw Invalid("Contradictory agreement interval availability or standard error.")
        End If
    End Sub

    Private Shared Sub ValidateKappaOutput(tables As OutputTableArtifact())
        If tables.Length < 4 OrElse tables.Length > 6 Then Throw Invalid("Invalid Kappa table family.")
        Dim info = tables(0).Model.Values, summary = tables(1).Model.Values, square = tables(3).Model.Values
        If info.GetLength(0) <> 9 OrElse info.GetLength(1) <> 2 OrElse Not Object.Equals(info(0, 0), "Weighted Kappa Agreement") OrElse
            Not TypeOf info(3, 1) Is Integer OrElse Not TypeOf info(4, 1) Is Integer OrElse summary.GetLength(0) <> 7 OrElse
            summary.GetLength(1) <> 7 OrElse Not Object.Equals(summary(2, 0), "Kappa") OrElse
            Not Object.Equals(tables(2).Model.Values(0, 0), "Hypothesis Test") Then Throw Invalid("Invalid Kappa output tables.")
        ValidateFittedAgreementInterval(summary)
        Dim levels = CInt(info(3, 1)), count = CInt(info(4, 1)), weighting = TryCast(info(6, 1), String)
        Dim hypothesis = tables(2).Model.Values
        If Object.Equals(info(7, 1), "Analytical") AndAlso Object.Equals(summary(2, 4), 0.0R) AndAlso
            (hypothesis(2, 0) IsNot Nothing OrElse hypothesis(2, 1) IsNot Nothing) Then Throw Invalid("Kappa analytical Wald inference requires positive variance.")
        If levels < 2 OrElse levels > 100 OrElse count < 2 OrElse
            Not {"Unweighted", "Linear", "Quadratic", "CicchettiAllison", "FleissCohen"}.Contains(weighting) OrElse
            Not Object.Equals(square(0, 0), "Confusion Matrix") OrElse square.GetLength(0) <> levels + 2 OrElse
            square.GetLength(1) <> levels + 1 Then Throw Invalid("Invalid Kappa category square.")
        Dim weights As Object(,) = Nothing
        Dim requiredTables = If(levels <= 10, 5, 4)
        If tables.Length < requiredTables OrElse tables.Length > requiredTables + 1 OrElse
            (tables.Length > requiredTables AndAlso Not Object.Equals(tables.Last().Model.Values(0, 0), "Notes")) Then
            Throw Invalid("Unexpected Kappa table order or count.")
        End If
        If levels <= 10 Then
            weights = tables(4).Model.Values
            If Not Object.Equals(weights(0, 0), "Weight Matrix") OrElse weights.GetLength(0) <> levels + 2 OrElse
                weights.GetLength(1) <> levels + 1 Then Throw Invalid("Invalid Kappa weight matrix.")
        End If
        Dim labels As New HashSet(Of String)(StringComparer.Ordinal)
        Dim rowTotals(levels - 1) As Double, columnTotals(levels - 1) As Double
        Dim observed = 0.0R, weightedObserved = 0.0R
        For row = 0 To levels - 1
            Dim label = TryCast(square(row + 2, 0), String)
            If String.IsNullOrWhiteSpace(label) OrElse Not labels.Add(label) OrElse Not Object.Equals(square(1, row + 1), label) OrElse
                (weights IsNot Nothing AndAlso (Not Object.Equals(weights(1, row + 1), label) OrElse Not Object.Equals(weights(row + 2, 0), label))) Then
                Throw Invalid("Conflicting Kappa category order.")
            End If
            For column = 0 To levels - 1
                Dim weight = KappaAgreementWeight(weighting, row, column, levels)
                Dim cell = square(row + 2, column + 1)
                If Not TypeOf cell Is Double Then Throw Invalid("Invalid Kappa count type.")
                Dim amount = CDbl(cell)
                If amount < 0 OrElse amount > count OrElse amount <> Math.Truncate(amount) OrElse
                    (weights IsNot Nothing AndAlso (Not TypeOf weights(row + 2, column + 1) Is Double OrElse
                        CDbl(weights(row + 2, column + 1)) <> weight)) Then Throw Invalid("Invalid Kappa cell or weight.")
                rowTotals(row) += amount
                columnTotals(column) += amount
                If row = column Then observed += amount
                weightedObserved += weight * amount
            Next
        Next
        If rowTotals.Sum() <> count Then Throw Invalid("Kappa counts contradict the stored sample size.")
        Dim expected = 0.0R, weightedExpected = 0.0R
        For row = 0 To levels - 1
            expected += rowTotals(row) * columnTotals(row)
            For column = 0 To levels - 1
                weightedExpected += KappaAgreementWeight(weighting, row, column, levels) * rowTotals(row) * columnTotals(column)
            Next
        Next
        observed /= count
        weightedObserved /= count
        expected /= CDbl(count) * count
        weightedExpected /= CDbl(count) * count
        If Not SameAgreementNumber(summary(3, 1), observed) OrElse Not SameAgreementNumber(summary(4, 1), expected) OrElse
            Not SameAgreementNumber(summary(5, 1), weightedObserved) OrElse Not SameAgreementNumber(summary(6, 1), weightedExpected) OrElse
            Not SameAgreementNumber(summary(2, 1), (weightedObserved - weightedExpected) / (1.0R - weightedExpected), 0.000000001) Then
            Throw Invalid("Kappa statistics contradict the stored category square.")
        End If
    End Sub

    Private Shared Function KappaAgreementWeight(weighting As String, row As Integer, column As Integer, levels As Integer) As Double
        If weighting = "Unweighted" Then Return If(row = column, 1.0R, 0.0R)
        Dim distance = Math.Abs(row - column) / CDbl(levels - 1)
        Return 1.0R - If(weighting = "Linear" OrElse weighting = "CicchettiAllison", distance, distance * distance)
    End Function

    Private Shared Function SameAgreementNumber(stored As Object, expected As Double, Optional tolerance As Double = 0.00000000001) As Boolean
        Return TypeOf stored Is Double AndAlso Math.Abs(CDbl(stored) - expected) <= tolerance
    End Function

    Private Shared Sub ValidateLinOutput(tables As OutputTableArtifact(), plot As StatisticalPlotSpec)
        If tables.Length < 4 OrElse tables.Length > 6 Then Throw Invalid("Invalid concordance table family.")
        Dim info = tables(0).Model.Values, summary = tables(1).Model.Values
        If info.GetLength(0) <> 8 OrElse info.GetLength(1) <> 2 OrElse Not Object.Equals(info(0, 0), "Lin Concordance Correlation Coefficient") OrElse
            Not TypeOf info(3, 1) Is Integer OrElse CInt(info(3, 1)) < 3 OrElse summary.GetLength(0) <> 5 OrElse summary.GetLength(1) <> 7 OrElse
            Not Object.Equals(summary(2, 0), "Lin CCC") OrElse Not Object.Equals(summary(3, 0), "Pearson r") OrElse
            Not Object.Equals(summary(4, 0), "Bias-correction factor") OrElse
            Not Object.Equals(tables(3).Model.Values(0, 0), "Approximate Hypothesis Test") Then Throw Invalid("Invalid concordance output tables.")
        ValidateFittedAgreementInterval(summary)
        Dim hypothesis = tables(3).Model.Values
        If (summary(2, 1) Is Nothing AndAlso (hypothesis(2, 1) IsNot Nothing OrElse hypothesis(2, 2) IsNot Nothing)) OrElse
            (TypeOf summary(2, 6) Is String AndAlso DirectCast(summary(2, 6), String).Contains("undefined at exact concordance") AndAlso
            (hypothesis(2, 1) IsNot Nothing OrElse hypothesis(2, 2) IsNot Nothing)) Then Throw Invalid("Contradictory concordance inference availability.")
        If summary(2, 1) IsNot Nothing AndAlso (Not TypeOf summary(3, 1) Is Double OrElse Not TypeOf summary(4, 1) Is Double OrElse
            Not SameAgreementNumber(summary(2, 1), CDbl(summary(3, 1)) * CDbl(summary(4, 1)))) Then
            Throw Invalid("Concordance contradicts its precision and accuracy components.")
        End If
        If plot Is Nothing OrElse Not plot.Available Then Return
        Dim observed = plot.Series(0), identity = plot.Series(1), points = tables.Last().Model.Values
        If (hypothesis(2, 1) IsNot Nothing OrElse hypothesis(2, 2) IsNot Nothing) AndAlso
            (Object.Equals(summary(2, 1), 1.0R) AndAlso observed.XValues.SequenceEqual(observed.YValues) OrElse
             Object.Equals(summary(2, 1), -1.0R) AndAlso observed.XValues.SequenceEqual(observed.YValues.Select(Function(value) -value))) Then
            Throw Invalid("Fisher inference is unavailable for exact concordance.")
        End If
        If Not Object.Equals(info(1, 1), plot.XAxisTitle) OrElse Not Object.Equals(info(2, 1), plot.YAxisTitle) OrElse
            CInt(info(3, 1)) <> observed.XValues.Length OrElse points.GetLength(0) <> observed.XValues.Length + 2 OrElse
            points.GetLength(1) <> 3 OrElse Not Object.Equals(points(0, 0), "Plotted measurement pairs") OrElse
            Not identity.XValues.SequenceEqual({Math.Min(observed.XValues.Min(), observed.YValues.Min()),
                                                Math.Max(observed.XValues.Max(), observed.YValues.Max())}) Then
            Throw Invalid("Concordance plot contradicts the captured extent or identities.")
        End If
        For row = 0 To observed.XValues.Length - 1
            If Not Object.Equals(points(row + 2, 0), observed.Labels(row)) OrElse
                Not Object.Equals(points(row + 2, 1), observed.XValues(row)) OrElse
                Not Object.Equals(points(row + 2, 2), observed.YValues(row)) Then Throw Invalid("Concordance plot contradicts stored pairs.")
        Next
    End Sub

    Private Shared Sub ValidateNewAgreementOutput(tables As OutputTableArtifact(), plot As StatisticalPlotSpec, method As String)
        Dim deming = method = AnalysisIds.Deming
        If tables.Length < 2 Then Throw Invalid("Missing agreement estimate table.")
        Dim values = tables(1).Model.Values
        Dim names = If(deming, {"Slope", "Intercept"},
            {"Bias (test relative to reference)", "Lower limit of agreement", "Upper limit of agreement"})
        If values.GetLength(1) <> 7 OrElse values.GetLength(0) <> If(deming, 4, 7) Then Throw Invalid("Invalid agreement estimate table.")
        For i = 0 To names.Length - 1
            If Not Object.Equals(values(i + 2, 0), names(i)) OrElse Not TypeOf values(i + 2, 1) Is Double Then
                Throw Invalid("Invalid agreement estimate rows.")
            End If
            ValidateAgreementInterval(values, i + 2, 6)
        Next
        If Not deming Then ValidateBlandTrendTables(tables, plot)
        If plot Is Nothing OrElse Not plot.Available Then Return
        ValidateAgreementPointTable(tables.Last().Model.Values, plot, deming)
        If deming Then
            Dim observed = plot.Series(0), fitted = plot.Series(1), x = fitted.XValues
            Dim summary = tables(0).Model.Values
            If summary.GetLength(0) < 4 OrElse summary.GetLength(1) <> 2 OrElse
                Not Object.Equals(summary(1, 1), plot.XAxisTitle) OrElse Not Object.Equals(summary(2, 1), plot.YAxisTitle) OrElse
                Not Object.Equals(summary(3, 1), observed.XValues.Length) Then Throw Invalid("Deming plot contradicts the captured roles or pair count.")
            Dim expected = ChartReferenceSeries.Affine(x(0), x(1), CDbl(values(3, 1)), CDbl(values(2, 1)))
            If x(0) <> observed.XValues.Min() OrElse x(1) <> observed.XValues.Max() OrElse
                Not fitted.YValues.SequenceEqual(expected.YValues) Then Throw Invalid("Deming plot contradicts the stored fit.")
        Else
            Dim aliases = {"Bias", "Lower limit of agreement", "Upper limit of agreement"}
            Dim domain = plot.Series(1).XValues
            Dim range = ChartPreparation.AgreementSeries.AgreementSeriesPreparation.BaseSpan(plot.Series(0).XValues)
            If Not domain.SequenceEqual({range.Min, range.Max}) Then Throw Invalid("Bland–Altman lines contradict the plotted domain.")
            Dim acceptedNames As New HashSet(Of String)(aliases, StringComparer.Ordinal) From {
                "Observed pairs", "Subject means", "Proportional-bias trend", "Lower decision limit", "Upper decision limit"}
            For i = 0 To aliases.Length - 1
                Dim line = plot.Series(i + 1), estimate = CDbl(values(i + 2, 1))
                If line.Name <> aliases(i) OrElse Not line.XValues.SequenceEqual(domain) OrElse
                    line.YValues.Any(Function(y) y <> estimate) Then Throw Invalid("Bland–Altman lines contradict the stored estimates.")
                For column = 2 To 3
                    Dim label = names(i) & If(column = 2, " CI lower", " CI upper")
                    acceptedNames.Add(label)
                    Dim bounds = plot.Series.Where(Function(series) series.Name = label).ToArray()
                    Dim bound = values(i + 2, column)
                    If bound Is Nothing Then
                        If bounds.Length <> 0 Then Throw Invalid("Bland–Altman confidence bounds are unavailable.")
                    ElseIf bounds.Length <> 1 OrElse Not bounds(0).XValues.SequenceEqual(domain) OrElse
                        bounds(0).YValues.Any(Function(y) y <> CDbl(bound)) Then
                        Throw Invalid("Bland–Altman confidence lines contradict the stored bounds.")
                    End If
                Next
            Next
            If plot.Series.Any(Function(series) Not acceptedNames.Contains(series.Name) OrElse
                (series.Connect AndAlso Not series.XValues.SequenceEqual(domain))) Then Throw Invalid("Invalid Bland–Altman line identity or domain.")
            Dim trendLine = plot.Series.FirstOrDefault(Function(series) series.Name = "Proportional-bias trend")
            Dim anchor = tables.Select(Function(table) table.Model.Values).
                FirstOrDefault(Function(valuesByTable) Object.Equals(valuesByTable(0, 0), "Proportional-bias line"))
            If anchor Is Nothing Then
                If trendLine IsNot Nothing Then Throw Invalid("Bland–Altman trend requires stored coefficients.")
            Else
                If anchor.GetLength(0) <> 4 OrElse anchor.GetLength(1) <> 2 OrElse
                    Not ((Object.Equals(anchor(1, 0), "Mean horizontal coordinate") AndAlso Object.Equals(anchor(2, 0), "Mean difference")) OrElse
                         (Object.Equals(anchor(1, 0), "Anchor horizontal coordinate") AndAlso Object.Equals(anchor(2, 0), "Fitted difference at anchor"))) OrElse
                    Not Object.Equals(anchor(3, 0), "Slope") OrElse
                    Not Enumerable.Range(1, 3).All(Function(row) TypeOf anchor(row, 1) Is Double) Then
                    Throw Invalid("Invalid Bland–Altman trend coefficients.")
                End If
                Dim trend = domain.Select(Function(x) CDbl(anchor(2, 1)) + CDbl(anchor(3, 1)) * (x - CDbl(anchor(1, 1)))).ToArray()
                If trend.All(AddressOf AgreementPairPreparation.Finite) Then
                    If trendLine Is Nothing OrElse Not trendLine.YValues.SequenceEqual(trend) Then Throw Invalid("Bland–Altman trend contradicts the stored coefficients.")
                ElseIf trendLine IsNot Nothing Then
                    Throw Invalid("Bland–Altman trend geometry exceeds finite coordinates.")
                End If
            End If
            Dim margins = tables.Select(Function(table) table.Model.Values).
                FirstOrDefault(Function(table) Object.Equals(table(0, 0), "Allowable-bias assessment") OrElse
                    Object.Equals(table(0, 0), "Bland–Altman decision limits"))
            Dim marginNames = {"Lower acceptable limit", "Upper acceptable limit"}
            Dim lineNames = {"Lower decision limit", "Upper decision limit"}
            For i = 0 To marginNames.Length - 1
                Dim name = lineNames(i), caption = marginNames(i)
                Dim line = plot.Series.FirstOrDefault(Function(series) series.Name = name)
                If margins Is Nothing Then
                    If line IsNot Nothing Then Throw Invalid("Bland–Altman decision lines require stored decision limits.")
                Else
                    Dim marginRow = Enumerable.Range(1, margins.GetLength(0) - 1).
                        FirstOrDefault(Function(row) Object.Equals(margins(row, 0), caption))
                    If line Is Nothing OrElse marginRow = 0 OrElse margins.GetLength(1) < 2 OrElse
                        Not TypeOf margins(marginRow, 1) Is Double OrElse
                        line.YValues.Any(Function(y) y <> CDbl(margins(marginRow, 1))) Then
                        Throw Invalid("Bland–Altman decision lines contradict the stored limits.")
                    End If
                End If
            Next
        End If
    End Sub

    Private Shared Sub ValidateBlandTrendTables(tables As OutputTableArtifact(), plot As StatisticalPlotSpec)
        Dim summary = tables(0).Model.Values
        If summary.GetLength(1) < 2 Then Return
        Dim rows = Enumerable.Range(0, summary.GetLength(0))
        Dim repeated = rows.Any(Function(row) Object.Equals(summary(row, 0), "Model used") AndAlso
            Object.Equals(summary(row, 1), "Repeated Bland–Altman"))
        Dim mode = rows.Where(Function(row) Object.Equals(summary(row, 0), "Proportional-bias trend")).
            Select(Function(row) TryCast(summary(row, 1), String)).ToArray()
        Dim allTables = tables.Select(Function(table) table.Model.Values)
        Dim tests = allTables.Where(Function(table) Object.Equals(table(0, 0), "Proportional Bias Check")).ToArray()
        Dim descriptions = allTables.Where(Function(table) Object.Equals(table(0, 0), "Proportional bias (descriptive)")).ToArray()
        Dim anchors = allTables.Where(Function(table) Object.Equals(table(0, 0), "Proportional-bias line")).ToArray()
        If tests.Length > 1 OrElse descriptions.Length > 1 OrElse anchors.Length > 1 OrElse
            (repeated AndAlso tests.Length <> 0) Then Throw Invalid("Contradictory Bland–Altman trend inference.")
        For Each descriptive In descriptions
            If descriptive.GetLength(0) <> 3 OrElse descriptive.GetLength(1) <> 2 OrElse
                Not Object.Equals(descriptive(1, 0), "Slope") OrElse
                Not Object.Equals(descriptive(2, 0), "Inference") OrElse
                Not Object.Equals(descriptive(2, 1), "Unavailable for this repeated design.") OrElse
                (descriptive(1, 1) IsNot Nothing AndAlso Not TypeOf descriptive(1, 1) Is Double AndAlso
                 Not Object.Equals(descriptive(1, 1), "Unavailable")) Then Throw Invalid("Invalid descriptive Bland–Altman trend.")
        Next
        If mode.Length = 0 Then Return
        If mode.Length <> 1 Then Throw Invalid("Duplicate Bland–Altman trend option.")
        Select Case mode(0)
            Case "Off"
                If tests.Length + descriptions.Length + anchors.Length <> 0 OrElse
                    (plot IsNot Nothing AndAlso plot.Series.Any(Function(series) series.Name = "Proportional-bias trend")) Then
                    Throw Invalid("A disabled Bland–Altman trend cannot include output.")
                End If
            Case "Descriptive"
                If Not repeated OrElse descriptions.Length <> 1 Then Throw Invalid("The repeated trend must be descriptive.")
            Case "Inferential"
                If repeated OrElse tests.Length <> 1 OrElse descriptions.Length <> 0 Then Throw Invalid("Invalid independent-pair trend report.")
            Case Else
                Throw Invalid("Unknown Bland–Altman trend option.")
        End Select
    End Sub

    Private Shared Sub ValidateAgreementPointTable(values As Object(,), plot As StatisticalPlotSpec, deming As Boolean)
        Dim observations = plot.Series.Where(Function(series) series.Markers).ToArray()
        Dim columns = If(deming, 5, 4)
        Dim title = If(deming, "Fitted values and residuals", "Plotted observations")
        If values.GetLength(0) <> 2 + observations.Sum(Function(series) series.XValues.Length) OrElse
            values.GetLength(1) <> columns OrElse Not Object.Equals(values(0, 0), title) Then
            Throw Invalid("Missing agreement point-source table.")
        End If
        Dim row = 2
        For Each series In observations
            Dim labels = series.Labels, x = series.XValues, y = series.YValues
            Dim labelColumn = If(deming, 0, 1)
            Dim level = If(series.Name = "Subject means", "Subject mean", "Observed pair")
            For index = 0 To x.Length - 1
                If (Not deming AndAlso Not Object.Equals(values(row, 0), level)) OrElse
                    Not Object.Equals(values(row, labelColumn), labels(index)) OrElse
                    Not Object.Equals(values(row, labelColumn + 1), x(index)) OrElse
                    Not Object.Equals(values(row, labelColumn + 2), y(index)) Then
                    Throw Invalid("Agreement plot contradicts its stored point sources.")
                End If
                row += 1
            Next
        Next
    End Sub

    Private Shared Sub ValidateAgreementInterval(values As Object(,), row As Integer, status As Integer,
                                                 Optional allowUnbounded As Boolean = False)
        Dim point = values(row, 1), lower = values(row, 2), upper = values(row, 3), reason = TryCast(values(row, status), String)
        If point IsNot Nothing AndAlso Not TypeOf point Is Double Then Throw Invalid("Invalid agreement estimate type.")
        Dim unboundedAbove = reason = PassingBablokApplicationService.UpperUnboundedStatus
        Dim unboundedBelow = reason = PassingBablokApplicationService.LowerUnboundedStatus
        If unboundedAbove OrElse unboundedBelow Then
            If Not allowUnbounded OrElse Not TypeOf point Is Double OrElse
                Not ((unboundedAbove AndAlso TypeOf lower Is Double AndAlso upper Is Nothing) OrElse
                     (unboundedBelow AndAlso lower Is Nothing AndAlso TypeOf upper Is Double)) Then
                Throw Invalid("Invalid agreement confidence limits.")
            End If
            Return
        End If
        If lower Is Nothing AndAlso upper Is Nothing Then
            If String.IsNullOrWhiteSpace(reason) Then Throw Invalid("Missing reason for an unavailable agreement interval.")
        ElseIf Not TypeOf point Is Double OrElse Not TypeOf lower Is Double OrElse Not TypeOf upper Is Double OrElse CDbl(lower) > CDbl(upper) Then
            Throw Invalid("Invalid agreement confidence limits.")
        End If
    End Sub

    'These checks compare stored representation only. They neither fit a model nor
    'recompute an interval, decision, box statistic or axis scaling policy.
    Private Shared Function IsRetainedGraphicsPlot(id As String, referenceKey As String) As Boolean
        If id <> "plot-" & referenceKey Then Return False
        Select Case referenceKey
            Case "scatter-plot-matrix", "xyz-3d-scatterplot", "dumbbell-plot", "ladder-plot", "bullet-chart", "convex-hull-plot", "kite-chart", "jitter-plot"
                Return True
            Case Else
                Return False
        End Select
    End Function

    Private Shared Sub ValidateSupplementaryPlotData(id As String, kind As String, payload As String, geometry As String,
                                                      available As Boolean, diagnostic As String,
                                                      sources As IEnumerable(Of UnivariateObservationSource),
                                                      Optional referenceKey As String = Nothing)
        Dim boxGroups As BoxGroupPlotData() = Nothing
        Dim ksGroup As Integer = -1
        Dim ksCount As Integer = 0
        Select Case kind
            Case OutputPlotData.GraphicsKind
                If Not IsRetainedGraphicsPlot(id, referenceKey) OrElse geometry <> "" OrElse sources.Any() OrElse
                    payload.Length > OutputPlotData.GraphicsMaximumCharacters OrElse available <> (payload.Length > 0) OrElse
                    diagnostic <> If(available, "", "graphics.drawing-limit") Then Throw Invalid("Invalid retained graphics envelope.")
            Case OutputPlotData.PolarKind
                If id <> PolarWorksheetApplication.PlotId OrElse referenceKey <> PolarWorksheetApplication.PlotKey OrElse geometry <> "" OrElse sources.Any() OrElse
                    (available AndAlso diagnostic <> "") OrElse
                    (Not available AndAlso (payload <> "" OrElse diagnostic <> OutputPlotData.PolarCapacity)) Then
                    Throw Invalid("Invalid polar plot envelope.")
                End If
                If available Then PolarPlotTransport.Read(payload)
            Case OutputPlotData.SankeyKind
                If id <> "plot-sankey" OrElse referenceKey <> SankeyWorksheetApplication.PlotKey OrElse geometry <> "" OrElse sources.Any() OrElse
                    (available AndAlso diagnostic <> "") OrElse
                    (Not available AndAlso (payload <> "" OrElse diagnostic <> OutputPlotData.SankeyCapacity)) Then
                    Throw Invalid("Invalid Sankey plot envelope.")
                End If
                If available Then SankeyPlotTransport.Read(payload)
            Case OutputPlotData.PreparedXYKind, OutputPlotData.PreparedCategoricalKind
                Dim document = ReadChartDocument({payload})
                Dim isXY = kind = OutputPlotData.PreparedXYKind
                Dim label = If(isXY, "XY", "categorical")
                Dim graphicsScene = isXY AndAlso
                    ((id = "plot-dumbbell-plot" AndAlso referenceKey = "dumbbell-plot") OrElse
                     (id = "plot-jitter-plot" AndAlso referenceKey = "jitter-plot")) AndAlso
                    geometry.Length <= OutputPlotData.GraphicsMaximumCharacters
                If document.Id <> id OrElse document.Charts.Count <> 1 OrElse (geometry <> "" AndAlso Not graphicsScene) OrElse sources.Any() Then
                    Throw Invalid("Invalid prepared " & label & " plot envelope.")
                End If
                Dim chart = document.Charts(0)
                If chart.Id <> id OrElse chart.ArtifactId <> id OrElse chart.ReferenceKey <> referenceKey OrElse
                    chart.Kind <> If(isXY, ChartKind.XY, ChartKind.Categorical) OrElse
                    available <> (chart.Availability = ChartAvailability.Available) OrElse
                    diagnostic <> chart.Diagnostic Then Throw Invalid("Invalid prepared " & label & " chart identity or availability.")
            Case DistributionChartProjection.PlotKind
                Dim document = ReadChartDocument({payload})
                If document.Charts.Count <> 1 OrElse document.Id <> id OrElse Not available OrElse diagnostic <> "" OrElse
                    sources.Any() OrElse Not DistributionChartProjection.IsDistribution(referenceKey) Then Throw Invalid("Invalid distribution plot identity.")
                Dim chart = document.Charts(0)
                If chart.ArtifactId <> id OrElse chart.Id <> id OrElse chart.ReferenceKey <> referenceKey OrElse
                    chart.Availability <> ChartAvailability.Available Then Throw Invalid("Invalid distribution chart identity.")
                If referenceKey = "mann-whitney-comparative-histogram" OrElse referenceKey = "categorical-histogram" Then
                    Dim histogram = ReadCategoricalHistogram(geometry)
                    Dim rebuilt = DistributionChartProjection.GroupedHistogram(id, referenceKey, histogram,
                        chart.Series.Select(Function(s) s.Name).ToArray(), chart.XAxis.Title)
                    If WriteChartDocument(New ChartDocument(id, {rebuilt})).Single() <> payload Then
                        Throw Invalid("Prepared histogram disagrees with its stored bins.")
                    End If
                ElseIf referenceKey = "grouped-box" Then
                    Dim box = ReadBox(geometry)
                    If chart.XAxis.Scale <> ChartScale.GroupPositions OrElse
                        Not box.Labels.SequenceEqual(chart.XAxis.Categories.Select(Function(c) c.Text), StringComparer.Ordinal) Then
                        Throw Invalid("Prepared box groups disagree with the stored statistics.")
                    End If
                ElseIf geometry <> "" Then
                    Throw Invalid("Unexpected distribution auxiliary data.")
                End If
            Case "box"
                Dim box = ReadBox(payload)
                boxGroups = box.Groups
                Dim axis = box.Axis
                Dim finite As Func(Of Double, Boolean) = Function(v) Not Double.IsNaN(v) AndAlso Not Double.IsInfinity(v)
                Dim represented = {axis.Min, axis.Max, axis.Scale}.All(finite) AndAlso axis.Min < axis.Max AndAlso axis.Scale > 0 AndAlso
                    boxGroups.All(Function(g) {g.Aggregate.LQuartile, g.Aggregate.Median, g.Aggregate.UQuartile, g.Aggregate.Mean,
                        g.LowerWhiskerLength, g.UpperWhiskerLength}.All(finite))
                Dim expectedDiagnostic = If(represented, "", "Box plot geometry is not representable; complete stored statistics and observations remain available.")
                If geometry <> "" OrElse represented <> available OrElse diagnostic <> expectedDiagnostic Then Throw Invalid("Invalid box geometry state.")
            Case "comparison"
                ValidateComparisonCorrespondence(ReadMcp(payload), ReadPlot(geometry), available)
            Case "kaplan-meier"
                If id <> "plot-kaplan-meier" OrElse referenceKey <> "kaplan-meier" OrElse
                    Not available OrElse diagnostic <> "" OrElse sources.Any() Then
                    Throw Invalid("Inconsistent Kaplan-Meier plot identity or availability.")
                End If
                ReadKaplanMeierArtifact(payload, geometry)
            Case RegressionDiagnosticOutput.PlotKind
                Dim plot = ReadPlot(payload)
                If Not {"regression-observed-fitted", "regression-residual-fitted", "regression-weighted-residual-fitted", "regression-influence", "regression-probability"}.Contains(plot.Key) OrElse
                   plot.Logarithmic OrElse id <> "plot-" & plot.Key OrElse referenceKey <> plot.Key OrElse geometry <> "" OrElse
                   plot.Available <> available OrElse diagnostic <> plot.Diagnostic Then Throw Invalid("Invalid regression plot identity or availability.")
                Dim markers = plot.Series.Where(Function(series) series.Markers).ToArray()
                If markers.Any(Function(series) series.Connect OrElse series.Labels.Length <> series.XValues.Length) OrElse
                   sources.Count() <> markers.Sum(Function(series) series.XValues.Length) OrElse
                   sources.Count() > RegressionDiagnosticOutput.MaxPoints Then Throw Invalid("Invalid regression plot point map.")
                Dim references = plot.Series.Where(Function(series) Not series.Markers).ToArray()
                If references.Length <> If(available AndAlso (plot.Key = "regression-residual-fitted" OrElse plot.Key = "regression-weighted-residual-fitted"), 1, 0) Then
                    Throw Invalid("Invalid regression reference count.")
                End If
                If references.Length = 1 AndAlso (Not references(0).Connect OrElse Not references(0).Dashed OrElse
                   references(0).Name <> "Zero residual reference" OrElse references(0).Labels.Length <> 0 OrElse
                   Not references(0).XValues.SequenceEqual({plot.XMinimum, plot.XMaximum}) OrElse
                   Not references(0).YValues.SequenceEqual({0.0R, 0.0R}) OrElse Not ReferenceEquals(references(0), plot.Series.Last())) Then
                    Throw Invalid("Invalid zero-residual reference.")
                End If
            Case "theil-sen-scatter"
                Dim plot = ReadPlot(payload)
                If plot.Key <> TheilSenApplicationService.PlotKey OrElse id <> "plot-" & plot.Key OrElse referenceKey <> plot.Key OrElse
                    geometry <> "" OrElse Not available OrElse diagnostic <> "" OrElse Not plot.Available OrElse plot.Diagnostic <> "" OrElse sources.Any() Then
                    Throw Invalid("Inconsistent Theil-Sen plot identity or availability.")
                End If
            Case "agreement-scatter"
                Dim plot = ReadPlot(payload)
                If Not {"passing-bablok-fit", "deming-fit", "bland-altman-limits", LinApplicationService.PlotKey}.Contains(plot.Key) OrElse
                    id <> "plot-" & plot.Key OrElse referenceKey <> plot.Key OrElse
                    geometry <> "" OrElse plot.Available <> available OrElse plot.Diagnostic <> diagnostic OrElse sources.Any() Then
                    Throw Invalid("Inconsistent agreement plot identity or availability.")
                End If
                If available AndAlso plot.Key = "bland-altman-limits" Then
                    If plot.Logarithmic OrElse plot.Series.Count < 4 OrElse plot.Series.Count > 14 OrElse
                        plot.Series.Select(Function(series) series.Name).Distinct(StringComparer.Ordinal).Count() <> plot.Series.Count OrElse
                        Not plot.Series(0).Markers Then Throw Invalid("Invalid Bland–Altman axes or series.")
                    For Each series In plot.Series
                        If series.Markers Then
                            If series.Connect OrElse Not {"Observed pairs", "Subject means"}.Contains(series.Name) OrElse
                                series.Labels.Length <> series.XValues.Length OrElse series.Labels.Any(Function(label) String.IsNullOrWhiteSpace(label)) OrElse
                                series.Labels.Distinct(StringComparer.Ordinal).Count() <> series.Labels.Length Then
                                Throw Invalid("Invalid Bland–Altman point sources.")
                            End If
                        ElseIf Not series.Connect OrElse series.XValues.Length <> 2 OrElse series.Labels.Length <> 0 Then
                            Throw Invalid("Invalid Bland–Altman reference series.")
                        End If
                    Next
                ElseIf available AndAlso plot.Key = LinApplicationService.PlotKey Then
                    If plot.Logarithmic OrElse plot.Series.Count <> 2 OrElse plot.XMinimum <> plot.YMinimum OrElse
                        plot.XMaximum <> plot.YMaximum OrElse plot.XMajorUnit <> plot.YMajorUnit Then Throw Invalid("Invalid concordance shared axes.")
                    Dim observations = plot.Series(0), identity = plot.Series(1)
                    If observations.Name <> "Observed pairs" OrElse Not observations.Markers OrElse observations.Connect OrElse
                        observations.Labels.Length <> observations.XValues.Length OrElse observations.Labels.Any(Function(label) String.IsNullOrWhiteSpace(label)) OrElse
                        observations.Labels.Distinct(StringComparer.Ordinal).Count() <> observations.Labels.Length OrElse
                        identity.Name <> "Identity reference (y = x)" OrElse identity.Markers OrElse Not identity.Connect OrElse Not identity.Dashed OrElse
                        identity.Labels.Length <> 0 OrElse identity.XValues.Length <> 2 OrElse Not identity.XValues.SequenceEqual(identity.YValues) Then
                        Throw Invalid("Invalid concordance observation or identity series.")
                    End If
                ElseIf available Then
                    If plot.Logarithmic OrElse plot.Series.Count <> 3 Then Throw Invalid("Invalid agreement regression axes or series.")
                    Dim observations = plot.Series(0), fitted = plot.Series(1), identity = plot.Series(2)
                    If Not observations.Markers OrElse observations.Connect OrElse observations.Labels.Length <> observations.XValues.Length OrElse
                        observations.Labels.Distinct(StringComparer.Ordinal).Count() <> observations.Labels.Length OrElse
                        observations.Labels.Any(Function(label) String.IsNullOrWhiteSpace(label)) OrElse
                        fitted.Markers OrElse Not fitted.Connect OrElse fitted.XValues.Length <> 2 OrElse
                        identity.Markers OrElse Not identity.Connect OrElse Not identity.Dashed OrElse identity.XValues.Length <> 2 OrElse
                        Not fitted.XValues.SequenceEqual(identity.XValues) OrElse Not identity.XValues.SequenceEqual(identity.YValues) Then
                        Throw Invalid("Invalid agreement regression observation, fit or identity series.")
                    End If
                End If
            Case "categorical-scatter"
                Dim plot = ReadPlot(payload)
                Dim ratio = plot.Key = "odds-ratio" OrElse plot.Key = "risk-ratio"
                Dim ordinal = {"ordinal.tau-b", "ordinal.tau-c", "ordinal.gamma", "ordinal.somers"}.Contains(plot.Key)
                If Not (ratio OrElse ordinal) OrElse id <> "plot-" & plot.Key OrElse referenceKey <> plot.Key OrElse
                    geometry <> "" OrElse plot.Available <> available OrElse plot.Diagnostic <> diagnostic OrElse sources.Any() Then
                    Throw Invalid("Inconsistent categorical plot identity or availability.")
                End If
                If available Then
                    Dim reference = If(ratio, 1.0R, 0.0R)
                    If plot.Logarithmic <> ratio OrElse (ordinal AndAlso (plot.XMinimum > -1.0R OrElse plot.XMaximum < 1.0R)) OrElse
                        Not plot.Series.Any(Function(line) line.Dashed AndAlso line.Connect AndAlso
                            line.XValues.Length > 1 AndAlso line.XValues.All(Function(value) value = reference)) Then
                        Throw Invalid("Inconsistent categorical plot axis or null reference.")
                    End If
                End If
            Case "ks"
                Dim plot = ReadKolmogorovSmirnovPlot(payload)
                If geometry <> "" OrElse plot.Available <> available OrElse plot.Diagnostic <> diagnostic Then Throw Invalid("Inconsistent KS geometry state.")
                Const NormalityPrefix As String = "plot-ks-group-"
                If id.StartsWith(NormalityPrefix, StringComparison.Ordinal) Then
                    Dim ordinalText = id.Substring(NormalityPrefix.Length)
                    Dim ordinal As Integer
                    If Not Integer.TryParse(ordinalText, NumberStyles.None, CultureInfo.InvariantCulture, ordinal) OrElse ordinal < 1 OrElse
                        ordinalText <> ordinal.ToString(CultureInfo.InvariantCulture) OrElse id <> "plot-ks-" & plot.GroupId Then
                        Throw Invalid("Inconsistent KS plot group identity.")
                    End If
                    ksGroup = ordinal - 1
                End If
                'The nested codec checks N against the original sample, including when geometry is unavailable.
                If plot.Statistic IsNot Nothing Then ksCount = plot.Statistic.N
            Case "cochran"
                Dim plot = ReadCochranPlot(payload)
                If geometry <> "" OrElse plot.Available <> available OrElse plot.Diagnostic <> diagnostic Then Throw Invalid("Inconsistent Cochran geometry state.")
            Case "friedman"
                Dim plot = ReadFriedmanPlot(payload)
                If (id <> "plot-friedman-mean-rank" AndAlso id <> "plot-friedman-critical-difference") OrElse
                    geometry <> "" OrElse Not available OrElse Not plot.NativeAvailable OrElse
                    plot.NativeDiagnostic <> diagnostic OrElse sources.Any() Then Throw Invalid("Inconsistent Friedman geometry state.")
            Case "symmetry"
                Dim plot = ReadSymmetryPlot(payload)
                If id <> "plot-symmetry-" & plot.GroupId OrElse geometry <> "" OrElse plot.Available <> available OrElse
                    plot.Diagnostic <> diagnostic OrElse sources Is Nothing OrElse sources.Any() Then
                    Throw Invalid("Inconsistent symmetry geometry, source map or group identity.")
                End If
            Case "paired-differences"
                Dim plot = ReadPairedDifferences(payload)
                If id <> PairedPlotId OrElse geometry <> "" OrElse plot.Available <> available OrElse
                    plot.Diagnostic <> diagnostic OrElse sources Is Nothing OrElse sources.Any() Then
                    Throw Invalid("Inconsistent paired geometry or artifact identity.")
                End If
            Case "grubbs"
                Dim spec = ReadGrubbs(payload)
                Const prefix As String = "plot-grubbs-group-"
                Dim ordinal As Integer
                If Not id.StartsWith(prefix, StringComparison.Ordinal) OrElse
                    Not Integer.TryParse(id.Substring(prefix.Length), NumberStyles.None, CultureInfo.InvariantCulture, ordinal) OrElse
                    ordinal < 1 OrElse id <> prefix & ordinal.ToString(CultureInfo.InvariantCulture) OrElse
                    spec.Plot.Key <> "grubbs:group-" & ordinal.ToString(CultureInfo.InvariantCulture) OrElse
                    geometry <> "" OrElse spec.Available <> available OrElse spec.Diagnostic <> diagnostic OrElse
                    sources Is Nothing OrElse sources.Any() OrElse spec.Result Is Nothing Then
                    Throw Invalid("Inconsistent Grubbs geometry or group identity.")
                End If
                Dim seenSources As New HashSet(Of Integer)
                For Each source In spec.Sources
                    If source Is Nothing OrElse source.GroupIndex <> ordinal - 1 OrElse
                        source.ObservationIndex < 0 OrElse source.ObservationIndex >= spec.Result.N OrElse
                        source.SelectedRow < 0 OrElse source.SelectedColumn < 0 OrElse source.WorksheetRow < 0 OrElse
                        source.WorksheetColumn < 0 OrElse Not seenSources.Add(source.ObservationIndex) Then
                        Throw Invalid("Invalid Grubbs document source identity.")
                    End If
                Next
            Case Else
                Throw Invalid("Unknown supplementary plot data kind.")
        End Select
        If sources Is Nothing Then Throw Invalid("Missing plot source mapping.")
        Dim seen As New HashSet(Of Tuple(Of Integer, Integer))
        For Each source In sources
            If source Is Nothing OrElse source.GroupIndex < 0 OrElse source.ObservationIndex < 0 OrElse source.SelectedRow < 0 OrElse
                source.SelectedColumn < 0 OrElse source.WorksheetRow < 0 OrElse source.WorksheetColumn < 0 OrElse
                Not seen.Add(Tuple.Create(source.GroupIndex, source.ObservationIndex)) Then Throw Invalid("Invalid plot source mapping.")
            'Absent/partial mappings are honest provenance. Every supplied mapping,
            'including an unavailable box's mapping, must belong to its stored data.
            If boxGroups IsNot Nothing AndAlso (source.GroupIndex >= boxGroups.Length OrElse
                source.ObservationIndex >= boxGroups(source.GroupIndex).Aggregate.N) Then Throw Invalid("Plot source outside admitted box groups.")
            If kind = "ks" AndAlso (source.GroupIndex <> ksGroup OrElse source.ObservationIndex >= ksCount) Then
                Throw Invalid("Plot source outside the stored KS group or admitted sample.")
            End If
        Next
    End Sub

    Private Shared Sub ValidateComparisonCorrespondence(data As Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData,
                                                          plot As StatisticalPlotSpec, available As Boolean)
        If plot.Available <> available OrElse Not String.Equals(plot.Key, If(data.ProcedureName, ""), StringComparison.Ordinal) Then
            Throw Invalid("Inconsistent comparison geometry identity or state.")
        End If
        'Unavailable geometry is a separate declared state. Its diagnostic can be
        'different from a meaningful native-only diagnostic on the outer artifact.
        If Not available Then Return
        Dim count = data.Estimates.Length
        If plot.Series.Count < 2 OrElse plot.Logarithmic OrElse
            Not String.Equals(plot.XAxisTitle, ComparisonChartPolicy.AxisTitle(data), StringComparison.Ordinal) OrElse
            plot.YAxisTitle <> "Ordered comparisons" Then Throw Invalid("Inconsistent comparison geometry layout or axes.")
        Dim reference = plot.Series(0)
        ValidateComparisonSeries(reference, "Null/reference = 0", {0.0, 0.0}, {0.5, count + 0.5}, False, True, True, Array.Empty(Of String)())
        Dim nextSeries = 1
        For i = 0 To count - 1
            Dim label = If(data.Labels(i), ""), y = CDbl(count - i)
            Dim lower = data.LowerLimits(i), upper = data.UpperLimits(i)
            Dim endpoints = {lower, upper}.Where(Function(value) Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)).ToArray()
            If endpoints.Length > 0 Then
                If nextSeries >= plot.Series.Count OrElse (endpoints.Length = 2 AndAlso lower > upper) Then
                    Throw Invalid("Inconsistent comparison interval geometry.")
                End If
                ValidateComparisonSeries(plot.Series(nextSeries), "Stored interval: " & label,
                    endpoints, Enumerable.Repeat(y, endpoints.Length).ToArray(), False, True, False, Array.Empty(Of String)())
                nextSeries += 1
            End If
            Dim estimate = data.Estimates(i)
            If Not Double.IsNaN(estimate) AndAlso Not Double.IsInfinity(estimate) Then
                If nextSeries >= plot.Series.Count Then Throw Invalid("Missing comparison estimate geometry.")
                ValidateComparisonSeries(plot.Series(nextSeries), StoredComparisonRole(data.ProcedureName, label),
                    {estimate}, {y}, True, False, False, {label})
                nextSeries += 1
            End If
        Next
        If nextSeries <> plot.Series.Count Then Throw Invalid("Unexpected comparison geometry.")
    End Sub

    Private Shared Sub ValidateComparisonSeries(series As StatisticalPlotSeries, name As String, x As Double(), y As Double(),
                                                 markers As Boolean, connect As Boolean, dashed As Boolean, labels As String())
        If Not String.Equals(series.Name, name, StringComparison.Ordinal) OrElse series.Markers <> markers OrElse series.Connect <> connect OrElse
            series.Dashed <> dashed OrElse series.Emphasis OrElse Not series.Labels.SequenceEqual(labels, StringComparer.Ordinal) OrElse
            Not series.XValues.Select(Function(v) BitConverter.DoubleToInt64Bits(v)).SequenceEqual(x.Select(Function(v) BitConverter.DoubleToInt64Bits(v))) OrElse
            Not series.YValues.Select(Function(v) BitConverter.DoubleToInt64Bits(v)).SequenceEqual(y.Select(Function(v) BitConverter.DoubleToInt64Bits(v))) Then
            Throw Invalid("Comparison geometry contradicts stored comparison data or roles.")
        End If
    End Sub

    Private Shared Function StoredComparisonRole(procedure As String, label As String) As String
        If Not String.Equals(procedure, "Dunnett", StringComparison.OrdinalIgnoreCase) Then Return "estimate"
        'Dunnett labels already carry the owning result's original strict status.
        'Bind that stored categorical metadata; do not infer a decision from bounds.
        If label.EndsWith("; Numerically unresolved at decision boundary; stored strict decision: Reject difference = 0", StringComparison.Ordinal) OrElse
            label.EndsWith("; Numerically unresolved at decision boundary; stored strict decision: Do not reject difference = 0", StringComparison.Ordinal) Then Return "diamond: numerically unresolved"
        If label.EndsWith("; Reject difference = 0", StringComparison.Ordinal) Then Return "square: reject"
        If label.EndsWith("; Do not reject difference = 0; not equivalence", StringComparison.Ordinal) Then Return "circle: do not reject"
        Throw Invalid("Missing stored Dunnett decision role.")
    End Function

    Private Shared Function CapturePlotSources(sources As IEnumerable(Of UnivariateObservationSource), budget As Budget) As WirePlotSource()
        Dim output As New List(Of WirePlotSource)
        For Each source In sources
            budget.AddMetadata(1)
            output.Add(New WirePlotSource With {.Group = source.GroupIndex, .Observation = source.ObservationIndex,
                .SelectedRow = source.SelectedRow, .SelectedColumn = source.SelectedColumn, .WorksheetRow = source.WorksheetRow, .WorksheetColumn = source.WorksheetColumn,
                .WorkbookId = EncodeText(source.WorkbookId, budget), .WorksheetId = EncodeText(source.WorksheetId, budget),
                .WorksheetName = EncodeText(source.WorksheetName, budget), .Address = EncodeText(source.Address, budget)})
        Next
        Return output.ToArray()
    End Function

    Private Shared Function RestorePlotSources(sources As WirePlotSource(), budget As Budget) As IEnumerable(Of UnivariateObservationSource)
        If sources Is Nothing Then Throw Invalid("Missing plot source mapping.")
        budget.AddMetadata(sources.Length)
        Dim output As New List(Of UnivariateObservationSource), seen As New HashSet(Of Tuple(Of Integer, Integer))
        For Each source In sources
            If source Is Nothing OrElse source.Group < 0 OrElse source.Observation < 0 OrElse source.SelectedRow < 0 OrElse source.SelectedColumn < 0 OrElse
                source.WorksheetRow < 0 OrElse source.WorksheetColumn < 0 OrElse Not seen.Add(Tuple.Create(source.Group, source.Observation)) Then Throw Invalid("Invalid plot source mapping.")
            output.Add(New UnivariateObservationSource(source.Group, source.Observation, source.SelectedRow, source.SelectedColumn, source.WorksheetRow, source.WorksheetColumn,
                DecodeText(source.WorkbookId, budget), DecodeText(source.WorksheetId, budget), DecodeText(source.WorksheetName, budget), DecodeText(source.Address, budget)))
        Next
        Return output
    End Function

    Public Shared Function WritePlot(plot As StatisticalPlotSpec) As String
        If plot Is Nothing Then Throw New ArgumentNullException(NameOf(plot))
        Dim budget As New Budget()
        If plot.Series.Count > MaximumArtifacts Then Throw Invalid("Too many plot series.")
        Dim series As New List(Of WireSeries)()
        For Each item In plot.Series
            Dim x = item.XValues, y = item.YValues, labels = item.Labels
            budget.AddValues(x.Length) : budget.AddMetadata(labels.Length)
            Dim labelData(labels.Length - 1) As String
            For i = 0 To labels.Length - 1 : labelData(i) = EncodeText(labels(i), budget) : Next
            series.Add(New WireSeries With {.Name = EncodeText(item.Name, budget), .X = EncodeDoubles(x), .Y = EncodeDoubles(y),
                .Labels = labelData, .Markers = item.Markers, .Connect = item.Connect, .Color = item.Color, .Dashed = item.Dashed, .Emphasis = item.Emphasis})
        Next
        Dim data As New WirePlot With {.Key = EncodeText(plot.Key, budget), .Title = EncodeText(plot.Title, budget),
            .XTitle = EncodeText(plot.XAxisTitle, budget), .YTitle = EncodeText(plot.YAxisTitle, budget),
            .XMinimum = DoubleBits(plot.XMinimum), .XMaximum = DoubleBits(plot.XMaximum), .XMajor = DoubleBits(plot.XMajorUnit),
            .YMinimum = DoubleBits(plot.YMinimum), .YMaximum = DoubleBits(plot.YMaximum), .YMajor = DoubleBits(plot.YMajorUnit),
            .Logarithmic = plot.Logarithmic, .Available = plot.Available, .Diagnostic = EncodeText(plot.Diagnostic, budget), .Series = series.ToArray()}
        Return Serialize(New WirePlotEnvelope With {.Schema = PlotSchema, .Version = 1, .TextEncoding = TextEncoding, .Plot = data})
    End Function

    Public Shared Function ReadPlot(json As String) As StatisticalPlotSpec
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
        Dim wire = Deserialize(Of WirePlotEnvelope)(json)
        ValidateEnvelope(wire.Schema, wire.Version, wire.TextEncoding, PlotSchema)
        Dim data = wire.Plot
        If data Is Nothing OrElse data.Series Is Nothing OrElse data.Series.Length > MaximumArtifacts Then Throw Invalid("Invalid plot or series array.")
        Dim budget As New Budget(), series As New List(Of StatisticalPlotSeries)()
        For Each item In data.Series
            If item Is Nothing OrElse item.X Is Nothing OrElse item.Y Is Nothing OrElse item.Labels Is Nothing Then Throw Invalid("Null plot series data.")
            If item.X.Length = 0 OrElse item.X.Length <> item.Y.Length OrElse
                (item.Labels.Length <> 0 AndAlso item.Labels.Length <> item.X.Length) Then Throw Invalid("Invalid series shape.")
            budget.AddValues(item.X.Length) : budget.AddMetadata(item.Labels.Length)
            Dim labels(item.Labels.Length - 1) As String
            For i = 0 To labels.Length - 1 : labels(i) = DecodeText(item.Labels(i), budget) : Next
            series.Add(New StatisticalPlotSeries(DecodeText(item.Name, budget), DecodeDoubles(item.X), DecodeDoubles(item.Y),
                item.Markers, item.Connect, labels, item.Color, item.Dashed, item.Emphasis))
        Next
        'Use the full constructor: even unavailable specs retain all six original axis bit patterns
        'and the original log flag, rather than being replaced by the convenience unavailable factory.
        Return New StatisticalPlotSpec(DecodeText(data.Key, budget), DecodeText(data.Title, budget), DecodeText(data.XTitle, budget),
            DecodeText(data.YTitle, budget), ReadDouble(data.XMinimum), ReadDouble(data.XMaximum), ReadDouble(data.XMajor),
            ReadDouble(data.YMinimum), ReadDouble(data.YMaximum), ReadDouble(data.YMajor), data.Logarithmic, series,
            DecodeText(data.Diagnostic, budget), data.Available)
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable scatter specification.", ex)
        End Try
    End Function

    Private Shared Function CaptureTable(table As OutputTableArtifact, budget As Budget) As WireTable
        Dim model = table.Model
        ValidateDimensions(model.RowCount, model.ColumnCount)
        budget.AddValues(CLng(model.RowCount) * model.ColumnCount)
        budget.AddMetadata(model.PvalueColumns.Count) : budget.AddMetadata(model.PvalueCells.Count)
        Dim values As New List(Of WireCell)(), addresses As New List(Of WireAddress)()
        For row = 0 To model.RowCount - 1
            For column = 0 To model.ColumnCount - 1
                values.Add(CaptureCell(model.Values(row, column), budget))
            Next
        Next
        For Each address In model.PvalueCells
            addresses.Add(New WireAddress With {.Row = address.BodyRow, .Column = address.BodyColumn})
        Next
        Return New WireTable With {.Rows = model.RowCount, .Columns = model.ColumnCount, .Values = values.ToArray(),
            .TitleRows = model.TitleRows, .HeaderTopRows = model.HeaderTopRows, .HeaderLeftColumns = model.HeaderLeftColumns,
            .FooterRows = model.FooterRows, .IsResultTable = model.IsResultTable,
            .PvalueColumns = model.PvalueColumns.ToArray(), .PvalueCells = addresses.ToArray()}
    End Function

    Private Shared Function RestoreTable(table As WireTable, budget As Budget) As ResultTableOutputModel
        ValidateDimensions(table.Rows, table.Columns)
        Dim count = CLng(table.Rows) * table.Columns
        If table.Values Is Nothing OrElse table.Values.LongLength <> count OrElse table.PvalueColumns Is Nothing OrElse table.PvalueCells Is Nothing Then Throw Invalid("Invalid table shape or metadata.")
        budget.AddValues(count) : budget.AddMetadata(table.PvalueColumns.Length) : budget.AddMetadata(table.PvalueCells.Length)
        Dim values(table.Rows - 1, table.Columns - 1) As Object, addresses As New List(Of ResultTableCellAddress)()
        Dim index As Integer = 0
        For row = 0 To table.Rows - 1
            For column = 0 To table.Columns - 1
                values(row, column) = RestoreCell(table.Values(index), budget) : index += 1
            Next
        Next
        For Each address In table.PvalueCells
            If address Is Nothing Then Throw Invalid("Null p-value address.")
            'Annotations are transport metadata: preserve order, duplicates and out-of-range values.
            addresses.Add(New ResultTableCellAddress(address.Row, address.Column))
        Next
        Return New ResultTableOutputModel(values, table.HeaderTopRows, table.HeaderLeftColumns, table.FooterRows,
            table.PvalueColumns, table.TitleRows, table.IsResultTable, addresses)
    End Function

    Private Shared Sub ValidateDimensions(rows As Integer, columns As Integer)
        If rows < 0 OrElse columns < 0 OrElse rows > MaximumValues OrElse columns > MaximumValues OrElse CLng(rows) * columns > MaximumValues Then Throw Invalid("Table dimension budget exceeded.")
    End Sub

    Private Shared Function CaptureCell(value As Object, budget As Budget) As WireCell
        If value Is Nothing Then Return New WireCell With {.Kind = "null", .Data = Nothing}
        Dim kind = value.GetType()
        If kind.IsEnum Then Throw Invalid("Enum cells are not supported.")
        Dim result As New WireCell()
        Select Case Type.GetTypeCode(kind)
            Case TypeCode.String : result.Kind = "string" : result.Data = EncodeText(DirectCast(value, String), budget)
            Case TypeCode.Boolean : result.Kind = "boolean" : result.Data = If(DirectCast(value, Boolean), "true", "false")
            Case TypeCode.SByte : result.Kind = "sbyte" : result.Data = DirectCast(value, SByte).ToString(Invariant)
            Case TypeCode.Byte : result.Kind = "byte" : result.Data = DirectCast(value, Byte).ToString(Invariant)
            Case TypeCode.Int16 : result.Kind = "int16" : result.Data = DirectCast(value, Short).ToString(Invariant)
            Case TypeCode.UInt16 : result.Kind = "uint16" : result.Data = DirectCast(value, UShort).ToString(Invariant)
            Case TypeCode.Int32 : result.Kind = "int32" : result.Data = DirectCast(value, Integer).ToString(Invariant)
            Case TypeCode.UInt32 : result.Kind = "uint32" : result.Data = DirectCast(value, UInteger).ToString(Invariant)
            Case TypeCode.Int64 : result.Kind = "int64" : result.Data = DirectCast(value, Long).ToString(Invariant)
            Case TypeCode.UInt64 : result.Kind = "uint64" : result.Data = DirectCast(value, ULong).ToString(Invariant)
            Case TypeCode.Double : result.Kind = "double" : result.Data = DoubleBits(DirectCast(value, Double))
            Case TypeCode.Single : result.Kind = "single" : result.Data = BitConverter.ToInt32(BitConverter.GetBytes(DirectCast(value, Single)), 0).ToString("X8", Invariant)
            Case TypeCode.Decimal
                result.Kind = "decimal"
                Dim text As New StringBuilder(32)
                For Each word In Decimal.GetBits(DirectCast(value, Decimal)) : text.Append(word.ToString("X8", Invariant)) : Next
                result.Data = text.ToString()
            Case Else : Throw Invalid("Unsupported scalar cell type.")
        End Select
        Return result
    End Function

    Private Shared Function RestoreCell(cell As WireCell, budget As Budget) As Object
        If cell Is Nothing Then Throw Invalid("Null scalar envelope.")
        If cell.Kind = "null" Then
            If cell.Data IsNot Nothing Then Throw Invalid("A null scalar cannot contain data.")
            Return Nothing
        End If
        If cell.Data Is Nothing Then Throw Invalid("Missing scalar data.")
        Try
            Dim value As Object
            Select Case cell.Kind
                Case "string" : Return DecodeText(cell.Data, budget)
                Case "boolean"
                    If cell.Data <> "true" AndAlso cell.Data <> "false" Then Throw Invalid("Invalid Boolean token.")
                    Return cell.Data = "true"
                Case "double" : Return ReadDouble(cell.Data)
                Case "single"
                    ValidateHex(cell.Data, 8)
                    Return BitConverter.ToSingle(BitConverter.GetBytes(Integer.Parse(cell.Data, NumberStyles.AllowHexSpecifier, Invariant)), 0)
                Case "decimal"
                    ValidateHex(cell.Data, 32)
                    Dim words(3) As Integer
                    For i = 0 To 3 : words(i) = Integer.Parse(cell.Data.Substring(8 * i, 8), NumberStyles.AllowHexSpecifier, Invariant) : Next
                    Return New Decimal(words)
                Case "sbyte" : value = SByte.Parse(cell.Data, NumberStyles.AllowLeadingSign, Invariant)
                Case "byte" : value = Byte.Parse(cell.Data, NumberStyles.None, Invariant)
                Case "int16" : value = Short.Parse(cell.Data, NumberStyles.AllowLeadingSign, Invariant)
                Case "uint16" : value = UShort.Parse(cell.Data, NumberStyles.None, Invariant)
                Case "int32" : value = Integer.Parse(cell.Data, NumberStyles.AllowLeadingSign, Invariant)
                Case "uint32" : value = UInteger.Parse(cell.Data, NumberStyles.None, Invariant)
                Case "int64" : value = Long.Parse(cell.Data, NumberStyles.AllowLeadingSign, Invariant)
                Case "uint64" : value = ULong.Parse(cell.Data, NumberStyles.None, Invariant)
                Case Else : Throw Invalid("Unknown scalar kind.")
            End Select
            If Convert.ToString(value, Invariant) <> cell.Data Then Throw Invalid("Noncanonical integer token.")
            Return value
        Catch ex As Exception When TypeOf ex Is FormatException OrElse TypeOf ex Is OverflowException
            Throw New ArgumentException("Invalid portable scalar value.", NameOf(cell), ex)
        End Try
    End Function

    Private Shared Function DoubleBits(value As Double) As String
        Return BitConverter.DoubleToInt64Bits(value).ToString("X16", Invariant)
    End Function

    Private Shared Function ReadDouble(value As String) As Double
        ValidateHex(value, 16)
        Return BitConverter.Int64BitsToDouble(Long.Parse(value, NumberStyles.AllowHexSpecifier, Invariant))
    End Function

    Private Shared Sub ValidateHex(value As String, length As Integer)
        If value Is Nothing OrElse value.Length <> length Then Throw Invalid("Invalid bit-string length.")
        For Each ch In value
            If Not ((ch >= "0"c AndAlso ch <= "9"c) OrElse (ch >= "A"c AndAlso ch <= "F"c)) Then Throw Invalid("Invalid uppercase bit string.")
        Next
    End Sub

    Private Shared Function EncodeDoubles(values As Double()) As String()
        Dim result(values.Length - 1) As String
        For i = 0 To values.Length - 1 : result(i) = DoubleBits(values(i)) : Next
        Return result
    End Function

    Private Shared Function DecodeDoubles(values As String()) As Double()
        Dim result(values.Length - 1) As Double
        For i = 0 To values.Length - 1 : result(i) = ReadDouble(values(i)) : Next
        Return result
    End Function

    Private Shared Function EncodeText(value As String, budget As Budget) As String
        If value Is Nothing Then Throw Invalid("Null semantic text.")
        budget.AddText(value.Length)
        Dim bytes(value.Length * 2 - 1) As Byte
        For i = 0 To value.Length - 1
            Dim unit = Convert.ToUInt16(value(i))
            bytes(2 * i) = CByte(unit And 255US) : bytes(2 * i + 1) = CByte(unit >> 8)
        Next
        Return Convert.ToBase64String(bytes)
    End Function

    Private Shared Function DecodeText(value As String, budget As Budget) As String
        If value Is Nothing OrElse value.Length > MaximumCharacters Then Throw Invalid("Null or oversized semantic text.")
        Dim bytes As Byte()
        Try
            bytes = Convert.FromBase64String(value)
        Catch ex As FormatException
            Throw New ArgumentException("Invalid UTF-16 text encoding.", NameOf(value), ex)
        End Try
        If bytes.Length Mod 2 <> 0 OrElse Convert.ToBase64String(bytes) <> value Then Throw Invalid("Noncanonical UTF-16 text encoding.")
        budget.AddText(bytes.Length \ 2)
        Dim chars(bytes.Length \ 2 - 1) As Char
        For i = 0 To chars.Length - 1
            chars(i) = Convert.ToChar(CUShort(CInt(bytes(2 * i)) Or (CInt(bytes(2 * i + 1)) << 8)))
        Next
        Return New String(chars)
    End Function

    Private Shared Sub ValidateEnvelope(schema As String, version As Integer, encoding As String, expected As String)
        If schema <> expected OrElse version <> 1 OrElse encoding <> TextEncoding Then Throw Invalid("Unsupported schema, version or text encoding.")
    End Sub

    Private Shared Function NewSerializer(kind As Type) As DataContractJsonSerializer
        Return New DataContractJsonSerializer(kind, New DataContractJsonSerializerSettings With {
            .EmitTypeInformation = EmitTypeInformation.Never, .MaxItemsInObjectGraph = MaximumGraphItems, .IgnoreExtensionDataObject = True})
    End Function

    Private Shared Function Quotas() As XmlDictionaryReaderQuotas
        Return New XmlDictionaryReaderQuotas With {.MaxDepth = MaximumDepth, .MaxStringContentLength = MaximumCharacters,
            .MaxArrayLength = MaximumValues * 4, .MaxBytesPerRead = 4096, .MaxNameTableCharCount = 16384}
    End Function

    Private Shared Function Serialize(Of T)(value As T) As String
        Using stream As New MemoryStream()
            NewSerializer(GetType(T)).WriteObject(stream, value)
            If stream.Length > MaximumCharacters Then Throw Invalid("Serialized character/byte budget exceeded.")
            Return Utf8.GetString(stream.ToArray())
        End Using
    End Function

    Private Shared Function Deserialize(Of T As Class)(json As String, Optional rootKind As String = Nothing,
                                                     Optional extraShape As Func(Of String, String, String) = Nothing,
                                                     Optional arrayLimit As Func(Of String, Integer) = Nothing,
                                                     Optional cancellation As CancellationToken = Nothing) As T
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        If json.Length = 0 OrElse json.Length > MaximumCharacters Then Throw Invalid("JSON character budget exceeded.")
        Try
            ValidateFrame(json)
            If Utf8.GetByteCount(json) > MaximumCharacters Then Throw Invalid("JSON UTF-8 byte budget exceeded.")
            Dim bytes = Utf8.GetBytes(json)
            ValidateJson(bytes, If(rootKind, If(GetType(T) Is GetType(WireDocument), "document", "plot-envelope")), extraShape,
                         arrayLimit, cancellation)
            Using reader = JsonReaderWriterFactory.CreateJsonReader(bytes, Quotas())
                Dim result = TryCast(NewSerializer(GetType(T)).ReadObject(reader), T)
                If result Is Nothing Then Throw Invalid("Null root envelope.")
                Return result
            End Using
        Catch ex As Exception When TypeOf ex Is SerializationException OrElse TypeOf ex Is XmlException OrElse
            TypeOf ex Is EncoderFallbackException OrElse TypeOf ex Is DecoderFallbackException OrElse TypeOf ex Is FormatException
            Throw New ArgumentException("Invalid portable JSON payload.", NameOf(json), ex)
        End Try
    End Function

    Private Shared Sub ValidateFrame(json As String)
        'The platform JSON reader may stop after its first root without inspecting trailing
        'bytes. Check only framing here; token grammar remains owned by the platform reader.
        Dim position As Integer = 0
        While position < json.Length AndAlso JsonWhitespace(json(position)) : position += 1 : End While
        If position = json.Length OrElse json(position) <> "{"c Then Throw Invalid("A single object envelope is required.")
        Dim depth As Integer = 0, quoted As Boolean = False, escaped As Boolean = False
        Dim quote = Convert.ToChar(34), slash = Convert.ToChar(92)
        While position < json.Length
            Dim ch = json(position)
            If quoted Then
                If escaped Then
                    escaped = False
                ElseIf ch = slash Then
                    escaped = True
                ElseIf ch = quote Then
                    quoted = False
                End If
            ElseIf ch = quote Then
                quoted = True
            ElseIf ch = "{"c OrElse ch = "["c Then
                depth += 1
                If depth > MaximumDepth Then Throw Invalid("JSON depth budget exceeded.")
            ElseIf ch = "}"c OrElse ch = "]"c Then
                depth -= 1
                If depth = 0 Then
                    position += 1
                    While position < json.Length AndAlso JsonWhitespace(json(position)) : position += 1 : End While
                    If position <> json.Length Then Throw Invalid("Trailing JSON content is not supported.")
                    Return
                End If
            End If
            position += 1
        End While
        Throw Invalid("Incomplete JSON envelope.")
    End Sub

    Private Shared Function JsonWhitespace(ch As Char) As Boolean
        Return ch = " "c OrElse ch = Convert.ToChar(9) OrElse ch = Convert.ToChar(10) OrElse ch = Convert.ToChar(13)
    End Function

    Private Shared Sub ValidateJson(bytes As Byte(), rootKind As String, extraShape As Func(Of String, String, String),
                                    arrayLimit As Func(Of String, Integer), cancellation As CancellationToken)
        'Use the platform JSON grammar, with bounded streaming validation. The XML projection
        'exposes decoded property names, including escaped duplicates and special __type hints.
        Dim objects As New Dictionary(Of Integer, HashSet(Of String))(), contexts As New Dictionary(Of Integer, String)()
        Dim numbers As New Dictionary(Of Integer, System.Text.StringBuilder)()
        Dim structuralIntegers As New HashSet(Of Integer)()
        Dim arrayCounts As Dictionary(Of Integer, Integer) = If(arrayLimit Is Nothing, Nothing, New Dictionary(Of Integer, Integer)())
        Dim nodes As Integer = 0, roots As Integer = 0
        Using reader = JsonReaderWriterFactory.CreateJsonReader(bytes, Quotas())
            While reader.Read()
                If reader.NodeType = XmlNodeType.Element Then
                    nodes += 1
                    cancellation.ThrowIfCancellationRequested()
                    If nodes > MaximumGraphItems Then Throw Invalid("JSON node budget exceeded.")
                    Dim expected As String = Nothing
                    If reader.Depth = 0 Then
                        roots += 1
                        If roots <> 1 OrElse reader.GetAttribute("type") <> "object" Then Throw Invalid("A single object envelope is required.")
                        expected = "object:" & rootKind
                    End If
                    If reader.GetAttribute("__type") IsNot Nothing Then Throw Invalid("CLR type hints are not supported.")
                    Dim parent As HashSet(Of String) = Nothing
                    If objects.TryGetValue(reader.Depth - 1, parent) Then
                        Dim name = If(reader.GetAttribute("item"), reader.LocalName)
                        If name = "__type" OrElse Not parent.Add(name) Then Throw Invalid("Duplicate member or CLR type hint.")
                    End If
                    Dim parentContext As String = Nothing
                    If contexts.TryGetValue(reader.Depth - 1, parentContext) Then
                        If parentContext.StartsWith("array:", StringComparison.Ordinal) Then
                            If arrayCounts IsNot Nothing Then
                                Dim elementCount = arrayCounts(reader.Depth - 1) + 1
                                If elementCount > arrayLimit(parentContext) Then
                                    Throw New ChartContractException("chart.resource-limit", parentContext)
                                End If
                                arrayCounts(reader.Depth - 1) = elementCount
                            End If
                            Dim elementKind = parentContext.Substring(6)
                            If elementKind.StartsWith("nullable-object:", StringComparison.Ordinal) Then
                                expected = "object:" & elementKind.Substring("nullable-object:".Length) & "?"
                            Else
                                expected = If(elementKind = "string" OrElse elementKind = "number" OrElse elementKind = "boolean", elementKind, "object:" & elementKind)
                            End If
                        Else
                            Dim name = If(reader.GetAttribute("item"), reader.LocalName)
                            expected = MemberShape(parentContext, name)
                            If expected Is Nothing AndAlso extraShape IsNot Nothing Then expected = extraShape(parentContext, name)
                        End If
                    End If
                    Dim context = ValidateShape(expected, reader.GetAttribute("type"))
                    'The platform reader also recognizes NaN/Infinity. Those tokens are not
                    'JSON numbers, even inside ignored future metadata. Check the original
                    'number spelling without converting it to a bounded floating-point type.
                    If reader.GetAttribute("type") = "number" Then
                        If reader.IsEmptyElement Then Throw Invalid("Empty JSON number.")
                        numbers.Add(reader.Depth, New System.Text.StringBuilder())
                        'Every declared numeric JSON member/array element in v1 is Int32.
                        'Scientific numbers use typed bit strings. Unknown
                        'metadata retains the general JSON number grammar below.
                        If expected = "number" OrElse expected = "number?" Then structuralIntegers.Add(reader.Depth)
                    End If
                    If context IsNot Nothing AndAlso Not reader.IsEmptyElement Then contexts(reader.Depth) = context
                    If arrayCounts IsNot Nothing AndAlso context IsNot Nothing AndAlso Not reader.IsEmptyElement AndAlso
                        context.StartsWith("array:", StringComparison.Ordinal) Then arrayCounts(reader.Depth) = 0
                    If reader.GetAttribute("type") = "object" AndAlso Not reader.IsEmptyElement Then objects(reader.Depth) = New HashSet(Of String)(StringComparer.Ordinal)
                ElseIf reader.NodeType = XmlNodeType.Text OrElse reader.NodeType = XmlNodeType.CDATA OrElse
                    reader.NodeType = XmlNodeType.Whitespace OrElse reader.NodeType = XmlNodeType.SignificantWhitespace Then
                    Dim number As System.Text.StringBuilder = Nothing
                    If numbers.TryGetValue(reader.Depth - 1, number) Then number.Append(reader.Value)
                ElseIf reader.NodeType = XmlNodeType.EndElement Then
                    Dim number As System.Text.StringBuilder = Nothing
                    If numbers.TryGetValue(reader.Depth, number) Then
                        ValidateJsonNumber(number.ToString())
                        If structuralIntegers.Remove(reader.Depth) Then ValidateStructuralInteger(number.ToString())
                        numbers.Remove(reader.Depth)
                    End If
                    objects.Remove(reader.Depth)
                    contexts.Remove(reader.Depth)
                    If arrayCounts IsNot Nothing Then arrayCounts.Remove(reader.Depth)
                End If
            End While
        End Using
        If roots <> 1 Then Throw Invalid("Missing object envelope.")
    End Sub

    Private Shared Sub ValidateJsonNumber(token As String)
        Dim position As Integer = 0
        If token.Length = 0 Then Throw Invalid("Empty JSON number.")
        If token(position) = "-"c Then position += 1
        If position = token.Length Then Throw Invalid("Incomplete JSON number.")
        If token(position) = "0"c Then
            position += 1
        Else
            If token(position) < "1"c OrElse token(position) > "9"c Then Throw Invalid("Invalid JSON number.")
            While position < token.Length AndAlso JsonDigit(token(position)) : position += 1 : End While
        End If
        If position < token.Length AndAlso token(position) = "."c Then
            position += 1
            Dim start = position
            While position < token.Length AndAlso JsonDigit(token(position)) : position += 1 : End While
            If start = position Then Throw Invalid("Incomplete JSON fraction.")
        End If
        If position < token.Length AndAlso (token(position) = "e"c OrElse token(position) = "E"c) Then
            position += 1
            If position < token.Length AndAlso (token(position) = "+"c OrElse token(position) = "-"c) Then position += 1
            Dim start = position
            While position < token.Length AndAlso JsonDigit(token(position)) : position += 1 : End While
            If start = position Then Throw Invalid("Incomplete JSON exponent.")
        End If
        If position <> token.Length Then Throw Invalid("Invalid JSON number spelling.")
    End Sub

    Private Shared Function JsonDigit(ch As Char) As Boolean
        Return ch >= "0"c AndAlso ch <= "9"c
    End Function

    Private Shared Sub ValidateStructuralInteger(token As String)
        'Use the writer's exact integer grammar before DataContract conversion can
        'round a decimal/exponent alias. Existing owning validators retain their
        'field-specific semantic bounds. Unsigned metadata uses canonical strings.
        If token = "0" Then Return
        If token.Length = 0 OrElse token.Length > 11 Then Throw Invalid("Structural integer range exceeded.")
        Dim position = If(token(0) = "-"c, 1, 0)
        If position = token.Length OrElse token(position) < "1"c OrElse token(position) > "9"c Then Throw Invalid("Noncanonical structural integer.")
        While position < token.Length
            If Not JsonDigit(token(position)) Then Throw Invalid("Noncanonical structural integer.")
            position += 1
        End While
        Dim value As Long
        If Not Long.TryParse(token, NumberStyles.AllowLeadingSign, Invariant, value) OrElse
            value < Integer.MinValue OrElse value > Integer.MaxValue Then Throw Invalid("Structural integer range exceeded.")
    End Sub

    Private Shared Function ValidateShape(expected As String, actual As String) As String
        If expected Is Nothing Then Return Nothing 'Ordinary unknown metadata is intentionally ignored.
        If expected.EndsWith("?", StringComparison.Ordinal) Then
            If actual = "null" Then Return Nothing
            expected = expected.Substring(0, expected.Length - 1)
        End If
        If expected.StartsWith("object:", StringComparison.Ordinal) Then
            If actual <> "object" Then Throw Invalid("An object member has the wrong JSON token type.")
            Return expected.Substring(7)
        End If
        If expected.StartsWith("array:", StringComparison.Ordinal) Then
            If actual <> "array" Then Throw Invalid("An array member has the wrong JSON token type.")
            Return expected
        End If
        If actual <> expected Then Throw Invalid("A scalar member has the wrong JSON token type.")
        Return Nothing
    End Function

    Private Shared Function MemberShape(owner As String, name As String) As String
        Select Case owner
            Case "document", "plot-envelope"
                Select Case name
                    Case "schema", "textEncoding" : Return "string"
                    Case "version" : Return "number"
                    Case "artifacts" : If owner = "document" Then Return "array:artifact"
                    Case "outlierAnnotations" : If owner = "document" Then Return "object:outlier-witness"
                    Case "pairedTTest" : If owner = "document" Then Return "object:paired-t-witness"
                    Case "spearman" : If owner = "document" Then Return "object:spearman-witness"
                    Case "wilcoxon" : If owner = "document" Then Return "object:wilcoxon-witness"
                    Case "kendall" : If owner = "document" Then Return "object:kendall-witness"
                    Case "theilSen" : If owner = "document" Then Return "object:theil-sen-witness"
                    Case "plot" : If owner = "plot-envelope" Then Return "object:scatter"
                End Select
            Case "artifact"
                Select Case name
                    Case "id", "kind", "caption" : Return "string"
                    Case "table" : Return "object:table?"
                    Case "diagnostic" : Return "object:diagnostic?"
                    Case "reference" : Return "object:reference?"
                End Select
            Case "table"
                Select Case name
                    Case "rows", "columns", "titleRows", "headerTopRows", "headerLeftColumns", "footerRows" : Return "number"
                    Case "isResultTable" : Return "boolean"
                    Case "values" : Return "array:cell"
                    Case "pvalueColumns" : Return "array:number"
                    Case "pvalueCells" : Return "array:address"
                End Select
            Case "cell"
                If name = "kind" Then Return "string"
                If name = "data" Then Return "string?"
            Case "address"
                If name = "row" OrElse name = "column" Then Return "number"
            Case "diagnostic"
                If name = "severity" Then Return "number"
                If name = "code" OrElse name = "message" OrElse name = "fieldPath" Then Return "string"
            Case "reference"
                If name = "key" OrElse name = "purpose" OrElse name = "description" Then Return "string"
                If name = "data" Then Return "object:plot-data?"
            Case "plot-data"
                Select Case name
                    Case "version" : Return "number"
                    Case "kind", "payload", "geometry", "diagnostic" : Return "string"
                    Case "available" : Return "boolean"
                    Case "sources" : Return "array:plot-source"
                End Select
            Case "plot-source"
                Select Case name
                    Case "group", "observation", "selectedRow", "selectedColumn", "worksheetRow", "worksheetColumn" : Return "number"
                    Case "workbookId", "worksheetId", "worksheetName", "address" : Return "string"
                End Select
            Case "scatter"
                Select Case name
                    Case "key", "title", "xTitle", "yTitle", "xmin", "xmax", "xmajor", "ymin", "ymax", "ymajor", "diagnostic" : Return "string"
                    Case "logarithmic", "available" : Return "boolean"
                    Case "series" : Return "array:series"
                End Select
            Case "series"
                Select Case name
                    Case "name" : Return "string"
                    Case "x", "y", "labels" : Return "array:string"
                    Case "markers", "connect", "dashed", "emphasis" : Return "boolean"
                    Case "color" : Return "number"
                End Select
        End Select
        If owner = "document" AndAlso name = "blockedSubjects" Then Return "object:blocked-subjects"
        Dim rankShape = If(RankInputMemberShape(owner, name), If(KendallMemberShape(owner, name), TheilSenMemberShape(owner, name)))
        If rankShape IsNot Nothing Then Return rankShape
        Return If(BlockedMemberShape(owner, name),
            If(WilcoxonMemberShape(owner, name), If(SpearmanMemberShape(owner, name), If(PairedTTestMemberShape(owner, name), OutlierMemberShape(owner, name)))))
    End Function

    Private Shared Function Invalid(message As String) As ArgumentException
        Return New ArgumentException(message)
    End Function

    Private NotInheritable Class Budget
        Private values As Long, metadata As Long, textCharacters As Long
        Public Sub AddValues(count As Long)
            If count < 0 OrElse count > MaximumValues - values Then Throw Invalid("Cell/point budget exceeded.")
            values += count
        End Sub
        Public Sub AddMetadata(count As Integer)
            If count < 0 OrElse count > MaximumValues OrElse count > CLng(MaximumValues) * 4 - metadata Then Throw Invalid("Metadata array budget exceeded.")
            metadata += count
        End Sub
        Public Sub AddText(units As Integer)
            Dim encoded As Long = 4L * ((CLng(units) * 2 + 2) \ 3)
            If units < 0 OrElse encoded > MaximumCharacters - textCharacters Then Throw Invalid("Semantic text budget exceeded.")
            textCharacters += encoded
        End Sub
    End Class

    <DataContract(Name:="document", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireDocument
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="artifacts", Order:=3, IsRequired:=True)> Public Property Artifacts As WireArtifact()
        <DataMember(Name:="outlierAnnotations", Order:=4, EmitDefaultValue:=False)> Public Property OutlierAnnotations As OutlierWitness
        <DataMember(Name:="pairedTTest", Order:=5, EmitDefaultValue:=False)> Public Property PairedTTest As PairedTTestWitness
        <DataMember(Name:="spearman", Order:=6, EmitDefaultValue:=False)> Public Property Spearman As SpearmanWitness
        <DataMember(Name:="wilcoxon", Order:=7, EmitDefaultValue:=False)> Public Property Wilcoxon As WilcoxonWitness
        <DataMember(Name:="blockedSubjects", Order:=8, EmitDefaultValue:=False)> Public Property BlockedSubjects As BlockedSubjectWitness
        <DataMember(Name:="kendall", Order:=9, EmitDefaultValue:=False)> Public Property Kendall As KendallWitness
        <DataMember(Name:="theilSen", Order:=10, EmitDefaultValue:=False)> Public Property TheilSen As TheilSenWitness
    End Class

    <DataContract(Name:="plot-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WirePlotEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="plot", Order:=3, IsRequired:=True)> Public Property Plot As WirePlot
    End Class

    <DataContract(Name:="artifact", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireArtifact
        <DataMember(Name:="id", Order:=0, IsRequired:=True)> Public Property Id As String
        <DataMember(Name:="kind", Order:=1, IsRequired:=True)> Public Property Kind As String
        <DataMember(Name:="caption", Order:=2, IsRequired:=True)> Public Property Caption As String
        <DataMember(Name:="table", Order:=3, IsRequired:=True)> Public Property Table As WireTable
        <DataMember(Name:="diagnostic", Order:=4, IsRequired:=True)> Public Property Diagnostic As WireDiagnostic
        <DataMember(Name:="reference", Order:=5, IsRequired:=True)> Public Property Reference As WireReference
    End Class

    <DataContract(Name:="table", Namespace:=ContractNamespace)>
    Friend NotInheritable Class WireTable
        <DataMember(Name:="rows", Order:=0, IsRequired:=True)> Public Property Rows As Integer
        <DataMember(Name:="columns", Order:=1, IsRequired:=True)> Public Property Columns As Integer
        <DataMember(Name:="values", Order:=2, IsRequired:=True)> Public Property Values As WireCell()
        <DataMember(Name:="titleRows", Order:=3, IsRequired:=True)> Public Property TitleRows As Integer
        <DataMember(Name:="headerTopRows", Order:=4, IsRequired:=True)> Public Property HeaderTopRows As Integer
        <DataMember(Name:="headerLeftColumns", Order:=5, IsRequired:=True)> Public Property HeaderLeftColumns As Integer
        <DataMember(Name:="footerRows", Order:=6, IsRequired:=True)> Public Property FooterRows As Integer
        <DataMember(Name:="isResultTable", Order:=7, IsRequired:=True)> Public Property IsResultTable As Boolean
        <DataMember(Name:="pvalueColumns", Order:=8, IsRequired:=True)> Public Property PvalueColumns As Integer()
        <DataMember(Name:="pvalueCells", Order:=9, IsRequired:=True)> Public Property PvalueCells As WireAddress()
    End Class

    <DataContract(Name:="cell", Namespace:=ContractNamespace)>
    Friend NotInheritable Class WireCell
        <DataMember(Name:="kind", Order:=0, IsRequired:=True)> Public Property Kind As String
        <DataMember(Name:="data", Order:=1, IsRequired:=True)> Public Property Data As String
    End Class

    <DataContract(Name:="address", Namespace:=ContractNamespace)>
    Friend NotInheritable Class WireAddress
        <DataMember(Name:="row", Order:=0, IsRequired:=True)> Public Property Row As Integer
        <DataMember(Name:="column", Order:=1, IsRequired:=True)> Public Property Column As Integer
    End Class

    <DataContract(Name:="diagnostic", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireDiagnostic
        <DataMember(Name:="severity", Order:=0, IsRequired:=True)> Public Property Severity As Integer
        <DataMember(Name:="code", Order:=1, IsRequired:=True)> Public Property Code As String
        <DataMember(Name:="message", Order:=2, IsRequired:=True)> Public Property Message As String
        <DataMember(Name:="fieldPath", Order:=3, IsRequired:=True)> Public Property FieldPath As String
    End Class

    <DataContract(Name:="reference", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireReference
        <DataMember(Name:="key", Order:=0, IsRequired:=True)> Public Property Key As String
        <DataMember(Name:="purpose", Order:=1, IsRequired:=True)> Public Property Purpose As String
        <DataMember(Name:="description", Order:=2, IsRequired:=True)> Public Property Description As String
        <DataMember(Name:="data", Order:=3, EmitDefaultValue:=False)> Public Property Data As WirePlotData
    End Class

    <DataContract(Name:="plot-data", Namespace:=ContractNamespace)>
    Private NotInheritable Class WirePlotData
        <DataMember(Name:="version", Order:=0, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="kind", Order:=1, IsRequired:=True)> Public Property Kind As String
        <DataMember(Name:="payload", Order:=2, IsRequired:=True)> Public Property Payload As String
        <DataMember(Name:="geometry", Order:=3, IsRequired:=True)> Public Property Geometry As String
        <DataMember(Name:="available", Order:=4, IsRequired:=True)> Public Property Available As Boolean
        <DataMember(Name:="diagnostic", Order:=5, IsRequired:=True)> Public Property Diagnostic As String
        <DataMember(Name:="sources", Order:=6, IsRequired:=True)> Public Property Sources As WirePlotSource()
    End Class

    <DataContract(Name:="plot-source", Namespace:=ContractNamespace)>
    Friend NotInheritable Class WirePlotSource
        <DataMember(Name:="group", Order:=0, IsRequired:=True)> Public Property Group As Integer
        <DataMember(Name:="observation", Order:=1, IsRequired:=True)> Public Property Observation As Integer
        <DataMember(Name:="selectedRow", Order:=2, IsRequired:=True)> Public Property SelectedRow As Integer
        <DataMember(Name:="selectedColumn", Order:=3, IsRequired:=True)> Public Property SelectedColumn As Integer
        <DataMember(Name:="worksheetRow", Order:=4, IsRequired:=True)> Public Property WorksheetRow As Integer
        <DataMember(Name:="worksheetColumn", Order:=5, IsRequired:=True)> Public Property WorksheetColumn As Integer
        <DataMember(Name:="workbookId", Order:=6, IsRequired:=True)> Public Property WorkbookId As String
        <DataMember(Name:="worksheetId", Order:=7, IsRequired:=True)> Public Property WorksheetId As String
        <DataMember(Name:="worksheetName", Order:=8, IsRequired:=True)> Public Property WorksheetName As String
        <DataMember(Name:="address", Order:=9, IsRequired:=True)> Public Property Address As String
    End Class

    <DataContract(Name:="scatter", Namespace:=ContractNamespace)>
    Private NotInheritable Class WirePlot
        <DataMember(Name:="key", Order:=0, IsRequired:=True)> Public Property Key As String
        <DataMember(Name:="title", Order:=1, IsRequired:=True)> Public Property Title As String
        <DataMember(Name:="xTitle", Order:=2, IsRequired:=True)> Public Property XTitle As String
        <DataMember(Name:="yTitle", Order:=3, IsRequired:=True)> Public Property YTitle As String
        <DataMember(Name:="xmin", Order:=4, IsRequired:=True)> Public Property XMinimum As String
        <DataMember(Name:="xmax", Order:=5, IsRequired:=True)> Public Property XMaximum As String
        <DataMember(Name:="xmajor", Order:=6, IsRequired:=True)> Public Property XMajor As String
        <DataMember(Name:="ymin", Order:=7, IsRequired:=True)> Public Property YMinimum As String
        <DataMember(Name:="ymax", Order:=8, IsRequired:=True)> Public Property YMaximum As String
        <DataMember(Name:="ymajor", Order:=9, IsRequired:=True)> Public Property YMajor As String
        <DataMember(Name:="logarithmic", Order:=10, IsRequired:=True)> Public Property Logarithmic As Boolean
        <DataMember(Name:="available", Order:=11, IsRequired:=True)> Public Property Available As Boolean
        <DataMember(Name:="diagnostic", Order:=12, IsRequired:=True)> Public Property Diagnostic As String
        <DataMember(Name:="series", Order:=13, IsRequired:=True)> Public Property Series As WireSeries()
    End Class

    <DataContract(Name:="series", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireSeries
        <DataMember(Name:="name", Order:=0, IsRequired:=True)> Public Property Name As String
        <DataMember(Name:="x", Order:=1, IsRequired:=True)> Public Property X As String()
        <DataMember(Name:="y", Order:=2, IsRequired:=True)> Public Property Y As String()
        <DataMember(Name:="labels", Order:=3, IsRequired:=True)> Public Property Labels As String()
        <DataMember(Name:="markers", Order:=4, IsRequired:=True)> Public Property Markers As Boolean
        <DataMember(Name:="connect", Order:=5, IsRequired:=True)> Public Property Connect As Boolean
        <DataMember(Name:="color", Order:=6, IsRequired:=True)> Public Property Color As Integer
        <DataMember(Name:="dashed", Order:=7, IsRequired:=True)> Public Property Dashed As Boolean
        <DataMember(Name:="emphasis", Order:=8, IsRequired:=True)> Public Property Emphasis As Boolean
    End Class
End Class
