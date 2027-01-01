Option Explicit On
Option Strict On
Imports BESHStatNG.Core

Imports System
Imports System.Collections.Generic
Imports System.Globalization



    Public Enum OutputArtifactKind
        Table = 1
        Diagnostic = 2
        Plot = 3
    End Enum

    Public Enum OutputDiagnosticSeverity
        Warning = 1
        Fault = 2
    End Enum

    ''' <summary>Closed immutable presentation family. IDs are ordinal, document-local keys.</summary>
    Public MustInherit Class OutputArtifact
        Friend Sub New(id As String, kind As OutputArtifactKind, caption As String)
            If String.IsNullOrWhiteSpace(id) Then Throw New ArgumentException("Artifact ID is required.", NameOf(id))
            Me.Id = id
            Me.Kind = kind
            Me.Caption = If(caption, String.Empty)
        End Sub

        Public ReadOnly Property Id As String
        Public ReadOnly Property Kind As OutputArtifactKind
        ''' <summary>Optional document-level caption; does not replace table title cells.</summary>
        Public ReadOnly Property Caption As String
    End Class

    ''' <summary>
    ''' In-memory snapshot of the entire assembled Core matrix and its metadata.
    ''' Model returns an independent copy. Only immutable scalar cell payloads are supported;
    ''' arbitrary objects cannot be made safe by a shallow array clone.
    ''' </summary>
    Public NotInheritable Class OutputTableArtifact
        Inherits OutputArtifact

        Private ReadOnly _model As Global.BESHStatNG.Core.ResultTableOutputModel
        Private ReadOnly _compact As CorrespondenceCellBuffer

        Friend Sub New(id As String, caption As String, shape As ResultTableOutputModel, values As CorrespondenceCellBuffer)
            MyBase.New(id, OutputArtifactKind.Table, caption)
            If shape Is Nothing OrElse values Is Nothing Then Throw New ArgumentNullException("table")
            If shape.PvalueColumns.Count <> 0 OrElse shape.PvalueCells.Count <> 0 Then
                Throw New ArgumentException("Correspondence tables do not carry probability roles.")
            End If
            _model = New ResultTableOutputModel(Nothing, shape.HeaderTopRows, shape.HeaderLeftColumns,
                                                shape.FooterRows, titleRows:=shape.TitleRows, isResultTable:=shape.IsResultTable)
            _compact = values
        End Sub

        Public ReadOnly Property IsCompact As Boolean
            Get
                Return _compact IsNot Nothing
            End Get
        End Property

        Public ReadOnly Property TitleRows As Integer
            Get
                Return _model.TitleRows
            End Get
        End Property

        Public ReadOnly Property HeaderTopRows As Integer
            Get
                Return _model.HeaderTopRows
            End Get
        End Property

        Public ReadOnly Property HeaderLeftColumns As Integer
            Get
                Return _model.HeaderLeftColumns
            End Get
        End Property

        Friend ReadOnly Property IsResultTable As Boolean
            Get
                Return _model.IsResultTable
            End Get
        End Property

        Public ReadOnly Property FooterRows As Integer
            Get
                Return _model.FooterRows
            End Get
        End Property

        Friend ReadOnly Property CompactCells As CorrespondenceCellBuffer
            Get
                Return _compact
            End Get
        End Property

        Public Function ValueAt(row As Integer, column As Integer) As Object
            If row < 0 OrElse row >= RowCount Then Throw New ArgumentOutOfRangeException(NameOf(row))
            If column < 0 OrElse column >= ColumnCount Then Throw New ArgumentOutOfRangeException(NameOf(column))
            Return If(_compact Is Nothing, _model.Values(row, column), _compact.Read(row * ColumnCount + column))
        End Function

        Public Sub New(id As String, model As Global.BESHStatNG.Core.ResultTableOutputModel,
                       Optional caption As String = Nothing)
            MyBase.New(id, OutputArtifactKind.Table, caption)
            If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
            If model.Values Is Nothing Then Throw New ArgumentException("Table values are required.", NameOf(model))
            If model.Values.GetLowerBound(0) <> 0 OrElse model.Values.GetLowerBound(1) <> 0 Then
                Throw New ArgumentException("Table values must have zero-based array bounds.", NameOf(model))
            End If
            If model.TitleRows < 0 OrElse model.HeaderTopRows < 0 OrElse model.FooterRows < 0 OrElse
               model.HeaderLeftColumns < 0 OrElse model.HeaderLeftColumns > model.ColumnCount OrElse
               CLng(model.TitleRows) + model.HeaderTopRows + model.FooterRows > model.RowCount Then
                Throw New ArgumentException("Table section counts exceed the matrix dimensions or are negative.", NameOf(model))
            End If
            For Each value As Object In model.Values
                ValidateValue(value)
            Next
            _model = CopyModel(model)
        End Sub

        Public ReadOnly Property RowCount As Integer
            Get
                Return If(_compact Is Nothing, _model.RowCount, _compact.RowCount)
            End Get
        End Property

        Public ReadOnly Property ColumnCount As Integer
            Get
                Return If(_compact Is Nothing, _model.ColumnCount, _compact.ColumnCount)
            End Get
        End Property

        ''' <summary>
        ''' Includes actual title/footer rows. P-value annotations retain the Core DTO's exact
        ''' order, duplicates and values, including out-of-range entries; no placement is inferred.
        ''' Core ResultTable's AddPvalue* methods already filter invalid/duplicate annotations.
        ''' </summary>
        Public ReadOnly Property Model As Global.BESHStatNG.Core.ResultTableOutputModel
            Get
                If _compact Is Nothing Then Return CopyModel(_model)
                Dim values(RowCount - 1, ColumnCount - 1) As Object
                For row = 0 To RowCount - 1
                    For column = 0 To ColumnCount - 1
                        values(row, column) = _compact.Read(row * ColumnCount + column)
                    Next
                Next
                Return New ResultTableOutputModel(values, HeaderTopRows, HeaderLeftColumns, FooterRows,
                                                  titleRows:=TitleRows, isResultTable:=_model.IsResultTable)
            End Get
        End Property

        Friend Function CompactForCorrespondence(cancellation As Threading.CancellationToken) As OutputTableArtifact
            If IsCompact Then Return Me
            Return CorrespondenceCellBuffer.Pack(Id, Caption, _model, cancellation)
        End Function

        Public Shared Function FromTable(id As String, table As Global.BESHStatNG.Core.ResultTable,
                                         Optional caption As String = Nothing) As OutputTableArtifact
            If table Is Nothing Then Throw New ArgumentNullException(NameOf(table))
            Return New OutputTableArtifact(id, table.ToOutputModel(), caption)
        End Function

        Private Shared Function CopyModel(source As Global.BESHStatNG.Core.ResultTableOutputModel) As Global.BESHStatNG.Core.ResultTableOutputModel
            Return New Global.BESHStatNG.Core.ResultTableOutputModel(
                DirectCast(source.Values.Clone(), Object(,)), source.HeaderTopRows, source.HeaderLeftColumns,
                source.FooterRows, source.PvalueColumns, source.TitleRows, source.IsResultTable, source.PvalueCells)
        End Function

        Private Shared Sub ValidateValue(value As Object)
            If value Is Nothing Then Return
            Dim valueType As Type = value.GetType()
            If Not valueType.IsEnum Then
                Select Case Type.GetTypeCode(valueType)
                    Case TypeCode.String, TypeCode.Boolean,
                         TypeCode.SByte, TypeCode.Byte, TypeCode.Int16, TypeCode.UInt16,
                         TypeCode.Int32, TypeCode.UInt32, TypeCode.Int64, TypeCode.UInt64,
                         TypeCode.Single, TypeCode.Double, TypeCode.Decimal
                        Return
                End Select
            End If
            Throw New ArgumentException("Unsupported output cell payload type: " & valueType.FullName & ".", NameOf(value))
        End Sub
    End Class

    Public NotInheritable Class OutputDiagnosticArtifact
        Inherits OutputArtifact

        Public Sub New(id As String, severity As OutputDiagnosticSeverity, code As String,
                       message As String, Optional fieldPath As String = Nothing)
            MyBase.New(id, OutputArtifactKind.Diagnostic, Nothing)
            If severity <> OutputDiagnosticSeverity.Warning AndAlso severity <> OutputDiagnosticSeverity.Fault Then
                Throw New ArgumentOutOfRangeException(NameOf(severity))
            End If
            If String.IsNullOrWhiteSpace(code) Then Throw New ArgumentException("Diagnostic code is required.", NameOf(code))
            If String.IsNullOrWhiteSpace(message) Then Throw New ArgumentException("Diagnostic message is required.", NameOf(message))
            Me.Severity = severity
            Me.Code = code
            Me.Message = message
            Me.FieldPath = If(fieldPath, String.Empty)
        End Sub

        Public ReadOnly Property Severity As OutputDiagnosticSeverity
        Public ReadOnly Property Code As String
        Public ReadOnly Property Message As String
        Public ReadOnly Property FieldPath As String
    End Class

    ''' <summary>
    ''' A logical plot reference. The additive Data contract carries full neutral
    ''' data/geometry when present; old references retain Data = Nothing.
    ''' ReferenceKey is a logical key, not a file path, URL, workbook address or host object.
    ''' </summary>
    Public NotInheritable Class OutputPlotArtifact
        Inherits OutputArtifact

        Public Sub New(id As String, referenceKey As String, purpose As String,
                       Optional caption As String = Nothing, Optional description As String = Nothing)
            MyBase.New(id, OutputArtifactKind.Plot, caption)
            If String.IsNullOrWhiteSpace(referenceKey) Then Throw New ArgumentException("Plot reference key is required.", NameOf(referenceKey))
            If String.IsNullOrWhiteSpace(purpose) Then Throw New ArgumentException("Plot purpose is required.", NameOf(purpose))
            Me.ReferenceKey = referenceKey
            Me.Purpose = purpose
            Me.Description = If(description, String.Empty)
        End Sub

        Public ReadOnly Property ReferenceKey As String
        Public ReadOnly Property Purpose As String
        Public ReadOnly Property Description As String
        Public ReadOnly Property Data As OutputPlotData
        Public Sub New(id As String, referenceKey As String, purpose As String, data As OutputPlotData,
                       caption As String, description As String)
            Me.New(id, referenceKey, purpose, caption, description)
            If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
            Me.Data = data
        End Sub
    End Class

    ''' <summary>
    ''' In-memory ordered presentation snapshot, intentionally without a serialization contract.
    ''' Analysis identity/status, metrics and typed detail remain in AnalysisResultDocument v1.
    ''' No cell normalization, semantic styles, destination or layout is performed here.
    ''' </summary>
    Public NotInheritable Class OutputDocument
        Public Const DistributionRocSummaryTableId As String = "table-roc-summary"
        Public Const DistributionRocCutoffsTableId As String = "table-roc-cutoffs"

        Private ReadOnly _artifacts As IReadOnlyList(Of OutputArtifact)

        Public Sub New(artifacts As IEnumerable(Of OutputArtifact))
            Me.New(artifacts, Nothing)
        End Sub

        Friend Sub New(artifacts As IEnumerable(Of OutputArtifact), outlierWitness As PortableOutputCodec.OutlierWitness,
                       Optional pairedWitness As PortableOutputCodec.PairedTTestWitness = Nothing,
                       Optional spearmanWitness As PortableOutputCodec.SpearmanWitness = Nothing,
                       Optional wilcoxonWitness As PortableOutputCodec.WilcoxonWitness = Nothing,
                       Optional blockedWitness As PortableOutputCodec.BlockedSubjectWitness = Nothing,
                       Optional kendallWitness As PortableOutputCodec.KendallWitness = Nothing,
                       Optional theilSenWitness As PortableOutputCodec.TheilSenWitness = Nothing)
            If artifacts Is Nothing Then Throw New ArgumentNullException(NameOf(artifacts))
            Dim items As New List(Of OutputArtifact)()
            Dim ids As New HashSet(Of String)(StringComparer.Ordinal)
            For Each artifact As OutputArtifact In artifacts
                If artifact Is Nothing Then Throw New ArgumentException("Null output artifact.", NameOf(artifacts))
                If Not ids.Add(artifact.Id) Then Throw New ArgumentException("Duplicate output artifact ID: " & artifact.Id, NameOf(artifacts))
                items.Add(artifact)
            Next
            _artifacts = items.AsReadOnly()
            Me.OutlierWitness = outlierWitness
            Me.PairedWitness = pairedWitness
            Me.Spearman = spearmanWitness
            Me.Wilcoxon = wilcoxonWitness
            Me.BlockedSubjects = blockedWitness
            Me.Kendall = kendallWitness
            Me.TheilSen = theilSenWitness
        End Sub

        Friend ReadOnly Property OutlierWitness As PortableOutputCodec.OutlierWitness
        Friend ReadOnly Property PairedWitness As PortableOutputCodec.PairedTTestWitness
        Friend ReadOnly Property Kendall As PortableOutputCodec.KendallWitness
        Friend ReadOnly Property TheilSen As PortableOutputCodec.TheilSenWitness
        Friend ReadOnly Property Spearman As PortableOutputCodec.SpearmanWitness
        Friend ReadOnly Property Wilcoxon As PortableOutputCodec.WilcoxonWitness
        Friend ReadOnly Property BlockedSubjects As PortableOutputCodec.BlockedSubjectWitness

        Public ReadOnly Property Artifacts As IReadOnlyList(Of OutputArtifact)
            Get
                Return _artifacts
            End Get
        End Property

        Public Shared Function FromTable(table As Global.BESHStatNG.Core.ResultTable) As OutputDocument
            Return New OutputDocument(New OutputArtifact() {OutputTableArtifact.FromTable("table-0", table)})
        End Function

        Public Shared Function FromModel(model As Global.BESHStatNG.Core.ResultTableOutputModel) As OutputDocument
            Return New OutputDocument(New OutputArtifact() {New OutputTableArtifact("table-0", model)})
        End Function

        ''' <summary>Uses the captured analysis envelope, not subsequently mutated legacy Tables.</summary>
        Public Shared Function FromResult(result As SpreadsheetAnalysisResult) As OutputDocument
            If result Is Nothing Then Throw New ArgumentNullException(NameOf(result))
            Return FromAnalysis(result.Document)
        End Function

        ''' <summary>
        ''' Tables in source order, then warnings, then faults, then explicitly supplied trailing
        ''' artifacts. Each collection retains source order. Metrics/detail are not presentation.
        ''' For interleaving, construct OutputDocument directly with the desired sequence.
        ''' </summary>
        Public Shared Function FromAnalysis(source As AnalysisResultDocument,
                                            Optional trailingArtifacts As IEnumerable(Of OutputArtifact) = Nothing) As OutputDocument
            Return CreateFromAnalysis(source, False, trailingArtifacts)
        End Function

        ''' <summary>Explicit full prepared presentation for production hosts. Old
        ''' FromAnalysis/FromResult calls preserve their tables-only MCP projection.
        ''' All data comes from the same completed preparation; no statistics run here.</summary>
        Public Shared Function FromPreparedAnalysis(source As AnalysisResultDocument,
                                                    Optional trailingArtifacts As IEnumerable(Of OutputArtifact) = Nothing) As OutputDocument
            Return CreateFromAnalysis(source, True, trailingArtifacts)
        End Function

        Private Shared Function CreateFromAnalysis(source As AnalysisResultDocument, includePreparedPlots As Boolean,
                                                   trailingArtifacts As IEnumerable(Of OutputArtifact)) As OutputDocument
            If source Is Nothing Then Throw New ArgumentNullException(NameOf(source))
            Dim paired As PairedTTestAnalysisResult = Nothing
            Dim kendall As KendallCorrelationAnalysisResult = Nothing
            Dim theilSen As TheilSenAnalysisResult = Nothing
            Dim omnibus As BlockedOmnibusResult = Nothing
            Dim spearman As SpearmanCorrelationAnalysisResult = Nothing
            Dim wilcoxon As WilcoxonSignedRankAnalysisResult = Nothing
            Dim repeated As RepeatedMeasuresAnovaAnalysisResult = Nothing, friedman As FriedmanAnalysisResult = Nothing
            Dim categorical As CategoricalAnalysisResult = Nothing
            Dim pb As PassingBablokAnalysisResult = Nothing, icc As IccAnalysisResult = Nothing
            Dim deming As DemingAnalysisResult = Nothing, bland As BlandAltmanAnalysisResult = Nothing
            Dim kappa As KappaAnalysisResult = Nothing, lin As LinAnalysisResult = Nothing
            Dim sampleSize As SampleSizePreparedResult = Nothing
            Dim linearModel As LinearModelAnalysisResult = Nothing
            Dim generalizedModel As GeneralizedLinearModelResult = Nothing
            Dim gaussian As GaussianIdentityResult = Nothing
            Dim nb2 As NegativeBinomial2Result = Nothing
            Dim binomial As BinomialGlmResult = Nothing
            Dim gamma As GammaGlmResult = Nothing
            Dim zip As ZeroInflatedPoissonResult = Nothing
            Dim gee As GeeAnalysisResult = Nothing
            Dim categoricalLogit As CategoricalLogitResult = Nothing
            Dim survival As SurvivalAnalysisResult = Nothing
            If source.TypedDetail IsNot Nothing Then
                Dim manova As ManovaResult = Nothing
                If source.TypedDetail.TryGet(manova) Then
                    If trailingArtifacts Is Nothing Then Return manova.Output
                    Return New OutputDocument(manova.Output.Artifacts.Concat(trailingArtifacts))
                End If
                Dim ancova As AncovaResult = Nothing
                If source.TypedDetail.TryGet(ancova) Then
                    If trailingArtifacts Is Nothing Then Return ancova.Output
                    Return New OutputDocument(ancova.Output.Artifacts.Concat(trailingArtifacts))
                End If
                If includePreparedPlots Then
                    Dim pca As PcaAnalysisResult = Nothing
                    Dim factor As FactorAnalysisResult = Nothing
                    Dim discriminant As DiscriminantAnalysisResult = Nothing
                    Dim hotelling As HotellingAnalysisResult = Nothing
                    Dim correspondence As CorrespondenceAnalysisResult = Nothing
                    Dim clustering As ClusteringAnalysisResult = Nothing
                    Dim prepared As OutputDocument = Nothing
                    If source.TypedDetail.TryGet(clustering) Then prepared = clustering.Output
                    If source.TypedDetail.TryGet(pca) Then prepared = pca.Output
                    If source.TypedDetail.TryGet(factor) Then prepared = factor.Output
                    If source.TypedDetail.TryGet(discriminant) Then prepared = discriminant.Output
                    If source.TypedDetail.TryGet(hotelling) Then prepared = hotelling.Output
                    If source.TypedDetail.TryGet(correspondence) Then prepared = correspondence.Output
                    If prepared IsNot Nothing Then
                        If trailingArtifacts Is Nothing Then Return prepared
                        Return New OutputDocument(prepared.Artifacts.Concat(trailingArtifacts))
                    End If
                End If
                Dim competingRisk As OutputDocument = Nothing
                If source.TypedDetail.TryGet(competingRisk) Then
                    If trailingArtifacts Is Nothing Then Return competingRisk
                    Return New OutputDocument(competingRisk.Artifacts.Concat(trailingArtifacts))
                End If
                Dim cox As CoxAnalysisResult = Nothing
                If source.TypedDetail.TryGet(cox) Then
                    If trailingArtifacts Is Nothing Then Return cox.Document
                    Return New OutputDocument(cox.Document.Artifacts.Concat(trailingArtifacts))
                End If
                Dim mmrm As MmrmAnalysisResult = Nothing
                If source.TypedDetail.TryGet(mmrm) Then
                    If trailingArtifacts Is Nothing Then Return mmrm.Document
                    Return New OutputDocument(mmrm.Document.Artifacts.Concat(trailingArtifacts))
                End If
                Dim lmm As LmmAnalysisResult = Nothing
                If source.TypedDetail.TryGet(lmm) Then
                    If trailingArtifacts Is Nothing Then Return lmm.Document
                    Return New OutputDocument(lmm.Document.Artifacts.Concat(trailingArtifacts))
                End If
                source.TypedDetail.TryGet(paired)
                source.TypedDetail.TryGet(spearman)
                source.TypedDetail.TryGet(kendall)
                source.TypedDetail.TryGet(theilSen)
                source.TypedDetail.TryGet(omnibus)
                source.TypedDetail.TryGet(wilcoxon)
                source.TypedDetail.TryGet(repeated)
                source.TypedDetail.TryGet(friedman)
                source.TypedDetail.TryGet(categorical)
                source.TypedDetail.TryGet(pb)
                source.TypedDetail.TryGet(icc)
                source.TypedDetail.TryGet(deming)
                source.TypedDetail.TryGet(bland)
                source.TypedDetail.TryGet(kappa)
                source.TypedDetail.TryGet(lin)
                source.TypedDetail.TryGet(sampleSize)
                source.TypedDetail.TryGet(linearModel)
                source.TypedDetail.TryGet(generalizedModel)
                source.TypedDetail.TryGet(gaussian)
                source.TypedDetail.TryGet(nb2)
                source.TypedDetail.TryGet(binomial)
                source.TypedDetail.TryGet(gamma)
                source.TypedDetail.TryGet(zip)
                source.TypedDetail.TryGet(gee)
                source.TypedDetail.TryGet(categoricalLogit)
                source.TypedDetail.TryGet(survival)
            End If
            Dim items As New List(Of OutputArtifact)()
            For Each table As AnalysisTableArtifact In source.Tables
                Dim id = If(paired IsNot Nothing AndAlso table.Index = 0, PortableOutputCodec.PairedTableId,
                            If(spearman IsNot Nothing AndAlso table.Index = 0, PortableOutputCodec.SpearmanTableId,
                            If(wilcoxon IsNot Nothing AndAlso table.Index = 0, PortableOutputCodec.WilcoxonTableId,
                            If(repeated IsNot Nothing AndAlso table.Index = 0, PortableOutputCodec.RepeatedMeasuresTableId,
                            If(friedman IsNot Nothing AndAlso table.Index = 0, PortableOutputCodec.FriedmanTableId,
                               "table-" & If(categorical IsNot Nothing OrElse pb IsNot Nothing OrElse icc IsNot Nothing OrElse
                                   deming IsNot Nothing OrElse bland IsNot Nothing OrElse kappa IsNot Nothing OrElse lin IsNot Nothing OrElse
                                   sampleSize IsNot Nothing, source.AnalysisId & "-", "") &
                               table.Index.ToString(CultureInfo.InvariantCulture))))))
                If table.Index = 0 AndAlso kendall IsNot Nothing Then id = PortableOutputCodec.KendallTableId
                If source.AnalysisId = AnalysisIds.RocCurve Then
                    If table.Index = 0 Then id = DistributionRocSummaryTableId
                    If table.Index = 1 Then id = DistributionRocCutoffsTableId
                End If
                If table.Index = 0 AndAlso theilSen IsNot Nothing Then id = PortableOutputCodec.TheilSenTableId
                If omnibus IsNot Nothing Then id = PortableOutputCodec.OmnibusTableId(omnibus.Method, table.Index)
                If linearModel IsNot Nothing Then id = linearModel.TableKey(table.Index)
                If generalizedModel IsNot Nothing Then id = generalizedModel.Tables(table.Index).Id
                If gaussian IsNot Nothing Then id = gaussian.Tables(table.Index).Id
                If nb2 IsNot Nothing Then id = nb2.Tables(table.Index).Id
                If binomial IsNot Nothing Then id = binomial.Tables(table.Index).Id
                If gamma IsNot Nothing Then id = gamma.Tables(table.Index).Id
                If zip IsNot Nothing Then id = zip.Tables(table.Index).Id
                If gee IsNot Nothing Then id = gee.Tables(table.Index).Id
                If categoricalLogit IsNot Nothing Then id = categoricalLogit.Tables(table.Index).Id
                Dim caption = If(id = PortableOutputCodec.WilcoxonTableId,
                    PortableOutputCodec.WilcoxonCaption(wilcoxon.Input.FirstName, wilcoxon.Input.SecondName), Nothing)
                items.Add(New OutputTableArtifact(id, table.Model, caption))
            Next
            RegressionSelectionReport.AppendOutput(items, If(linearModel?.Input.Model,
                If(generalizedModel?.Input.Model, If(gaussian?.Input.Model, If(nb2?.Input.Model,
                    If(binomial?.Input.Model, If(gamma?.Input.Model, zip?.Input.CountModel)))))), zip?.Input.Omissions.Count)
            Dim index As Integer = 0
            For Each warning As AnalysisWarning In source.Warnings
                items.Add(New OutputDiagnosticArtifact("warning-" & index.ToString(CultureInfo.InvariantCulture),
                    OutputDiagnosticSeverity.Warning, warning.Code, warning.Message, warning.FieldPath))
                index += 1
            Next
            index = 0
            For Each fault As AnalysisFault In source.Faults
                items.Add(New OutputDiagnosticArtifact("fault-" & index.ToString(CultureInfo.InvariantCulture),
                    OutputDiagnosticSeverity.Fault, fault.Code, fault.Message, fault.FieldPath))
                index += 1
            Next
            If linearModel?.WriteBlockReason IsNot Nothing Then
                items.Add(New OutputDiagnosticArtifact("linear-model-write-hold", OutputDiagnosticSeverity.Fault,
                    LinearModelAnalysisResult.UnsafeWriteCode, linearModel.WriteBlockReason, "output"))
            End If
            If generalizedModel?.WriteBlockReason IsNot Nothing Then
                items.Add(New OutputDiagnosticArtifact("poisson-log-write-hold", OutputDiagnosticSeverity.Fault,
                    GeneralizedLinearModelResult.UnsafeWriteCode, generalizedModel.WriteBlockReason, "output"))
            End If
            If gaussian?.WriteBlockReason IsNot Nothing Then
                items.Add(New OutputDiagnosticArtifact("gaussian-identity-write-hold", OutputDiagnosticSeverity.Fault,
                    GaussianIdentityResult.UnsafeWriteCode, gaussian.WriteBlockReason, "output"))
            End If
            If nb2?.WriteBlockReason IsNot Nothing Then
                items.Add(New OutputDiagnosticArtifact("negative-binomial-2-write-hold", OutputDiagnosticSeverity.Fault,
                    NegativeBinomial2Result.UnsafeWriteCode, nb2.WriteBlockReason, "output"))
            End If
            If binomial?.WriteBlockReason IsNot Nothing Then
                items.Add(New OutputDiagnosticArtifact("binomial-glm-write-hold", OutputDiagnosticSeverity.Fault,
                    BinomialGlmResult.UnsafeWriteCode, binomial.WriteBlockReason, "output"))
            End If
            If gamma?.WriteBlockReason IsNot Nothing Then
                items.Add(New OutputDiagnosticArtifact("gamma-glm-write-hold", OutputDiagnosticSeverity.Fault,
                    GammaGlmResult.UnsafeWriteCode, gamma.WriteBlockReason, "output"))
            End If
            If zip?.WriteBlockReason IsNot Nothing Then
                items.Add(New OutputDiagnosticArtifact("zero-inflated-poisson-write-hold", OutputDiagnosticSeverity.Fault,
                    ZeroInflatedPoissonResult.UnsafeWriteCode, zip.WriteBlockReason, "output"))
            End If
            If gee?.WriteBlockReason IsNot Nothing Then
                items.Add(New OutputDiagnosticArtifact("gee-write-hold", OutputDiagnosticSeverity.Fault,
                    GeeAnalysisResult.UnsafeWriteCode, gee.WriteBlockReason, "output"))
            End If
            If categoricalLogit?.WriteBlockReason IsNot Nothing Then
                items.Add(New OutputDiagnosticArtifact("categorical-logit-write-hold", OutputDiagnosticSeverity.Fault,
                    CategoricalLogitResult.UnsafeWriteCode, categoricalLogit.WriteBlockReason, "output"))
            End If
            If includePreparedPlots AndAlso source.TypedDetail IsNot Nothing Then
                Dim regression As IRegressionDiagnosticResult = Nothing
                If source.TypedDetail.TryGet(regression) Then items.AddRange(regression.DiagnosticPlots)
            End If
            Dim outlierWitness As PortableOutputCodec.OutlierWitness = Nothing
            Dim verifySymmetry As Boolean = False
            If source.TypedDetail IsNot Nothing Then
                Dim anova As OneWayAnovaApplicationResult = Nothing, kw As KruskalWallisApplicationResult = Nothing
                Dim descriptive As DescriptiveStatisticsApplicationResult = Nothing
                Dim unpaired As UnpairedTTestApplicationResult = Nothing
                Dim distribution As DistributionPlotResult = Nothing
                Dim sankey As SankeyWorksheetResult = Nothing
                Dim polar As PolarWorksheetResult = Nothing
                Dim mannWhitney As MannWhitneyApplicationResult = Nothing
                Dim normality As NormalityAnalysisResult = Nothing
                Dim outliers As UnivariateOutliersResult = Nothing
                Dim varianceOrSymmetry As AssumptionAnalysisResult = Nothing
                If source.TypedDetail.TryGet(anova) AndAlso anova.Supplements IsNot Nothing AndAlso (includePreparedPlots OrElse anova.Supplements.HasSupplementarySelections) Then
                    items.AddRange(anova.Supplements.PlotArtifacts)
                ElseIf source.TypedDetail.TryGet(kw) AndAlso kw.Supplements IsNot Nothing AndAlso (includePreparedPlots OrElse kw.Supplements.HasSupplementarySelections) Then
                    items.AddRange(kw.Supplements.PlotArtifacts)
                ElseIf source.TypedDetail.TryGet(descriptive) Then
                    items.AddRange(descriptive.PlotArtifacts)
                ElseIf source.TypedDetail.TryGet(unpaired) Then
                    items.AddRange(unpaired.PlotArtifacts)
                ElseIf source.TypedDetail.TryGet(distribution) Then
                    items.AddRange(distribution.Plots)
                ElseIf includePreparedPlots AndAlso source.TypedDetail.TryGet(polar) Then
                    items.Add(polar.Plot)
                ElseIf includePreparedPlots AndAlso source.TypedDetail.TryGet(sankey) Then
                    items.Add(sankey.Plot)
                ElseIf source.TypedDetail.TryGet(mannWhitney) Then
                    items.AddRange(mannWhitney.PlotArtifacts)
                ElseIf source.TypedDetail.TryGet(normality) Then
                    items.AddRange(normality.PlotArtifacts)
                ElseIf source.TypedDetail.TryGet(outliers) Then
                    items.AddRange(outliers.PlotArtifacts)
                    outlierWitness = PortableOutputCodec.CaptureOutlierWitness(outliers)
                ElseIf source.TypedDetail.TryGet(varianceOrSymmetry) Then
                    items.AddRange(varianceOrSymmetry.PlotArtifacts)
                    verifySymmetry = TypeOf varianceOrSymmetry.Options Is SymmetryAnalysisOptions
                ElseIf source.TypedDetail.TryGet(categorical) Then
                    items.AddRange(categorical.Plots)
                ElseIf pb IsNot Nothing AndAlso pb.PlotArtifact IsNot Nothing Then
                    items.Add(pb.PlotArtifact)
                ElseIf deming IsNot Nothing AndAlso deming.PlotArtifact IsNot Nothing Then
                    items.Add(deming.PlotArtifact)
                ElseIf includePreparedPlots AndAlso theilSen IsNot Nothing AndAlso theilSen.PlotArtifact IsNot Nothing Then
                    items.Add(theilSen.PlotArtifact)
                ElseIf bland IsNot Nothing AndAlso bland.PlotArtifact IsNot Nothing Then
                    items.Add(bland.PlotArtifact)
                ElseIf lin IsNot Nothing AndAlso lin.PlotArtifact IsNot Nothing Then
                    items.Add(lin.PlotArtifact)
                ElseIf paired IsNot Nothing Then
                    items.AddRange(paired.PlotArtifacts)
                ElseIf repeated IsNot Nothing Then
                    items.AddRange(repeated.Plots)
                ElseIf friedman IsNot Nothing Then
                    If friedman.BoxPlot IsNot Nothing Then items.Add(friedman.BoxPlot)
                    For Each scene In friedman.RankScenes
                        Dim key = If(scene.MeanRankPlot, "friedman-mean-rank", "friedman-critical-difference")
                        Dim caption = If(scene.MeanRankPlot, "Friedman mean ranks", "Friedman critical differences")
                        items.Add(New OutputPlotArtifact("plot-" & key, key, caption,
                            OutputPlotData.FromFriedman(scene.SourceSpec), caption,
                            "Friedman ranks and Nemenyi critical-difference guides"))
                    Next
                End If
            End If
            If includePreparedPlots AndAlso survival?.PlotArtifact IsNot Nothing Then items.Add(survival.PlotArtifact)
            If trailingArtifacts IsNot Nothing Then items.AddRange(trailingArtifacts)
            Dim pairedWitness = If(paired Is Nothing, Nothing, PortableOutputCodec.CapturePairedTTestWitness(paired))
            Dim spearmanWitness = If(spearman Is Nothing, Nothing, PortableOutputCodec.CaptureSpearmanWitness(spearman))
            Dim wilcoxonWitness = If(wilcoxon Is Nothing, Nothing, PortableOutputCodec.CaptureWilcoxonWitness(wilcoxon))
            Dim blockedWitness As PortableOutputCodec.BlockedSubjectWitness = Nothing
            If repeated IsNot Nothing Then
                blockedWitness = PortableOutputCodec.CaptureBlockedSubjects(repeated.Input, AnalysisIds.RepeatedMeasuresAnova, repeated.Options.Alpha)
            ElseIf friedman IsNot Nothing Then
                blockedWitness = PortableOutputCodec.CaptureBlockedSubjects(friedman.Input, AnalysisIds.Friedman, friedman.Options.Alpha)
            End If
            If omnibus IsNot Nothing Then blockedWitness = PortableOutputCodec.CaptureBlockedOmnibus(omnibus)
            Dim kendallWitness = If(kendall Is Nothing, Nothing, PortableOutputCodec.CaptureKendallWitness(kendall))
            Dim theilSenWitness = If(theilSen Is Nothing, Nothing, PortableOutputCodec.CaptureTheilSenWitness(theilSen, includePreparedPlots))
            Dim document As New OutputDocument(items, outlierWitness, pairedWitness, spearmanWitness, wilcoxonWitness, blockedWitness, kendallWitness, theilSenWitness)
            PortableOutputCodec.ValidateRankOutput(document)
            If spearmanWitness IsNot Nothing Then PortableOutputCodec.ValidateSpearmanOutput(document)
            If outlierWitness IsNot Nothing Then PortableOutputCodec.ValidateOutlierAnnotations(document)
            If verifySymmetry Then PortableOutputCodec.ValidateSymmetryOutput(document)
            If pairedWitness IsNot Nothing Then
                PortableOutputCodec.ValidatePairedTTestOutput(document)
                Return GroupedPlotTransportPolicy.Project(document)
            End If
            If items.Exists(Function(a) TypeOf a Is OutputPlotArtifact AndAlso DirectCast(a, OutputPlotArtifact).Data IsNot Nothing) AndAlso
               source.TypedDetail IsNot Nothing Then
                Dim anova As OneWayAnovaApplicationResult = Nothing, kw As KruskalWallisApplicationResult = Nothing
                Dim descriptive As DescriptiveStatisticsApplicationResult = Nothing
                Dim unpaired As UnpairedTTestApplicationResult = Nothing
                Dim mannWhitney As MannWhitneyApplicationResult = Nothing
                Dim normality As NormalityAnalysisResult = Nothing
                Dim outliers As UnivariateOutliersResult = Nothing
                Dim varianceOrSymmetry As AssumptionAnalysisResult = Nothing
                If source.TypedDetail.TryGet(anova) OrElse source.TypedDetail.TryGet(kw) OrElse source.TypedDetail.TryGet(descriptive) OrElse
                    source.TypedDetail.TryGet(unpaired) OrElse source.TypedDetail.TryGet(mannWhitney) OrElse
                    source.TypedDetail.TryGet(normality) OrElse source.TypedDetail.TryGet(outliers) OrElse
                    source.TypedDetail.TryGet(varianceOrSymmetry) Then Return GroupedPlotTransportPolicy.Project(document)
            End If
            Return document
        End Function
    End Class
