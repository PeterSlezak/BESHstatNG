Option Explicit On
Option Strict On

Imports System.Globalization
Imports System.Threading



    ''' <summary>
    ''' Stable host-neutral application facade. The legacy enum-based request remains
    ''' binary/source compatible, but execution is now delegated to typed registrations.
    ''' New callers may dispatch directly by the stable analysis ID.
    ''' </summary>
    Public NotInheritable Class SharedAnalysisApplicationService

        Private Sub New()
        End Sub

        ''' <summary>Compatibility entry point used by the Windows Excel-DNA host.</summary>
        Public Shared Function Run(request As SpreadsheetAnalysisRequest) As SpreadsheetAnalysisResult
            If request Is Nothing Then Throw New ArgumentNullException(NameOf(request))
            If request.Input Is Nothing Then Throw New ArgumentException("The analysis request has no input.", NameOf(request))

            Dim descriptor As IAnalysisDescriptor = Nothing
            If Not AnalysisCatalog.TryGetByLegacyKind(request.AnalysisKind, descriptor) Then
                Throw New NotSupportedException(
                    "The shared Excel application layer does not support analysis kind " &
                    CInt(request.AnalysisKind).ToString(CultureInfo.InvariantCulture) & ".")
            End If
            Return AnalysisHandlerRegistry.Run(descriptor.Id, request.Input, request.Options)
        End Function

        ''' <summary>Stable-ID entry point for new Excel/Office consumers.</summary>
        Public Shared Function Run(analysisId As String,
                                   input As SpreadsheetAnalysisInput,
                                   Optional options As SpreadsheetAnalysisOptions = Nothing) As SpreadsheetAnalysisResult
            Return AnalysisHandlerRegistry.Run(analysisId, input, options)
        End Function

        ''' <summary>
        ''' Opt-in host-facing document API: known validation/unsupported/computation failures
        ''' become stable fault codes. Legacy Run overloads still throw as before.
        ''' Does not catch unexpected programming errors such as NullReferenceException.
        ''' </summary>
        Public Shared Function RunDocument(analysisId As String,
                                           input As SpreadsheetAnalysisInput,
                                           Optional options As SpreadsheetAnalysisOptions = Nothing) As AnalysisResultDocument
            Return RunDocument(analysisId, input, options, CancellationToken.None)
        End Function

        Public Shared Function RunDocument(analysisId As String, input As SpreadsheetAnalysisInput,
                                           options As SpreadsheetAnalysisOptions, cancellation As CancellationToken) As AnalysisResultDocument
            Return RunDocument(analysisId, input, options, cancellation, Nothing)
        End Function

        ''' <summary>Reports increasing completed fit work for handlers that support progress.</summary>
        Public Shared Function RunDocument(analysisId As String, input As SpreadsheetAnalysisInput,
                                           options As SpreadsheetAnalysisOptions, cancellation As CancellationToken,
                                           fitProgress As Action(Of Integer)) As AnalysisResultDocument
            Dim safeId As String = If(String.IsNullOrWhiteSpace(analysisId), "analysis.unknown", analysisId)
            Try
                Return AnalysisHandlerRegistry.Run(analysisId, input, options, cancellation, fitProgress).Document
            Catch ex As NotSupportedException
                Return AnalysisResultDocument.Failure(safeId,
                    New AnalysisFault(AnalysisFaultCodes.UnsupportedAnalysis, "The requested analysis is not supported.", "analysisId"))
            Catch ex As SpreadsheetInputValidationException When ex.Report.RelatedFaults.Count > 0
                Dim fault = ex.Report.Issues(0)
                Return New AnalysisResultDocument(safeId, {}, {}, Nothing, faults:={New AnalysisFault(fault.Code, fault.Message, fault.FieldPath)}.Concat(ex.Report.RelatedFaults))
            Catch ex As SpreadsheetInputValidationException When analysisId = AnalysisIds.Ancova AndAlso ex.Report.HasErrors
                Return New AnalysisResultDocument(analysisId, {}, {}, Nothing, faults:=AncovaApplicationService.Faults(ex.Report))
            Catch ex As SpreadsheetInputValidationException When (analysisId = AnalysisIds.ControlCharts OrElse
                analysisId = AnalysisIds.MultivariateControlCharts OrElse analysisId = AnalysisIds.PropensityScoreMatching) AndAlso ex.Report.HasErrors
                Return New AnalysisResultDocument(analysisId, {}, {}, Nothing, faults:=ex.Report.Issues.
                    Where(Function(issue) issue.Severity = SpreadsheetValidationSeverity.[Error]).
                    Select(Function(issue) ProcessOrMatchingFault(issue, TryCast(options, PsmAnalysisOptions))))
            Catch ex As SpreadsheetInputValidationException When (analysisId = AnalysisIds.DiscriminantAnalysis OrElse
                analysisId = AnalysisIds.SankeyPlot OrElse analysisId = AnalysisIds.PolarPlot) AndAlso ex.Report.HasErrors
                Dim issue = ex.Report.Issues.First(Function(item) item.Severity = SpreadsheetValidationSeverity.[Error])
                Return AnalysisResultDocument.Failure(safeId, New AnalysisFault(issue.Code, issue.Message, issue.FieldPath))
            Catch ex As SpreadsheetInputValidationException When (analysisId = AnalysisIds.NegativeBinomial2 OrElse
                    analysisId = AnalysisIds.BinomialGlm OrElse analysisId = AnalysisIds.GammaGlm OrElse analysisId = AnalysisIds.ZeroInflatedPoisson OrElse
                    analysisId = AnalysisIds.KaplanMeier OrElse analysisId = AnalysisIds.SurvivalLogRank OrElse
                    analysisId = AnalysisIds.CoxPh OrElse analysisId = AnalysisIds.Mmrm OrElse analysisId = AnalysisIds.Lmm OrElse
                    analysisId = AnalysisIds.AalenJohansen OrElse analysisId = AnalysisIds.FineGray OrElse
                    analysisId = AnalysisIds.Pca OrElse analysisId = AnalysisIds.Pcoa OrElse analysisId = AnalysisIds.FactorAnalysis OrElse analysisId = AnalysisIds.Hotelling OrElse
                    analysisId = AnalysisIds.CorrespondenceAnalysis OrElse analysisId = AnalysisIds.MultipleCorrespondenceAnalysis OrElse
                    analysisId = AnalysisIds.KMeans OrElse analysisId = AnalysisIds.HierarchicalClustering) AndAlso ex.Report.HasErrors
                Dim issue = ex.Report.Issues.First(Function(item) item.Severity = SpreadsheetValidationSeverity.[Error])
                Dim message = issue.Message
                If issue.WorksheetRow > 0 Then
                    message &= " Worksheet row " & issue.WorksheetRow.ToString(CultureInfo.InvariantCulture) & "."
                ElseIf issue.SelectedRow > 0 Then
                    message &= " Selected row " & issue.SelectedRow.ToString(CultureInfo.InvariantCulture) & "."
                End If
                Return AnalysisResultDocument.Failure(safeId, New AnalysisFault(issue.Code, message, issue.FieldPath))
            Catch ex As SpreadsheetInputValidationException When (TypeOf input Is SampleSizeAnalysisInput OrElse
                    TypeOf input Is SampleSizeScalarRequest OrElse analysisId = AnalysisIds.LinearModel OrElse
                    analysisId = AnalysisIds.PoissonLog OrElse analysisId = AnalysisIds.GaussianIdentity OrElse analysisId = AnalysisIds.Gee OrElse
                    analysisId = AnalysisIds.OrdinalLogit OrElse analysisId = AnalysisIds.MultinomialLogit) AndAlso ex.Report.Issues.Count > 0
                Dim issue = ex.Report.Issues(0)
                Return AnalysisResultDocument.Failure(safeId, New AnalysisFault(issue.Code, issue.Message, issue.FieldPath))
            Catch ex As ArgumentException When analysisId = AnalysisIds.Deming OrElse analysisId = AnalysisIds.BlandAltman OrElse
                analysisId = AnalysisIds.Kappa OrElse analysisId = AnalysisIds.LinConcordance OrElse
                analysisId = AnalysisIds.TheilSenSimpleRegression OrElse analysisId = AnalysisIds.KendallRankCorrelation OrElse
                analysisId = AnalysisIds.LinearModel OrElse analysisId = AnalysisIds.PoissonLog OrElse
                analysisId = AnalysisIds.AalenJohansen OrElse analysisId = AnalysisIds.FineGray OrElse
                analysisId = AnalysisIds.Pca OrElse analysisId = AnalysisIds.Hotelling
                Return AnalysisResultDocument.Failure(safeId,
                    New AnalysisFault(AnalysisFaultCodes.InvalidRequest, ex.Message, "request"))
            Catch ex As ArgumentException
                Return AnalysisResultDocument.Failure(safeId,
                    New AnalysisFault(AnalysisFaultCodes.InvalidRequest, "The analysis request contains invalid inputs or options.", "request"))
            Catch ex As InvalidOperationException
                Return AnalysisResultDocument.Failure(safeId,
                    New AnalysisFault(AnalysisFaultCodes.ExecutionFailed, "The analysis could not complete.", "execution"))
            End Try
        End Function

        Private Shared Function ProcessOrMatchingFault(issue As SpreadsheetValidationIssue,
                                                       matching As PsmAnalysisOptions) As AnalysisFault
            Dim message = issue.Message
            If matching IsNot Nothing AndAlso issue.WorksheetRow > 0 Then
                message &= " " & matching.Text("Row / column", "Riadok / stĺpec") & " " &
                    issue.WorksheetRow.ToString(CultureInfo.InvariantCulture) & "/" &
                    issue.WorksheetColumn.ToString(CultureInfo.InvariantCulture) & "."
            End If
            Return New AnalysisFault(issue.Code, message, issue.FieldPath)
        End Function
    End Class
