Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Multivariate

Public NotInheritable Class FactorAnalysisResult
    Friend Sub New(fit As FactorAnalysis, input As FactorInputValidation, projection As MultivariateFactorProjection, output As OutputDocument)
        Me.Fit = fit
        Me.Input = input
        Me.Projection = projection
        Me.Output = output
    End Sub

    Public ReadOnly Property Fit As FactorAnalysis
    Public ReadOnly Property Input As FactorInputValidation
    Public ReadOnly Property Projection As MultivariateFactorProjection
    Public ReadOnly Property Output As OutputDocument
    Public ReadOnly Property Validation As SpreadsheetValidationReport
        Get
            Return Input.Validation
        End Get
    End Property
End Class

Public NotInheritable Class FactorApplicationService
    Public Const MaximumVariables As Integer = 128
    Public Const MaximumAdmittedPositions As Integer = 250000
    Public Const MaximumReportPositions As Integer = 450000

    Private Sub New()
    End Sub

    Public Shared Function Run(input As SpreadsheetRangeData, options As FactorInputAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As FactorAnalysisResult
        cancellation.ThrowIfCancellationRequested()
        If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
        Dim selected As New FactorInputAnalysisOptions With {
            .Header = options.Header, .Variables = options.Variables?.ToArray(), .Model = options.Model.Copy(),
            .RequestedRows = options.RequestedRows, .RequestedColumns = options.RequestedColumns}
        Dim requestedVariables = If(selected.Variables?.Length, If(input?.ColumnCount, 0))
        If requestedVariables > MaximumVariables AndAlso selected.Model.Extraction <> FactorAnalysisExtractionMethod.GeneralizedLeastSquares Then
            Throw Refusal("CapacityVariables", "Factor fitting in Office supports at most 128 selected variables.", "variables")
        End If
        If input IsNot Nothing AndAlso CLng(input.Rows.Count) * input.ColumnCount > MaximumAdmittedPositions Then
            Throw Refusal("CapacityInput", "The admitted rectangle exceeds the factor fitting capacity of 250,000 positions.", "range")
        End If
        Dim prepared = FactorInputApplicationService.ValidateForFit(input, selected, cancellation)
        If prepared.Validation.HasErrors Then Throw New SpreadsheetInputValidationException(prepared.Validation)
        Dim requestedRows = If(selected.RequestedRows = 0, prepared.SourceRows, selected.RequestedRows)
        Dim requestedColumns = If(selected.RequestedColumns = 0, prepared.SourceColumns, selected.RequestedColumns)
        If requestedRows < prepared.SourceRows OrElse requestedColumns <> prepared.SourceColumns Then
            Throw Refusal("Range", "The admitted rows do not match a complete worksheet prefix.", "range")
        End If

        Dim request = prepared.Request
        Dim fit As New FactorAnalysis
        fit.dataInputs(prepared.CopyRetainedData(), request.Input.SourceRowIds, request.Input.VariableNames)
        request.Configure(fit)
        Try
            fit.CalculatePortable(cancellation,
                Sub(factors) CheckReportCapacity(prepared, factors, selected.Model.Scores <> FactorAnalysisScoreMethod.None))
        Catch ex As SpreadsheetInputValidationException
            Throw
        Catch ex As FactorRetentionRankException
            Throw Refusal("RetentionRank", ex.Message, "retentionValue")
        Catch ex As FactorVarianceRetentionException
            Throw Refusal("VarianceSpectrum", ex.Message, "retentionValue")
        Catch ex As FactorWorkingRankException
            Throw Refusal("WorkingRankUnresolved", ex.Message, "data")
        Catch ex As FactorSpectrumException
            Dim reason = If(ex.Reason = FactorSpectrumFailure.InsufficientPositiveRank, "PositiveRank", "SpectrumUnresolved")
            Throw Refusal(reason, ex.Message, "data")
        Catch ex As FactorRotationDomainException
            Throw Refusal("RotationUnresolved", ex.Message, "rotation")
        Catch ex As FactorSmcDomainException
            Throw Refusal("SmcUnresolved", ex.Message, "data")
        Catch ex As ImageDomainExceptionV1
            Throw Refusal("Fit", "Image factoring requires a certified inverse and a supported image covariance.", "data")
        Catch ex As ArgumentException
            Throw Refusal("Fit", ex.Message, "data")
        Catch ex As ArithmeticException
            Throw Refusal("Fit", "The factor model could not be represented at the working numerical scale.", "data")
        Catch ex As ApplicationException
            ' Some legacy matrix exceptions carry formatted cell values. Retain the
            ' refusal without forwarding those details to a host or diagnostic log.
            Throw Refusal("Fit", "The factor model could not be resolved for the selected data and settings.", "data")
        End Try
        cancellation.ThrowIfCancellationRequested()
        Dim projection = MultivariateFactorProjectionPolicy.Project(request, fit)
        Dim report = FactorReport.Create(fit, prepared, projection, requestedRows, requestedColumns, cancellation)
        Return New FactorAnalysisResult(fit, prepared, projection, report)
    End Function

    Private Shared Sub CheckReportCapacity(input As FactorInputValidation, factors As Integer, scores As Boolean)
        Dim variables = CLng(input.SelectedColumns.Count)
        Dim sourceRows = CLng(input.SourceRows) - If(input.HasHeader, 1, 0)
        ' Reserve for the complete original Data and mapping, all fitted tables,
        ' plus both coefficient and observation tables when scoring was requested.
        Dim positions = (sourceRows + 2) * (variables + 3) + 5 * (variables + 2) * (variables + 1) +
            (variables + 2) * (4 * factors + 19L) + 2L * (factors + 2) * (factors + 1) + 256
        If scores Then positions += (input.RetainedRows.Count + variables + 4L) * (factors + 1)
        If positions > MaximumReportPositions Then
            Throw Refusal("CapacityReport", "The complete factor report exceeds the 450,000-position preparation capacity.", "data")
        End If
    End Sub

    Private Shared Function Refusal(code As String, message As String, field As String) As SpreadsheetInputValidationException
        Return New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
            New SpreadsheetValidationIssue("FactorIssue" & code, SpreadsheetValidationSeverity.Error, message, field)}))
    End Function
End Class
