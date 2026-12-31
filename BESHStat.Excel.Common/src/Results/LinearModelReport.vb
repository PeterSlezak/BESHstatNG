Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

Friend NotInheritable Class LinearModelReport
    Private Sub New()
    End Sub

    Friend Shared Function Prepare(input As PreparedLinearModelInput, options As LinearModelAnalysisOptions,
                                   report As LinearBinomialReport, Optional fittedModel As LinearModel = Nothing,
                                   Optional prediction As RegressionPredictionRows = Nothing,
                                   Optional weightFit As LinearModelWeightFit = Nothing) As LinearModelAnalysisResult
        Dim tables = report.Document.Tables.Select(Function(table) table.Model).ToList()
        Dim warnings As New List(Of AnalysisWarning)
        Dim issues As New List(Of String)
        Dim overall = tables(2)
        Dim overallRow = overall.TitleRows + overall.HeaderTopRows
        Dim sse = CDbl(overall.Values(overallRow + 1, 1))
        Dim total = CDbl(overall.Values(overallRow + 2, 1))
        Dim effectivelyExact = sse = 0 OrElse (total > 0 AndAlso sse / total < 2.0E-28R)
        Dim constantResponse = total = 0
        If Not LinearModelApplicationService.Finite(sse) OrElse Not LinearModelApplicationService.Finite(total) Then
            issues.Add("linear-model.fit-scale")
        End If
        If effectivelyExact OrElse constantResponse Then
            warnings.Add(New AnalysisWarning("linear-model.zero-variation",
                "The full-model residual variation or total variation is zero at working precision. Undefined inference is blank."))
        End If
        Dim coef = tables(0)
        For row As Integer = coef.TitleRows + coef.HeaderTopRows To coef.RowCount - coef.FooterRows - 1
            If Not IsFiniteNumber(coef.Values(row, 1)) OrElse (options.CoefficientCovariance = LinearModelCovariance.ModelBased AndAlso
                Not effectivelyExact AndAlso Not IsFiniteNumber(coef.Values(row, 2))) Then
                issues.Add("linear-model.coefficient-precision")
            End If
            If effectivelyExact Then
                For col As Integer = 2 To 6
                    coef.Values(row, col) = Nothing
                Next
            End If
        Next
        Dim fit = tables(1)
        Dim firstFit = fit.TitleRows + fit.HeaderTopRows
        If constantResponse Then
            fit.Values(firstFit + 4, 1) = Nothing
            fit.Values(firstFit + 5, 1) = Nothing
        End If
        If effectivelyExact Then
            For index As Integer = 7 To 9
                fit.Values(firstFit + index, 1) = Nothing
            Next
        End If
        Dim numeratorDf = CDbl(overall.Values(overallRow, 2))
        GuardF(overall.Values, overallRow, 4, 5, numeratorDf, effectivelyExact, issues)
        fit.Values(firstFit + 6, 1) = overall.Values(overallRow, 4)
        fit.Values(firstFit + 6, 3) = overall.Values(overallRow, 5)
        Dim anova = tables(3)
        For row As Integer = anova.TitleRows + anova.HeaderTopRows To anova.RowCount - anova.FooterRows - 2
            If Not IsFiniteNumber(anova.Values(row, 1)) OrElse Not IsFiniteNumber(anova.Values(row, 2)) OrElse
                CDbl(anova.Values(row, 2)) < 0 Then
                For col As Integer = 1 To 5
                    anova.Values(row, col) = Nothing
                Next
                issues.Add("linear-model.term-nonestimable")
                Continue For
            End If
            GuardF(anova.Values, row, 4, 5, CDbl(anova.Values(row, 1)), effectivelyExact, issues)
        Next
        If effectivelyExact Then
            Dim vif = tables(4)
            For row As Integer = vif.TitleRows + vif.HeaderTopRows To vif.RowCount - vif.FooterRows - 1
                If vif.ColumnCount > 2 Then vif.Values(row, 2) = Nothing
            Next
        End If
        Dim safeResiduals As ResultTableOutputModel = Nothing
        If options.Residuals OrElse options.Diagnostics.Plots Then
            safeResiduals = ResidualTable(input, report.Rows.Residuals, effectivelyExact, issues, warnings)
            If options.Residuals Then tables.Add(safeResiduals)
        End If
        If input.Omissions.Count > 0 Then
            warnings.Add(New AnalysisWarning("linear-model.omitted-rows",
                "Incomplete observations were excluded using the same model fields for all outputs. The omissions table lists their worksheet rows."))
            Dim values(input.Omissions.Count, 1) As Object
            values(0, 0) = "Omitted worksheet row"
            values(0, 1) = "Reason"
            For i As Integer = 0 To input.Omissions.Count - 1
                Dim omission = input.Omissions(i)
                values(i + 1, 0) = RowId(omission.Row)
                values(i + 1, 1) = omission.Reason
            Next
            tables.Add(New ResultTableOutputModel(values, headerTopRows:=1, headerLeftColumns:=1))
        End If
        For Each table In tables
            For row As Integer = 0 To table.RowCount - 1
                For col As Integer = 0 To table.ColumnCount - 1
                    If TypeOf table.Values(row, col) Is Double AndAlso Not IsFiniteNumber(table.Values(row, col)) Then
                        table.Values(row, col) = Nothing
                    End If
                Next
            Next
        Next
        Dim reason As String = Nothing
        For Each issue In issues.Distinct(StringComparer.Ordinal)
            Select Case issue
                Case "linear-model.f-test-unavailable"
                    reason = "An eligible F test returned an invalid statistic or probability. The affected cells are blank and worksheet output is held."
                Case "linear-model.term-nonestimable"
                    reason = "A term comparison is not estimable at the available precision. The affected term is blank and worksheet output is held."
                Case "linear-model.diagnostic-precision"
                    reason = "The residual diagnostics failed a leverage or finite-value check. Affected diagnostics are blank and worksheet output is held."
                Case "linear-model.fit-scale"
                    reason = "Fit sums of squares exceed finite numeric precision. Rescale the response or weights and validate again."
                Case Else
                    reason = "The shared LM coefficient fit returned unavailable estimates or standard errors. Worksheet output is held."
            End Select
            warnings.Add(New AnalysisWarning(issue, reason))
        Next
        Dim plots As IReadOnlyList(Of OutputPlotArtifact) = Nothing
        Dim supplementary As List(Of OutputTableArtifact) = tables.Select(Function(table, index) New OutputTableArtifact("lm-" & index, table)).ToList()
        Dim observationWeights As New LinearModelObservationWeights(weightFit, fittedModel, report.Rows.RowIds,
            input.Model.LinearDesign.Weights)
        If weightFit IsNot Nothing Then
            supplementary.Add(New OutputTableArtifact("table-linear-model-weighting",
                LinearModelWeightReport.Summary(weightFit, fittedModel, input.WeightName, input.Model.IncludesIntercept, input.Omissions.Count).ToOutputModel()))
            Dim auxiliary = LinearModelWeightReport.Auxiliary(weightFit)
            If auxiliary IsNot Nothing Then supplementary.Add(New OutputTableArtifact("table-linear-model-auxiliary", auxiliary.ToOutputModel()))
            If fittedModel.RobustInferenceDiagnostic IsNot Nothing Then
                warnings.Add(New AnalysisWarning("linear-model.robust-unavailable", fittedModel.RobustInferenceDiagnostic))
            End If
        End If
        If options.OutputObservationWeights Then supplementary.Add(observationWeights.ToTable())
        If options.Diagnostics.Requested Then
            Dim captured As New RegressionDiagnosticOutput(input.Model, report.Rows.RowIds)
            captured.AddNumbers(RegressionDiagnosticOutput.ObservedHeader, input.Model.Response)
            captured.AddFitted(report.Rows.Fitted)
            captured.AddMatrixColumn(RegressionDiagnosticOutput.ResidualHeader, safeResiduals?.Values, 3, 1)
            captured.AddMatrixColumn(RegressionDiagnosticOutput.LeverageHeader, safeResiduals?.Values, 4, 1)
            captured.AddMatrixColumn(RegressionDiagnosticOutput.InfluenceHeader, safeResiduals?.Values, 6, 1)
            If weightFit Is Nothing Then
                captured.AddNumbers("Prior weight", input.Model.LinearDesign.Weights)
            ElseIf weightFit.Method <> LinearModelWeightMethod.Ordinary Then
                If options.Diagnostics.Plots Then captured.AddNumbers(RegressionDiagnosticOutput.WeightedResidualHeader, fittedModel.WeightedResiduals())
            End If
            captured.AddTo(supplementary, warnings, options.Diagnostics, "Linear model", False, plots, reason, useWorksheetStaging:=True)
        End If
        If prediction IsNot Nothing AndAlso reason Is Nothing Then prediction.Append(supplementary, warnings, prediction.Linear(fittedModel), reason)
        Dim additional = supplementary.Skip(tables.Count).ToArray()
        tables.AddRange(additional.Select(Function(table) table.Model))
        Return New LinearModelAnalysisResult(input, options,
            tables.Select(Function(table, index) New AnalysisTableArtifact(index, table)).ToList(), warnings, reason, plots,
            Array.AsReadOnly(additional.Select(Function(table) table.Id).ToArray()), observationWeights)
    End Function

    Private Shared Sub GuardF(values As Object(,), row As Integer, fColumn As Integer, pColumn As Integer,
                              numeratorDf As Double, exact As Boolean, issues As List(Of String))
        If exact OrElse numeratorDf = 0 Then
            values(row, fColumn) = Nothing
            values(row, pColumn) = Nothing
            Return
        End If
        If TypeOf values(row, fColumn) Is Double AndAlso IsFiniteNumber(values(row, pColumn)) Then
            Dim statistic = CDbl(values(row, fColumn))
            Dim probability = CDbl(values(row, pColumn))
            If statistic >= 0 AndAlso probability >= 0 AndAlso probability <= 1 AndAlso
                (Not Double.IsPositiveInfinity(statistic) OrElse probability = 0) Then Return
        End If
        values(row, fColumn) = Nothing
        values(row, pColumn) = Nothing
        issues.Add("linear-model.f-test-unavailable")
    End Sub

    Private Shared Function ResidualTable(input As PreparedLinearModelInput, native As Object(,), exact As Boolean,
                                          issues As List(Of String), warnings As List(Of AnalysisWarning)) As ResultTableOutputModel
        Dim model = input.Model
        Dim count = model.ObservationCount
        Dim values(count, 7) As Object
        values(0, 0) = "Worksheet row"
        values(0, 1) = "Observed " & model.ResponseName
        For j As Integer = 0 To 5
            values(0, j + 2) = native(0, j)
        Next
        Dim response = model.Response
        Dim hatTotal As Double = 0
        Dim valid As Boolean = True
        Dim leaveOneOutUnavailable As Boolean = False
        For i As Integer = 0 To count - 1
            values(i + 1, 0) = RowId(model.SourceRows(i))
            values(i + 1, 1) = response(i)
            For j As Integer = 0 To 5
                values(i + 1, j + 2) = native(i + 1, j)
            Next
            If Not IsFiniteNumber(values(i + 1, 2)) OrElse Not IsFiniteNumber(values(i + 1, 3)) Then
                valid = False
                values(i + 1, 2) = Nothing
                values(i + 1, 3) = Nothing
            End If
            Dim leverage = native(i + 1, 2)
            If IsFiniteNumber(leverage) Then
                Dim hat = CDbl(leverage)
                valid = valid AndAlso hat >= 0.0R AndAlso hat <= 1.0R
                hatTotal += hat
                leaveOneOutUnavailable = leaveOneOutUnavailable OrElse Not IsFiniteNumber(native(i + 1, 5))
            Else
                valid = False
            End If
            If exact Then
                values(i + 1, 5) = Nothing
                values(i + 1, 6) = Nothing
            End If
        Next
        If Not valid OrElse Math.Abs(hatTotal - model.MatrixRank) > 0.0000000001R * model.MatrixRank Then
            issues.Add("linear-model.diagnostic-precision")
            valid = False
        End If
        If Not valid Then
            For i As Integer = 1 To count
                For j As Integer = 4 To 7
                    values(i, j) = Nothing
                Next
            Next
        ElseIf leaveOneOutUnavailable Then
            warnings.Add(New AnalysisWarning("linear-model.leave-one-out-unavailable",
                "Some deleted residuals and dependent influence measures are unavailable at unit leverage or at the available numeric scale."))
        End If
        Return New ResultTableOutputModel(values, headerTopRows:=1, headerLeftColumns:=1)
    End Function

    Private Shared Function IsFiniteNumber(value As Object) As Boolean
        Return TypeOf value Is Integer OrElse (TypeOf value Is Double AndAlso LinearModelApplicationService.Finite(CDbl(value)))
    End Function

    Private Shared Function RowId(row As SpreadsheetModelSourceRow) As Integer
        Return If(row.WorksheetRow > 0, row.WorksheetRow, row.SelectedRow)
    End Function
End Class
