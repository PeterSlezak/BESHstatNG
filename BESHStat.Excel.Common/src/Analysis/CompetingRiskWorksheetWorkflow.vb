Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

''' <summary>Worksheet options for the two distinct first-event point workflows.</summary>
Public NotInheritable Class CompetingRiskWorksheetOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(firstEvent As CompetingRiskAnalysisOptions, Optional display As IEnumerable(Of SpreadsheetCellValue) = Nothing)
        Me.New(firstEvent, display, False)
    End Sub

    Public Sub New(firstEvent As CompetingRiskAnalysisOptions, display As IEnumerable(Of SpreadsheetCellValue), gray As Boolean)
        Me.FirstEvent = firstEvent
        Me.Gray = gray
        If display IsNot Nothing Then
            Me.Display = Array.AsReadOnly(display.Select(AddressOf SpreadsheetSelectionTransport.CloneCell).ToArray())
        End If
    End Sub

    Public Sub New(model As FineGrayInputOptions, Optional prediction As FineGrayPredictionRequest = Nothing)
        Me.New(model, prediction, 0.95, Nothing, False)
    End Sub

    Public Sub New(model As FineGrayInputOptions, prediction As FineGrayPredictionRequest, confidenceLevel As Double,
                   comparison As FineGrayComparisonColumn, gray As Boolean)
        Me.New(model?.FirstEvent, Nothing, gray)
        IsFineGray = True
        Me.Model = model
        Me.Prediction = prediction
        Me.ConfidenceLevel = confidenceLevel
        Me.Comparison = comparison
    End Sub

    Public ReadOnly Property FirstEvent As CompetingRiskAnalysisOptions
    Public ReadOnly Property IsFineGray As Boolean
    Public ReadOnly Property Display As IReadOnlyList(Of SpreadsheetCellValue)
    Public ReadOnly Property Model As FineGrayInputOptions
    Public ReadOnly Property Prediction As FineGrayPredictionRequest
    Public ReadOnly Property ConfidenceLevel As Double
    Public ReadOnly Property Gray As Boolean
    Public ReadOnly Property Comparison As FineGrayComparisonColumn

    Public Shared Function Defaults(fineGray As Boolean) As CompetingRiskWorksheetOptions
        If fineGray Then Return New CompetingRiskWorksheetOptions(DirectCast(Nothing, FineGrayInputOptions))
        Return New CompetingRiskWorksheetOptions(DirectCast(Nothing, CompetingRiskAnalysisOptions))
    End Function
End Class

Public NotInheritable Class CompetingRiskWorksheetWorkflow
    Private Sub New()
    End Sub

    Friend Shared Function RunAalenJohansenRanges(input As SpreadsheetRangeSetData, options As CompetingRiskWorksheetOptions,
                                                  cancellation As CancellationToken) As OutputDocument
        CheckOptions(options, False)
        Return RunAalenJohansen(Require(CompetingRiskPreparation.Prepare(input, options.FirstEvent, cancellation:=cancellation)),
                                options, cancellation)
    End Function

    Friend Shared Function RunFineGrayRanges(input As SpreadsheetRangeSetData, options As CompetingRiskWorksheetOptions,
                                             cancellation As CancellationToken) As OutputDocument
        CheckOptions(options, True)
        Return RunFineGray(Require(FineGrayPreparation.Prepare(input, options.Model, cancellation:=cancellation)), options, cancellation)
    End Function

    Friend Shared Function RunAalenJohansen(input As PreparedCompetingRiskInput, options As CompetingRiskWorksheetOptions,
                                           cancellation As CancellationToken) As OutputDocument
        CheckOptions(options, False)
        If Not Object.ReferenceEquals(input.Options, options.FirstEvent) Then Throw New ArgumentException("Revalidate the selected AJ training options.")
        Return CompetingRiskApplicationService.Run(input, options.Display, options.Gray, False, cancellation).Output
    End Function

    Friend Shared Function RunFineGray(input As PreparedFineGrayInput, options As CompetingRiskWorksheetOptions,
                                      cancellation As CancellationToken) As OutputDocument
        CheckOptions(options, True)
        If Not Object.ReferenceEquals(input.Options, options.Model) Then Throw New ArgumentException("Revalidate the selected Fine–Gray training options.")
        Dim model = FineGrayApplicationService.Fit(input, cancellation:=cancellation)
        Return FineGrayApplicationService.Project(model, options.Prediction, options.ConfidenceLevel, options.Comparison, options.Gray,
            False, False, cancellation).Output
    End Function

    ''' <summary>Project complete observed worksheet geometry from the analysis already used for the audit tables.</summary>
    Public Shared Function ProjectAalenJohansen(result As CompetingRiskAnalysisResult, cancellation As CancellationToken) As OutputDocument
        If result Is Nothing Then Throw New ArgumentNullException(NameOf(result))
        Dim plot = CompetingRiskChartProjection.Observed(CompetingRiskChartProjection.AalenJohansenId,
            result.Groups, result.DisplayCauseIndices, result.Input.Options, cancellation)
        Return New OutputDocument(result.Output.Artifacts.Append(plot))
    End Function

    ''' <summary>Prepare worksheet charts and reporting tables using the same fitted model and coding.</summary>
    Public Shared Function ProjectFineGray(model As FineGrayFittedModel, options As CompetingRiskWorksheetOptions,
                                           observedCif As Boolean, predictedCif As Boolean,
                                           cancellation As CancellationToken) As OutputDocument
        CheckOptions(options, True)
        Return FineGrayApplicationService.ProjectWorksheet(model, options.Prediction, options.ConfidenceLevel,
            options.Comparison, options.Gray, observedCif, predictedCif, cancellation)
    End Function

    ' Shared by the UI and worker. Number parsing accepts exact integers only.
    Public Shared Function StatusCode(text As String, numeric As Boolean) As SpreadsheetCellValue
        If Not numeric Then Return SpreadsheetCellValue.TextCell(If(text, String.Empty))
        Dim number As Long
        If Not Long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, number) OrElse
            number < -9007199254740991L OrElse number > 9007199254740991L Then
            Throw New ArgumentException("Enter an exact integer status code.")
        End If
        Return SpreadsheetCellValue.NumberCell(CDbl(number))
    End Function

    ''' <summary>Profile rectangle with a leading text identity column and training headers.</summary>
    Public Shared Function Prediction(source As SpreadsheetRangeData, Optional horizons As IEnumerable(Of Double) = Nothing) As FineGrayPredictionRequest
        Return Prediction(source, horizons, False)
    End Function

    Public Shared Function Prediction(source As SpreadsheetRangeData, horizons As IEnumerable(Of Double),
                                      allowRepeatedLabels As Boolean) As FineGrayPredictionRequest
        If source Is Nothing Then Return Nothing
        If source.RowCount < 2 OrElse source.RowCount > RegressionPredictionRequest.MaximumRows + 1 OrElse
            source.ColumnCount < 2 OrElse CLng(source.RowCount) * source.ColumnCount > 8705 OrElse
            source.Rows Is Nothing OrElse source.Rows.Count <> source.RowCount OrElse
            source.Rows.Any(Function(row) row Is Nothing OrElse row.Count <> source.ColumnCount) Then
            Throw New ArgumentException("Select a profile ID column, predictor headers and one or more complete profile rows.")
        End If
        If source.Rows.Skip(1).Any(Function(row) row(0) Is Nothing OrElse row(0).Kind <> SpreadsheetCellKind.Text) Then
            Throw New ArgumentException("Profile IDs must be nonblank text.")
        End If
        Dim detached = SpreadsheetSelectionTransport.Copy(source)
        detached.ColumnCount -= 1
        If detached.StartColumn > 0 Then
            detached.StartColumn += 1
            Dim start = SpreadsheetRangeAddress.ColumnLetters(detached.StartColumn)
            Dim last = SpreadsheetRangeAddress.ColumnLetters(detached.StartColumn + detached.ColumnCount - 1)
            detached.Address = start & detached.StartRow & ":" & last & (detached.StartRow + detached.RowCount - 1)
        End If
        For Each row In detached.Rows
            row.RemoveAt(0)
        Next
        Return New FineGrayPredictionRequest(New RegressionPredictionRequest(detached),
            source.Rows.Skip(1).Select(Function(row) row(0).TextValue), horizons, allowRepeatedLabels)
    End Function

    Private Shared Sub CheckOptions(options As CompetingRiskWorksheetOptions, fineGray As Boolean)
        If options Is Nothing OrElse options.IsFineGray <> fineGray OrElse options.FirstEvent Is Nothing OrElse
            (fineGray AndAlso options.Model Is Nothing) Then Throw New ArgumentException("Supply options for the selected competing-risk method.")
    End Sub

    Private Shared Function Require(Of T As SpreadsheetAnalysisInput)(parsed As SpreadsheetTypedParseResult(Of T)) As T
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return parsed.Data
    End Function
End Class
