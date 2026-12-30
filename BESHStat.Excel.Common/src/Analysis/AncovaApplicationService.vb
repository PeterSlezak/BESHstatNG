Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

Public NotInheritable Class AncovaResult
    Friend Sub New(output As OutputDocument, validation As SpreadsheetValidationReport)
        Me.Output = output
        Me.Validation = validation
    End Sub
    Public ReadOnly Property Output As OutputDocument
    Public ReadOnly Property Validation As SpreadsheetValidationReport
End Class

Public NotInheritable Class AncovaApplicationService
    Private Sub New()
    End Sub

    ''' <summary>Validation and execution share admission, design and QR rank decisions.</summary>
    Public Shared Function Evaluate(source As SpreadsheetRangeData, options As AncovaOptions, validateOnly As Boolean,
                                    Optional cancellation As CancellationToken = Nothing) As AncovaResult
        Return Evaluate(source, options, validateOnly, cancellation, AncovaCapacity.DefaultBudget)
    End Function

    Friend Shared Function Evaluate(source As SpreadsheetRangeData, options As AncovaOptions, validateOnly As Boolean,
                                    cancellation As CancellationToken, budget As Long) As AncovaResult
        If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
        cancellation.ThrowIfCancellationRequested()
        Dim input = AncovaInput.Read(source, options, cancellation)
        Dim model As AncovaModel = Nothing
        If Not input.Issues.Any(Function(i) i.Severity = SpreadsheetValidationSeverity.Error) Then
            model = New AncovaModel(input, options, cancellation, budget)
        End If
        Dim validation As New SpreadsheetValidationReport(input.Issues)
        If validation.HasErrors Then Return New AncovaResult(Nothing, validation)
        Return New AncovaResult(New AncovaReport(model, cancellation).Build(validateOnly), validation)
    End Function

    Public Shared Function Run(source As SpreadsheetRangeData, options As AncovaOptions,
                               Optional cancellation As CancellationToken = Nothing) As AncovaResult
        Dim evaluated = Evaluate(source, options, False, cancellation)
        If evaluated.Validation.HasErrors Then Throw New SpreadsheetInputValidationException(evaluated.Validation)
        Return evaluated
    End Function

    Public Shared Function Faults(validation As SpreadsheetValidationReport, Optional reportCulture As String = "en-US") As AnalysisFault()
        Dim language As New AncovaLanguage(reportCulture)
        Return validation.Issues.Where(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Error).
            Select(Function(issue) New AnalysisFault(issue.Code, issue.Message &
                If(issue.WorksheetRow > 0, language.Text(" Worksheet row {0}.", issue.WorksheetRow),
                If(issue.SelectedRow > 0, language.Text(" Selected row {0}.", issue.SelectedRow), "")), issue.FieldPath)).ToArray()
    End Function
End Class
