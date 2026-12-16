Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading

''' <summary>Detached numerical input before schema validation. There is no worksheet source.</summary>
Public NotInheritable Class SampleSizeAnalysisInput
    Inherits SpreadsheetAnalysisInput

    Public Sub New(method As SampleSizePlanningMethod, values As IEnumerable(Of SampleSizeScalarValue),
                   Optional effectiveDefaultAlpha As Double? = Nothing, Optional alpha As Double? = Nothing,
                   Optional beta As Double? = Nothing)
        Me.Method = method
        If values IsNot Nothing Then
            ' One extra item lets the compiler diagnose surplus roles without unbounded enumeration.
            Dim count = If([Enum].IsDefined(GetType(SampleSizePlanningMethod), method),
                SampleSizeScalarSchemas.Describe(method).Fields.Count + 1, 0)
            Me.Values = Array.AsReadOnly(values.Take(count).ToArray())
        End If
        Me.EffectiveDefaultAlpha = effectiveDefaultAlpha
        Me.Alpha = alpha
        Me.Beta = beta
    End Sub

    Public ReadOnly Property Method As SampleSizePlanningMethod
    Public ReadOnly Property Values As IReadOnlyList(Of SampleSizeScalarValue)
    Public ReadOnly Property EffectiveDefaultAlpha As Double?
    Public ReadOnly Property Alpha As Double?
    Public ReadOnly Property Beta As Double?
End Class

''' <summary>All statistical selections belong to the scalar request, apart from workbook destination.</summary>
Public NotInheritable Class SampleSizeAnalysisOptions
    Inherits SpreadsheetAnalysisOptions
End Class

''' <summary>Shared compiled path for all scalar sizing variants.</summary>
Public NotInheritable Class SampleSizeWorkflow
    Private Sub New()
    End Sub

    Public Shared Function Compile(input As SampleSizeAnalysisInput) As SampleSizeScalarCompilation
        If input Is Nothing Then
            Return New SampleSizeScalarCompilation(Nothing, {
                SampleSizeScalarRequest.Issue("planning.request", "Supply the scalar planning inputs.", "inputs")})
        End If
        Return SampleSizeScalarRequest.Compile(input.Method, input.Values, input.EffectiveDefaultAlpha, input.Alpha, input.Beta)
    End Function

    Public Shared Function Prepare(input As SampleSizeAnalysisInput, Optional cancellation As CancellationToken = Nothing) As SampleSizeScalarPreparation
        cancellation.ThrowIfCancellationRequested()
        Dim compiled = Compile(input)
        If Not compiled.Success Then Return New SampleSizeScalarPreparation(Nothing, compiled.Validation.Issues)
        Return Prepare(compiled.Request, cancellation)
    End Function

    Public Shared Function Prepare(request As SampleSizeScalarRequest, Optional cancellation As CancellationToken = Nothing) As SampleSizeScalarPreparation
        Dim execution = SampleSizeScalarExecution.Prepare(request, cancellation)
        If Not execution.Success Then Return execution
        Dim expected = request.Schema.ResultFields
        If execution.Data.Fields.Count <> expected.Count Then Return ResultMismatch("result")
        For i = 0 To expected.Count - 1
            Dim field = expected(i)
            Dim actual = execution.Data.Fields(i)
            Dim available = field.RequiresProvidedRole Is Nothing OrElse
                request.Values.Single(Function(value) value.Role = field.RequiresProvidedRole).IsProvided
            Dim expectedKind = If(available, field.Kind, SampleSizeResultFieldKind.Unavailable)
            If actual.Role <> field.Role OrElse actual.Units <> field.Units OrElse
                (actual.Kind <> expectedKind AndAlso Not (field.MayBeUnrepresentable AndAlso actual.Kind = SampleSizeResultFieldKind.Unavailable)) Then
                Return ResultMismatch("result." & field.Role)
            End If
        Next
        Return execution
    End Function

    ''' <summary>Public calculator prerequisites which do not run the numerical method.</summary>
    Public Shared Function ValidateCalculator(request As SampleSizeScalarRequest) As SpreadsheetValidationReport
        Dim issue As SpreadsheetValidationIssue = Nothing
        If request.Alpha < 0.001R OrElse request.Alpha > 0.999R Then
            issue = SampleSizeScalarRequest.Issue("planning.alpha-bounds", "Alpha must be from 0.001 through 0.999 in this calculator.", "alpha")
        ElseIf request.Schema.Description.BetaVisible AndAlso
            (Not request.Beta.HasValue OrElse request.Beta.Value < 0.001R OrElse request.Beta.Value > 0.999R) Then
            issue = SampleSizeScalarRequest.Issue("planning.beta-bounds", "Beta must be from 0.001 through 0.999 in this calculator.", "beta")

        End If
        Return New SpreadsheetValidationReport(If(issue Is Nothing, Array.Empty(Of SpreadsheetValidationIssue)(), {issue}))
    End Function

    Private Shared Function ResultMismatch(path As String) As SampleSizeScalarPreparation
        Return New SampleSizeScalarPreparation(Nothing, {
            SampleSizeScalarRequest.Issue("planning.result-schema", "The owning calculation did not return the declared result fields.", path)})
    End Function
End Class

Friend NotInheritable Class SampleSizeApplicationService
    Private Sub New()
    End Sub

    Friend Shared Function Run(input As SampleSizeAnalysisInput, family As SampleSizeFamily,
                               cancellation As CancellationToken) As SampleSizePreparedResult
        cancellation.ThrowIfCancellationRequested()
        Dim compiled = SampleSizeWorkflow.Compile(input)
        If Not compiled.Success Then Throw New SpreadsheetInputValidationException(compiled.Validation)
        Return Run(compiled.Request, family, cancellation)
    End Function

    Friend Shared Function Run(request As SampleSizeScalarRequest, family As SampleSizeFamily,
                               cancellation As CancellationToken) As SampleSizePreparedResult
        cancellation.ThrowIfCancellationRequested()
        If request Is Nothing OrElse request.Schema.Description.Family <> family Then
            Throw Refuse("planning.family", "The planning variant does not belong to this calculator.", "method")
        End If
        Dim validation = SampleSizeWorkflow.ValidateCalculator(request)
        If validation.HasErrors Then Throw New SpreadsheetInputValidationException(validation)
        Dim prepared = SampleSizeWorkflow.Prepare(request, cancellation)
        If Not prepared.Success Then Throw New SpreadsheetInputValidationException(prepared.Validation)
        Return prepared.Data
    End Function

    Private Shared Function Refuse(code As String, message As String, field As String) As SpreadsheetInputValidationException
        Return New SpreadsheetInputValidationException(New SpreadsheetValidationReport({SampleSizeScalarRequest.Issue(code, message, field)}))
    End Function
End Class
