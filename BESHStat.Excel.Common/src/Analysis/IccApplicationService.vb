Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Agreement

Public NotInheritable Class IccAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional choice As IccEstimatorChoice = IccEstimatorChoice.OneOne,
                   Optional alpha As Double = 0.05R, Optional repeatability As Boolean = True)
        If choice < IccEstimatorChoice.OneOne OrElse choice > IccEstimatorChoice.ThreeAverage Then
            Throw New ArgumentOutOfRangeException(NameOf(choice), "Choose one of the six ICC estimators.")
        End If
        If Not (alpha >= 0.001R AndAlso alpha <= 0.999R) Then
            Throw New ArgumentOutOfRangeException(NameOf(alpha), "Alpha must be between 0.001 and 0.999.")
        End If
        Me.Choice = choice
        Me.Alpha = alpha
        Me.Repeatability = repeatability
    End Sub

    Public ReadOnly Property Choice As IccEstimatorChoice
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property Repeatability As Boolean

    Friend ReadOnly Property OneWay As Boolean
        Get
            Return Choice = IccEstimatorChoice.OneOne OrElse Choice = IccEstimatorChoice.OneAverage
        End Get
    End Property

    Friend Function CoefficientIntent() As IccRequestIntent
        Return New IccRequestIntent(Choice = IccEstimatorChoice.OneOne, Choice = IccEstimatorChoice.OneAverage,
                                    Choice = IccEstimatorChoice.TwoOne, Choice = IccEstimatorChoice.TwoAverage,
                                    Choice = IccEstimatorChoice.ThreeOne, Choice = IccEstimatorChoice.ThreeAverage,
                                    Alpha, repeatability:=False)
    End Function
End Class

''' <summary>A point or interval can be unavailable independently within the selected design.</summary>
Public NotInheritable Class IccInference
    Friend Sub New(estimate As Double?, lower As Double?, upper As Double?, reason As String)
        Me.Estimate = estimate
        Me.Lower = lower
        Me.Upper = upper
        Me.Reason = reason
    End Sub

    Public ReadOnly Property Estimate As Double?
    Public ReadOnly Property Lower As Double?
    Public ReadOnly Property Upper As Double?
    Public ReadOnly Property Reason As String
End Class

Public NotInheritable Class IccAnalysisResult
    Friend Sub New(input As PreparedAgreementIcc, options As IccAnalysisOptions, label As String,
                   coefficient As IccInference, repeatability As IccInference, sem As Double?,
                   tables As IEnumerable(Of AnalysisTableArtifact), warnings As IEnumerable(Of AnalysisWarning))
        Me.Input = input
        Me.Options = options
        Me.Label = label
        Me.Coefficient = coefficient
        Me.Repeatability = repeatability
        Me.StandardErrorOfMeasurement = sem
        Me.Tables = Array.AsReadOnly(tables.ToArray())
        Me.Warnings = Array.AsReadOnly(warnings.ToArray())
    End Sub

    Public ReadOnly Property Input As PreparedAgreementIcc
    Public ReadOnly Property Options As IccAnalysisOptions
    Public ReadOnly Property Label As String
    Public ReadOnly Property Coefficient As IccInference
    Public ReadOnly Property Repeatability As IccInference
    Public ReadOnly Property StandardErrorOfMeasurement As Double?
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
End Class

''' <summary>Projects existing ICC estimates and optional repeatability from one prepared worksheet design.</summary>
Public NotInheritable Class IccApplicationService
    Private Sub New()
    End Sub

    Public Shared Function RunRange(input As SpreadsheetRangeData, options As IccAnalysisOptions,
                                    cancellation As CancellationToken) As IccAnalysisResult
        cancellation.ThrowIfCancellationRequested()
        Dim selected = If(options, New IccAnalysisOptions())
        Dim captured = SpreadsheetSelectionTransport.Capture(input)
        If Not captured.Success Then Throw New SpreadsheetInputValidationException(captured.Validation)
        Dim prepared = AgreementIccPreparation.PrepareWorksheet(captured.Data, Enumerable.Range(0, input.ColumnCount).ToArray(),
            selected.OneWay, SpreadsheetHeaderMode.None, UnexpectedNumericCellPolicy.Warn, cancellation:=cancellation)
        If Not prepared.Success Then Throw New SpreadsheetInputValidationException(prepared.Validation)
        Return Run(prepared.Data, selected, cancellation)
    End Function

    Public Shared Function Run(input As PreparedAgreementIcc, options As IccAnalysisOptions,
                               cancellation As CancellationToken) As IccAnalysisResult
        cancellation.ThrowIfCancellationRequested()
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        If input.Validation.HasErrors Then Throw New SpreadsheetInputValidationException(input.Validation)
        Dim selected = If(options, New IccAnalysisOptions())
        If selected.OneWay <> input.OneWay Then
            Throw New ArgumentException("The selected ICC estimator does not match the prepared design.", NameOf(options))
        End If

        Dim warnings = input.Validation.Issues.Select(
            Function(issue) New AnalysisWarning(issue.Code, issue.Message, issue.FieldPath)).ToList()
        Dim intent = selected.CoefficientIntent()
        Dim coefficient = ComputeCoefficient(input, intent, cancellation)
        If coefficient.Reason.Length <> 0 Then warnings.Add(New AnalysisWarning("icc.coefficient-unavailable", coefficient.Reason, "icc.coefficient"))

        Dim repeatability As IccInference = Nothing
        Dim sem As Double? = Nothing
        If selected.Repeatability Then
            Dim supplement = ComputeRepeatability(input, selected, cancellation)
            repeatability = supplement.Result
            sem = supplement.Sem
            If repeatability.Reason.Length <> 0 Then warnings.Add(New AnalysisWarning("icc.repeatability-unavailable", repeatability.Reason, "icc.repeatability"))
        End If

        cancellation.ThrowIfCancellationRequested()
        Dim label = intent.Label(input.Raters.Count)
        Dim table = CreateTable(label, selected.Alpha, coefficient, repeatability, sem)
        Return New IccAnalysisResult(input, selected, label, coefficient, repeatability, sem, {table}, warnings)
    End Function

    Private Shared Function ComputeCoefficient(input As PreparedAgreementIcc, intent As IccRequestIntent,
                                               cancellation As CancellationToken) As IccInference
        Dim interval As AgreementInterval
        Try
            interval = AgreementExecution.Icc(input, intent, cancellation).Intervals.Single()
        Catch ex As ArgumentException
            Return Unavailable(ex.Message)
        Catch ex As OverflowException
            Return Unavailable("The ICC coefficient could not be calculated within the supported arithmetic.")
        End Try

        If Not interval.Estimate.HasValue Then
            Return Unavailable("The ICC coefficient is undefined for the admitted measurements. A valid estimate requires an estimable design and a positive model denominator.")
        End If
        If Not interval.Lower.HasValue OrElse Not interval.Upper.HasValue OrElse interval.Lower.Value > interval.Upper.Value Then
            Return New IccInference(interval.Estimate, Nothing, Nothing,
                "The confidence interval is unavailable on the supported domain of the selected ICC transformation.")
        End If
        Return New IccInference(interval.Estimate, interval.Lower, interval.Upper, String.Empty)
    End Function

    Private Shared Function ComputeRepeatability(input As PreparedAgreementIcc, options As IccAnalysisOptions,
                                                 cancellation As CancellationToken) As (Result As IccInference, Sem As Double?)
        cancellation.ThrowIfCancellationRequested()
        Dim model As New IntraclassCorrelation
        Dim interval As ConfidenceIntervalResult
        Try
            ' Use the existing repeatability calculation separately so its variance domain
            ' and failures cannot erase the coefficient from the same admitted subjects.
            If options.OneWay Then
                interval = model.RepeatabilityCoefficient_OneWay(input.RaggedValues(), options.Choice = IccEstimatorChoice.OneAverage, options.Alpha)
            Else
                Dim absoluteAgreement = options.Choice = IccEstimatorChoice.TwoOne OrElse options.Choice = IccEstimatorChoice.TwoAverage
                Dim average = options.Choice = IccEstimatorChoice.TwoAverage OrElse options.Choice = IccEstimatorChoice.ThreeAverage
                interval = model.RepeatabilityCoefficient_TwoWay(input.CompleteValues(), absoluteAgreement, average, options.Alpha)
            End If
        Catch ex As ArgumentException
            Return (Unavailable(ex.Message), Nothing)
        Catch ex As OverflowException
            Return (Unavailable("Repeatability could not be calculated within the supported arithmetic."), Nothing)
        End Try

        Dim sem = Nonnegative(interval.StdErr)
        Dim value = Nonnegative(interval.Estimate)
        Dim lower = Nonnegative(interval.LowerLimit)
        Dim upper = Nonnegative(interval.UpperLimit)
        If Not value.HasValue OrElse Not lower.HasValue OrElse Not upper.HasValue OrElse lower.Value > upper.Value Then
            Return (New IccInference(value, Nothing, Nothing, "Repeatability does not have a finite, ordered confidence interval for this design."), sem)
        End If
        Dim reason = If(sem.HasValue, String.Empty, "The standard error of measurement is unavailable for this design.")
        Return (New IccInference(value, lower, upper, reason), sem)
    End Function

    Private Shared Function Nonnegative(value As Double) As Double?
        If value < 0.0R Then Return Nothing
        Return AgreementInterval.Finite(value)
    End Function

    Private Shared Function Unavailable(reason As String) As IccInference
        Return New IccInference(Nothing, Nothing, Nothing, reason)
    End Function

    Private Shared Function CreateTable(label As String, alpha As Double, coefficient As IccInference,
                                        repeatability As IccInference, sem As Double?) As AnalysisTableArtifact
        Dim lastRow As Integer = If(repeatability Is Nothing, 1, 3)
        Dim values(lastRow, 4) As Object
        Dim level = (1.0R - alpha).ToString("0.###%", CultureInfo.InvariantCulture)
        values(0, 0) = "Intraclass correlation coefficient"
        values(0, 1) = "Estimate"
        values(0, 2) = "Lower " & level & " CI"
        values(0, 3) = "Upper " & level & " CI"
        values(0, 4) = "Status"
        SetRow(values, 1, label, coefficient)
        If repeatability IsNot Nothing Then
            SetRow(values, 2, "Repeatability coefficient", repeatability)
            values(3, 0) = "SEM (standard error of measurement)"
            values(3, 1) = sem
            If Not sem.HasValue Then values(3, 4) = "Unavailable"
        End If
        Return New AnalysisTableArtifact(0, New ResultTableOutputModel(values, headerTopRows:=1, headerLeftColumns:=1))
    End Function

    Private Shared Sub SetRow(values As Object(,), row As Integer, label As String, result As IccInference)
        values(row, 0) = label
        values(row, 1) = result.Estimate
        values(row, 2) = result.Lower
        values(row, 3) = result.Upper
        If result.Reason.Length <> 0 Then values(row, 4) = result.Reason
    End Sub
End Class
