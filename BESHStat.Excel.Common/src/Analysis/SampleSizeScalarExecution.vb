Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.SampleSizeCalc

Public Enum SampleSizeResultFieldKind
    Count
    Continuous
    Text
    Unavailable
End Enum

Public NotInheritable Class SampleSizeResultField
    Friend Sub New(role As String, value As Object, kind As SampleSizeResultFieldKind, units As String)
        Me.Role = role
        Me.Value = value
        Me.Kind = kind
        Me.Units = units
    End Sub
    Public ReadOnly Property Role As String
    Public ReadOnly Property Value As Object
    Public ReadOnly Property Kind As SampleSizeResultFieldKind
    Public ReadOnly Property Units As String
    Public ReadOnly Property IsAvailable As Boolean
        Get
            Return Kind <> SampleSizeResultFieldKind.Unavailable
        End Get
    End Property
End Class

''' <summary>Detached values, native text and existing passive table projection from one owning calculation.</summary>
Public NotInheritable Class SampleSizePreparedResult
    Private Sub New(request As SampleSizeScalarRequest, fields As IEnumerable(Of SampleSizeResultField),
                    nativeText As String, table As UdfReportProjection, ownerType As String, initialEnrollment As Integer?)
        Me.Request = request
        Me.Fields = Array.AsReadOnly(fields.ToArray())
        Me.NativeText = nativeText
        Me.Table = New AnalysisTableArtifact(0, table.ToOutputModel())
        OwnerResultType = ownerType
        Me.InitialEnrollment = initialEnrollment
    End Sub

    Public Const ContractVersion As Integer = 1
    Public ReadOnly Property Request As SampleSizeScalarRequest
    Public ReadOnly Property Fields As IReadOnlyList(Of SampleSizeResultField)
    Public ReadOnly Property NativeText As String
    Public ReadOnly Property Table As AnalysisTableArtifact
    Public ReadOnly Property OwnerResultType As String
    Friend ReadOnly Property InitialEnrollment As Integer?

    Public Function ToPassiveTables() As OutputDocument
        Return New OutputDocument({New OutputTableArtifact("table-1", Table.Model)})
    End Function

    Friend Shared Function Execute(request As SampleSizeScalarRequest, cancellation As CancellationToken) As SampleSizePreparedResult
        cancellation.ThrowIfCancellationRequested()
        ' Both the native form and this scalar boundary call the established dispatcher once.
        Dim report = SampleSizePlanningPolicy.Calculate(request.ToLegacy())
        cancellation.ThrowIfCancellationRequested()
        Dim fields As New List(Of SampleSizeResultField)
        Dim projection As UdfReportProjection
        Dim initialEnrollment As Integer? = Nothing
        Select Case report.CoreResult.GetType()
            Case GetType(PairedTTestSampleSizeResult)
                Dim result = DirectCast(report.CoreResult, PairedTTestSampleSizeResult)
                Count(fields, "NumberOfPairs", result.NumberOfPairs, "Pairs")
                projection = SampleSizeUDFsReports.MakeMetricValueTable("Required pairs", result.NumberOfPairs)
            Case GetType(UnpairedTTestSampleSizeResult)
                Dim result = DirectCast(report.CoreResult, UnpairedTTestSampleSizeResult)
                Count(fields, "NumberOfControls", result.NumberOfControls, "Control subjects")
                Count(fields, "NumberOfExperimental", result.NumberOfExperimental, "Experimental subjects")
                projection = SampleSizeUDFsReports.MakeTwoGroupTable("Required subjects", result.NumberOfControls, result.NumberOfExperimental)
            Case GetType(SingleProportionSampleSizeResult)
                Dim result = DirectCast(report.CoreResult, SingleProportionSampleSizeResult)
                Count(fields, "NumberOfSubjects", result.NumberOfSubjects, "Subjects")
                projection = SampleSizeUDFsReports.MakeMetricValueTable("Required subjects", result.NumberOfSubjects)
            Case GetType(IndependentProportionsSampleSizeResult)
                Dim result = DirectCast(report.CoreResult, IndependentProportionsSampleSizeResult)
                Count(fields, "UncorrectedNumberOfControls", result.UncorrectedNumberOfControls, "Control subjects")
                Count(fields, "UncorrectedNumberOfExperimental", result.UncorrectedNumberOfExperimental, "Experimental subjects")
                Count(fields, "CorrectedNumberOfControls", result.CorrectedNumberOfControls, "Control subjects")
                Count(fields, "CorrectedNumberOfExperimental", result.CorrectedNumberOfExperimental, "Experimental subjects")
                projection = SampleSizeUDFsReports.MakeIndependentProportionsTable(result)
            Case GetType(EquivalenceUnpairedTTestSampleSizeResult)
                Dim result = DirectCast(report.CoreResult, EquivalenceUnpairedTTestSampleSizeResult)
                Count(fields, "LowerBoundNumberOfControls", result.LowerBoundNumberOfControls, "Control subjects")
                Count(fields, "LowerBoundNumberOfExperimental", result.LowerBoundNumberOfExperimental, "Experimental subjects")
                Count(fields, "UpperBoundNumberOfControls", result.UpperBoundNumberOfControls, "Control subjects")
                Count(fields, "UpperBoundNumberOfExperimental", result.UpperBoundNumberOfExperimental, "Experimental subjects")
                Count(fields, "NumberOfControls", result.NumberOfControls, "Control subjects")
                Count(fields, "NumberOfExperimental", result.NumberOfExperimental, "Experimental subjects")
                Text(fields, "DrivingBound", result.DrivingBound)
                projection = SampleSizeUDFsReports.MakeEquivalenceTwoGroupTable(result)
            Case GetType(EquivalenceIndependentProportionsSampleSizeResult)
                Dim result = DirectCast(report.CoreResult, EquivalenceIndependentProportionsSampleSizeResult)
                Count(fields, "LowerBoundUncorrectedNumberOfControls", result.LowerBoundUncorrectedNumberOfControls, "Control subjects")
                Count(fields, "LowerBoundUncorrectedNumberOfExperimental", result.LowerBoundUncorrectedNumberOfExperimental, "Experimental subjects")
                Count(fields, "LowerBoundCorrectedNumberOfControls", result.LowerBoundCorrectedNumberOfControls, "Control subjects")
                Count(fields, "LowerBoundCorrectedNumberOfExperimental", result.LowerBoundCorrectedNumberOfExperimental, "Experimental subjects")
                Count(fields, "UpperBoundUncorrectedNumberOfControls", result.UpperBoundUncorrectedNumberOfControls, "Control subjects")
                Count(fields, "UpperBoundUncorrectedNumberOfExperimental", result.UpperBoundUncorrectedNumberOfExperimental, "Experimental subjects")
                Count(fields, "UpperBoundCorrectedNumberOfControls", result.UpperBoundCorrectedNumberOfControls, "Control subjects")
                Count(fields, "UpperBoundCorrectedNumberOfExperimental", result.UpperBoundCorrectedNumberOfExperimental, "Experimental subjects")
                Count(fields, "UncorrectedNumberOfControls", result.UncorrectedNumberOfControls, "Control subjects")
                Count(fields, "UncorrectedNumberOfExperimental", result.UncorrectedNumberOfExperimental, "Experimental subjects")
                Count(fields, "CorrectedNumberOfControls", result.CorrectedNumberOfControls, "Control subjects")
                Count(fields, "CorrectedNumberOfExperimental", result.CorrectedNumberOfExperimental, "Experimental subjects")
                Text(fields, "DrivingBound", result.DrivingBound)
                projection = SampleSizeUDFsReports.MakeEquivalenceIndependentProportionsTable(result)
            Case GetType(LogRankSampleSizeResult)
                Dim result = DirectCast(report.CoreResult, LogRankSampleSizeResult)
                Count(fields, "RequiredEvents", result.RequiredEvents, "Events")
                Count(fields, "NumberOfControls", result.NumberOfControls, "Control subjects")
                Count(fields, "NumberOfExperimental", result.NumberOfExperimental, "Experimental subjects")
                Dim actualTotal = CLng(result.NumberOfControls) + CLng(result.NumberOfExperimental)
                If actualTotal > Integer.MaxValue OrElse actualTotal <> result.TotalNumberOfSubjects Then Throw New OverflowException("The owning total cannot represent the actual integer allocation.")
                Count(fields, "TotalNumberOfSubjects", result.TotalNumberOfSubjects, "Subjects")
                Number(fields, "ControlAllocationProportion", result.ControlAllocationProportion, "Planned fraction", positive:=True)
                Number(fields, "ExperimentalAllocationProportion", result.ExperimentalAllocationProportion, "Planned fraction", positive:=True)
                Number(fields, "AverageEventProportion", result.AverageEventProportion, "Fraction", positive:=True)
                initialEnrollment = result.InitialNumberOfSubjects
                projection = SampleSizeUDFsReports.MakeLogRankPlanningTable(result)
            Case GetType(CoxEventCountPlanningResult)
                Dim result = DirectCast(report.CoreResult, CoxEventCountPlanningResult)
                Count(fields, "RequiredEvents", result.RequiredEvents, "Events")
                Dim supplied = request.Values.Single(Function(field) field.Role = "overallEventProportion").IsProvided
                If supplied Then
                    Count(fields, "EstimatedNumberOfSubjects", result.EstimatedNumberOfSubjects, "Subjects")
                    Number(fields, "OverallEventProportion", result.OverallEventProportion, "Fraction", positive:=True)
                Else
                    If Not Double.IsNaN(result.OverallEventProportion) OrElse result.EstimatedNumberOfSubjects <> 0 Then Throw InvalidOutput("planning.result-absence", "The owning event-only result disagrees with the requested absence.", "EstimatedNumberOfSubjects")
                    fields.Add(New SampleSizeResultField("EstimatedNumberOfSubjects", Nothing, SampleSizeResultFieldKind.Unavailable, "Subjects"))
                    fields.Add(New SampleSizeResultField("OverallEventProportion", Nothing, SampleSizeResultFieldKind.Unavailable, "Fraction"))
                End If
                Number(fields, "LogHazardRatio", result.LogHazardRatio, "Log hazard ratio", nonzero:=True)
                DiagnosticNumber(fields, "EffectiveVariance", result.EffectiveVariance, "Effective covariate variance")
                Number(fields, "RSquaredWithOtherCovariates", result.RSquaredWithOtherCovariates, "Fraction")
                projection = SampleSizeUDFsReports.MakeCoxPlanningTable(If(request.Method = SampleSizePlanningMethod.CoxEventCountBinaryCovariate,
                    "Binary covariate", "Continuous covariate"), result)
            Case GetType(IccHypothesisTestSampleSizeResult)
                Dim result = DirectCast(report.CoreResult, IccHypothesisTestSampleSizeResult)
                Count(fields, "NumberOfSubjects", result.NumberOfSubjects, "Subjects")
                Count(fields, "NumberOfObservationsPerSubject", result.NumberOfObservationsPerSubject, "Measurements per subject")
                Number(fields, "NullIcc", result.NullIcc, "Intraclass correlation")
                Number(fields, "AlternativeIcc", result.AlternativeIcc, "Intraclass correlation", positive:=True)
                If result.AchievedPower < 0.0R OrElse result.AchievedPower > 1.0R Then Throw InvalidOutput("planning.result-power", "The owning achieved power is outside zero through one.", "AchievedPower")
                Number(fields, "AchievedPower", result.AchievedPower, "Probability", positive:=True)
                projection = SampleSizeUDFsReports.MakeIccPlanningTable(result)
            Case GetType(BlandAltmanAgreementStudyPlanningResult)
                Dim result = DirectCast(report.CoreResult, BlandAltmanAgreementStudyPlanningResult)
                Count(fields, "NumberOfPairs", result.NumberOfPairs, "Pairs")
                Number(fields, "ExpectedSdOfDifferences", result.ExpectedSdOfDifferences, "Measurement scale", positive:=True)
                Number(fields, "DesiredHalfWidth", result.DesiredHalfWidth, "LoA CI half-width", positive:=True)
                DiagnosticNumber(fields, "AchievedHalfWidth", result.AchievedHalfWidth, "LoA CI half-width")
                Number(fields, "Alpha", result.Alpha, "Precision CI significance", positive:=True)
                Number(fields, "LoAMultiplier", result.LoAMultiplier, "LoA SD multiplier", positive:=True)
                projection = SampleSizeUDFsReports.MakeBlandAltmanPlanningTable(result)
            Case Else
                Throw New InvalidOperationException("The planning owner returned an unsupported result type.")
        End Select
        cancellation.ThrowIfCancellationRequested()
        Return New SampleSizePreparedResult(request, fields, report.Text, projection, report.CoreResult.GetType().FullName, initialEnrollment)
    End Function

    Private Shared Sub Count(fields As List(Of SampleSizeResultField), role As String, value As Integer, units As String)
        If value <= 0 Then Throw InvalidOutput("planning.result-count", "The owning planning result contains a nonpositive count.", role)
        fields.Add(New SampleSizeResultField(role, value, SampleSizeResultFieldKind.Count, units))
    End Sub
    Private Shared Sub Number(fields As List(Of SampleSizeResultField), role As String, value As Double, units As String,
                              Optional positive As Boolean = False, Optional nonzero As Boolean = False)
        If Not SampleSizeScalarRequest.Finite(value) Then Throw InvalidOutput("planning.result-nonfinite", "The owning planning result contains a nonfinite field.", role)
        If (positive AndAlso value <= 0.0R) OrElse (nonzero AndAlso value = 0.0R) Then Throw InvalidOutput("planning.result-domain", "The owning planning field is outside its result domain.", role)
        fields.Add(New SampleSizeResultField(role, value, SampleSizeResultFieldKind.Continuous, units))
    End Sub
    Private Shared Sub DiagnosticNumber(fields As List(Of SampleSizeResultField), role As String, value As Double, units As String)
        If Double.IsNaN(value) OrElse value = 0.0R Then
            fields.Add(New SampleSizeResultField(role, Nothing, SampleSizeResultFieldKind.Unavailable, units))
        Else
            Number(fields, role, value, units, positive:=True)
        End If
    End Sub
    Private Shared Sub Text(fields As List(Of SampleSizeResultField), role As String, value As String)
        fields.Add(New SampleSizeResultField(role, value, SampleSizeResultFieldKind.Text, "Component"))
    End Sub
    Private Shared Function InvalidOutput(code As String, message As String, role As String) As SpreadsheetInputValidationException
        Return New SpreadsheetInputValidationException(New SpreadsheetValidationReport({SampleSizeScalarRequest.Issue(code, message, "result." & role)}))
    End Function
End Class

Public NotInheritable Class SampleSizeScalarPreparation
    Friend Sub New(data As SampleSizePreparedResult, issues As IEnumerable(Of SpreadsheetValidationIssue))
        Me.Data = data
        Validation = New SpreadsheetValidationReport(issues)
    End Sub
    Public ReadOnly Property Data As SampleSizePreparedResult
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property Success As Boolean
        Get
            Return Data IsNot Nothing AndAlso Not Validation.HasErrors
        End Get
    End Property
End Class

Public NotInheritable Class SampleSizeScalarExecution
    Private Sub New()
    End Sub

    Public Shared Function Prepare(request As SampleSizeScalarRequest, Optional cancellation As CancellationToken = Nothing) As SampleSizeScalarPreparation
        cancellation.ThrowIfCancellationRequested()
        If request Is Nothing Then Return Refuse("planning.request", "Compile a valid scalar request before calculation.")
        Try
            Return New SampleSizeScalarPreparation(SampleSizePreparedResult.Execute(request, cancellation), Array.Empty(Of SpreadsheetValidationIssue)())
        Catch failure As SpreadsheetInputValidationException
            Return New SampleSizeScalarPreparation(Nothing, failure.Report.Issues)
        Catch failure As OverflowException
            Return Refuse("planning.overflow", "The owning calculation exceeds its supported numeric or integer representation.")
        Catch failure As ArgumentException
            Return Refuse("planning.calculation-domain", "The owning calculator refused this scalar planning domain.")
        Catch failure As InvalidOperationException
            Return Refuse("planning.calculation-unavailable", "The owning calculator could not bracket or complete this planning request within its existing limits.")
        End Try
    End Function

    Private Shared Function Refuse(code As String, message As String) As SampleSizeScalarPreparation
        Return New SampleSizeScalarPreparation(Nothing, {SampleSizeScalarRequest.Issue(code, message, "result")})
    End Function
End Class
