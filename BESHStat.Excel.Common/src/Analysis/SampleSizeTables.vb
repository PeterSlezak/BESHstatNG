Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core

''' <summary>Worksheet projection for registered scalar calculators.</summary>
Friend NotInheritable Class SampleSizeTables
    Friend Const IdPrefix As String = "table-sample-size."

    Private Sub New()
    End Sub

    Friend Shared Function Build(result As SampleSizePreparedResult) As List(Of ResultTableOutputModel)
        Dim request = result.Request
        Dim schema = request.Schema
        Dim assumptions As New List(Of Object()) From {
            New Object() {"Parameter", "Value", "Unit"},
            New Object() {"Variant", schema.VariantKey, "Planning method"},
            New Object() {"Alpha", request.Alpha, schema.AlphaConvention}
        }
        If request.TargetPower.HasValue Then assumptions.Add({PowerLabel(schema), request.TargetPower.Value, "Probability"})
        For i = 0 To schema.Fields.Count - 1
            Dim value = request.Values(i)
            assumptions.Add({InputLabel(schema, schema.Fields(i)), If(value.IsProvided, value.Value, Nothing), schema.Fields(i).Units})
        Next
        Dim rows As New List(Of Object()) From {
            New Object() {"Result", "Value", "Unit"},
            New Object() {"Variant", schema.VariantKey, "Planning method"}
        }
        For Each field In result.Fields
            Dim value = If(Not field.IsAvailable AndAlso (field.Role = "EffectiveVariance" OrElse field.Role = "AchievedHalfWidth"),
                           SampleSizeUDFsReports.UnavailableAtScale, field.Value)
            rows.Add({ResultLabel(field.Role), value, field.Units})
        Next
        If schema.Description.Family = SampleSizeFamily.LogRank Then
            rows.Add({"Initial enrollment", result.InitialEnrollment.Value, "Subjects"})
        Else
            AddTotal(rows, result, "", "Required total")
            AddTotal(rows, result, "Uncorrected", "Total without continuity correction")
            AddTotal(rows, result, "Corrected", "Total with continuity correction")
        End If
        Return New List(Of ResultTableOutputModel) From {AsTable(assumptions), AsTable(rows)}
    End Function

    Friend Shared Function InputLabel(schema As SampleSizeScalarSchema, field As SampleSizeScalarField) As String
        If field.Role = "sd" AndAlso schema.Description.Family = SampleSizeFamily.PairedT Then Return "Standard deviation of paired differences"
        If field.Role = "diff" AndAlso schema.Description.Family = SampleSizeFamily.PairedT Then Return "Expected mean paired difference"
        If field.Role = "diff" OrElse field.Role = "expectedDifference" Then Return "Planned experimental minus control difference"
        Return field.Label
    End Function

    Friend Shared Function PowerLabel(schema As SampleSizeScalarSchema) As String
        Return If(schema.Description.Hypothesis = SampleSizeHypothesis.Equivalence, "Target power per component", "Target power")
    End Function

    Friend Shared Function ResultRoles(method As SampleSizePlanningMethod) As String()
        Select Case method
            Case SampleSizePlanningMethod.PairedTTest
                Return {"NumberOfPairs"}
            Case SampleSizePlanningMethod.SingleProportion
                Return {"NumberOfSubjects"}
            Case SampleSizePlanningMethod.UnpairedTTest, SampleSizePlanningMethod.NonInferiorityUnpairedTTest
                Return {"NumberOfControls", "NumberOfExperimental"}
            Case SampleSizePlanningMethod.EquivalenceUnpairedTTest
                Return {"LowerBoundNumberOfControls", "LowerBoundNumberOfExperimental", "UpperBoundNumberOfControls",
                    "UpperBoundNumberOfExperimental", "NumberOfControls", "NumberOfExperimental", "DrivingBound"}
            Case SampleSizePlanningMethod.IndependentProportions, SampleSizePlanningMethod.NonInferiorityIndependentProportions
                Return {"UncorrectedNumberOfControls", "UncorrectedNumberOfExperimental",
                    "CorrectedNumberOfControls", "CorrectedNumberOfExperimental"}
            Case SampleSizePlanningMethod.EquivalenceIndependentProportions
                Return {"LowerBoundUncorrectedNumberOfControls", "LowerBoundUncorrectedNumberOfExperimental",
                    "LowerBoundCorrectedNumberOfControls", "LowerBoundCorrectedNumberOfExperimental",
                    "UpperBoundUncorrectedNumberOfControls", "UpperBoundUncorrectedNumberOfExperimental",
                    "UpperBoundCorrectedNumberOfControls", "UpperBoundCorrectedNumberOfExperimental",
                    "UncorrectedNumberOfControls", "UncorrectedNumberOfExperimental", "CorrectedNumberOfControls",
                    "CorrectedNumberOfExperimental", "DrivingBound"}
            Case Else
                Throw New ArgumentOutOfRangeException(NameOf(method))
        End Select
    End Function

    Private Shared Sub AddTotal(rows As List(Of Object()), result As SampleSizePreparedResult, prefix As String, label As String)
        Dim control = result.Fields.SingleOrDefault(Function(field) field.Role = prefix & "NumberOfControls")
        If control Is Nothing Then Return
        Dim experimental = result.Fields.Single(Function(field) field.Role = prefix & "NumberOfExperimental")
        Dim total = CLng(control.Value) + CLng(experimental.Value)
        If total > Integer.MaxValue Then
            Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
                SampleSizeScalarRequest.Issue("planning.overflow", "The actual integer arm sum is outside the supported count range.", "result.total")}))
        End If
        rows.Add({label, CInt(total), "Subjects"})
    End Sub

    Friend Shared Function ResultLabel(role As String) As String
        Select Case role
            Case "NumberOfPairs" : Return "Required complete pairs"
            Case "NumberOfSubjects" : Return "Required subjects"
            Case "NumberOfControls" : Return "Required control subjects"
            Case "NumberOfExperimental" : Return "Required experimental subjects"
            Case "DrivingBound" : Return "Driving bound"
            Case "RequiredEvents" : Return "Required events"
            Case "TotalNumberOfSubjects" : Return "Required total"
            Case "ControlAllocationProportion" : Return "Planned control allocation fraction"
            Case "ExperimentalAllocationProportion" : Return "Planned experimental allocation fraction"
            Case "AverageEventProportion" : Return "Weighted planned event fraction"
            Case "EstimatedNumberOfSubjects" : Return "Estimated enrollment"
            Case "OverallEventProportion" : Return "Overall event proportion"
            Case "LogHazardRatio" : Return "Log hazard ratio"
            Case "EffectiveVariance" : Return "Covariate variance before R² adjustment"
            Case "RSquaredWithOtherCovariates" : Return "R squared with other covariates"
            Case "NumberOfObservationsPerSubject" : Return "Measurements per subject"
            Case "NullIcc" : Return "Null ICC"
            Case "AlternativeIcc" : Return "Alternative ICC"
            Case "AchievedPower" : Return "Achieved power"
            Case "ExpectedSdOfDifferences" : Return "Standard deviation of paired differences"
            Case "DesiredHalfWidth" : Return "Desired confidence interval half-width"
            Case "AchievedHalfWidth" : Return "Achieved confidence interval half-width"
            Case "Alpha" : Return "Alpha"
            Case "LoAMultiplier" : Return "Limits of agreement SD multiplier"
        End Select
        Dim description = role.Replace("NumberOfControls", "control subjects").Replace("NumberOfExperimental", "experimental subjects").
            Replace("Uncorrected", "Without continuity correction · ").Replace("Corrected", "With continuity correction · ").
            Replace("LowerBound", "Lower bound · ").Replace("UpperBound", "Upper bound · ")
        Return Char.ToUpperInvariant(description(0)) & description.Substring(1)
    End Function

    Private Shared Function AsTable(rows As List(Of Object())) As ResultTableOutputModel
        Dim matrix(rows.Count - 1, 2) As Object
        For i = 0 To rows.Count - 1
            matrix(i, 0) = rows(i)(0)
            matrix(i, 1) = rows(i)(1)
            matrix(i, 2) = rows(i)(2)
        Next
        Return New ResultTableOutputModel(matrix, headerTopRows:=1, headerLeftColumns:=1)
    End Function
End Class
