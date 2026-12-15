Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq

Partial Public NotInheritable Class PortableOutputCodec
    Private Shared Sub ValidateSampleSizeOutput(document As OutputDocument)
        If Not document.Artifacts.Any(Function(artifact) artifact.Id.StartsWith(SampleSizeTables.IdPrefix, StringComparison.Ordinal)) Then Return
        Dim tables = document.Artifacts.OfType(Of OutputTableArtifact)().ToArray()
        If tables.Length <> 2 OrElse document.Artifacts.Count <> 2 Then Throw Invalid("Sample size output requires its two tables.")
        For Each table In tables
            If table.Model.PvalueColumns.Count <> 0 OrElse table.Model.PvalueCells.Count <> 0 Then
                Throw Invalid("Planning inputs and counts cannot use p-value roles.")
            End If
        Next
        Dim inputs = tables(0).Model.Values
        Dim results = tables(1).Model.Values
        If inputs.GetLength(0) < 4 OrElse inputs.GetLength(1) <> 3 OrElse results.GetLength(0) < 3 OrElse results.GetLength(1) <> 3 Then
            Throw Invalid("Unexpected scalar planning table shape.")
        End If
        Dim variantKey = TryCast(inputs(1, 1), String), method As SampleSizePlanningMethod
        If Not [Enum].TryParse(variantKey, method) OrElse Not String.Equals(variantKey, method.ToString(), StringComparison.Ordinal) Then
            Throw Invalid("Unknown sample size variant.")
        End If
        Dim schema = SampleSizeScalarSchemas.Describe(method)
        Dim family As String
        Select Case schema.Description.Family
            Case SampleSizeFamily.PairedT : family = AnalysisIds.SampleSizePairedTTest
            Case SampleSizeFamily.UnpairedT : family = AnalysisIds.SampleSizeUnpairedTTest
            Case SampleSizeFamily.SingleProportion : family = AnalysisIds.SampleSizeSingleProportion
            Case SampleSizeFamily.IndependentProportions : family = AnalysisIds.SampleSizeIndependentProportions
            Case Else : Throw Invalid("This sizing variant has no public document route.")
        End Select
        If tables(0).Id <> "table-" & family & "-0" OrElse tables(1).Id <> "table-" & family & "-1" OrElse
            Not Object.Equals(results(1, 1), variantKey) Then Throw Invalid("The sizing tables disagree on their family or variant.")
        If Not RowMatches(inputs, 0, "Parameter", "Value", "Unit") OrElse Not RowMatches(results, 0, "Result", "Value", "Unit") OrElse
            Not RowMatches(inputs, 1, "Variant", variantKey, "Planning method") OrElse Not RowMatches(results, 1, "Variant", variantKey, "Planning method") OrElse
            inputs.GetLength(0) <> 4 + schema.Fields.Count Then Throw Invalid("Invalid sizing table headings or fields.")
        If Not TypeOf inputs(2, 1) Is Double OrElse Not TypeOf inputs(3, 1) Is Double OrElse
            Not RowMatches(inputs, 2, "Alpha", inputs(2, 1), schema.AlphaConvention) OrElse
            Not RowMatches(inputs, 3, SampleSizeTables.PowerLabel(schema), inputs(3, 1), "Probability") Then
            Throw Invalid("Invalid alpha or target-power row.")
        End If
        Dim alpha = CDbl(inputs(2, 1)), power = CDbl(inputs(3, 1))
        If Not SampleSizeScalarRequest.Finite(alpha) OrElse Not SampleSizeScalarRequest.Finite(power) OrElse
            alpha < 0.001R OrElse alpha > 0.999R OrElse power < 0.001R OrElse power > 0.999R Then
            Throw Invalid("Alpha and target power must be in the calculator range.")
        End If
        Dim supplied As New List(Of SampleSizeScalarValue)
        For i = 0 To schema.Fields.Count - 1
            Dim field = schema.Fields(i)
            If Not RowMatches(inputs, 4 + i, SampleSizeTables.InputLabel(schema, field), inputs(4 + i, 1), field.Units) Then
                Throw Invalid("Unexpected sizing parameter name or unit.")
            End If
            supplied.Add(New SampleSizeScalarValue(field.Role, inputs(4 + i, 1)))
        Next
        If Not SampleSizeScalarRequest.Compile(method, supplied, alpha:=alpha, beta:=1.0R - power).Success Then
            Throw Invalid("Sizing parameters fail the declared planning schema.")
        End If

        Dim roles = SampleSizeTables.ResultRoles(method), counts As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
        Dim drivingBound As String = Nothing
        Dim row = 2
        For Each role In roles
            If row >= results.GetLength(0) Then Throw Invalid("A sizing result row is missing.")
            Dim value = results(row, 1)
            If role = "DrivingBound" Then
                If Not TypeOf value Is String OrElse (CStr(value) <> "Lower bound" AndAlso CStr(value) <> "Upper bound") OrElse
                    Not RowMatches(results, row, SampleSizeTables.ResultLabel(role), value, "Component") Then
                    Throw Invalid("Invalid equivalence component.")
                End If
                drivingBound = CStr(value)
            Else
                Dim units = If(role.EndsWith("Controls", StringComparison.Ordinal), "Control subjects",
                            If(role.EndsWith("Experimental", StringComparison.Ordinal), "Experimental subjects",
                               If(role = "NumberOfPairs", "Pairs", "Subjects")))
                If Not TypeOf value Is Integer OrElse CInt(value) <= 0 OrElse Not RowMatches(results, row, SampleSizeTables.ResultLabel(role), value, units) Then
                    Throw Invalid("Invalid sizing count or unit.")
                End If
                counts.Add(role, CInt(value))
            End If
            row += 1
        Next
        If drivingBound IsNot Nothing Then
            Dim prefixes = If(schema.Description.Family = SampleSizeFamily.UnpairedT, {""}, {"Uncorrected", "Corrected"})
            For Each prefix In prefixes
                For Each arm In {"NumberOfControls", "NumberOfExperimental"}
                    Dim key = prefix & arm
                    If counts(key) <> Math.Max(counts("LowerBound" & key), counts("UpperBound" & key)) Then
                        Throw Invalid("Equivalence counts must retain the larger component for each arm.")
                    End If
                Next
            Next
            Dim lowerDrives As Boolean
            If schema.Description.Family = SampleSizeFamily.UnpairedT Then
                lowerDrives = counts("NumberOfControls") = counts("LowerBoundNumberOfControls") AndAlso
                    counts("NumberOfExperimental") = counts("LowerBoundNumberOfExperimental")
            Else
                lowerDrives = CLng(counts("LowerBoundCorrectedNumberOfControls")) + counts("LowerBoundCorrectedNumberOfExperimental") >=
                    CLng(counts("UpperBoundCorrectedNumberOfControls")) + counts("UpperBoundCorrectedNumberOfExperimental")
            End If
            If drivingBound <> If(lowerDrives, "Lower bound", "Upper bound") Then Throw Invalid("The driving bound contradicts the component counts.")
        End If
        If counts.ContainsKey("NumberOfPairs") AndAlso counts("NumberOfPairs") < 2 Then Throw Invalid("Paired t sizing requires positive degrees of freedom.")
        If schema.Description.Family = SampleSizeFamily.UnpairedT Then
            Dim allocation = CDbl(supplied.Last().Value)
            For Each component In If(drivingBound Is Nothing, {""}, {"", "LowerBound", "UpperBound"})
                Dim control = counts(component & "NumberOfControls")
                Dim experimental = counts(component & "NumberOfExperimental")
                Dim total = CLng(control) + experimental
                If total <= 2L OrElse total > Integer.MaxValue OrElse control <> Math.Floor(experimental * allocation) Then
                    Throw Invalid("Unpaired t sizing requires an estimable design and the reported control allocation.")
                End If
            Next
        End If
        For Each prefix In {"", "Uncorrected", "Corrected"}
            If Not counts.ContainsKey(prefix & "NumberOfControls") Then Continue For
            Dim total = CLng(counts(prefix & "NumberOfControls")) + counts(prefix & "NumberOfExperimental")
            Dim label = If(prefix = "", "Required total", If(prefix = "Uncorrected",
                           "Total without continuity correction", "Total with continuity correction"))
            If total > Integer.MaxValue OrElse
                row >= results.GetLength(0) OrElse Not RowMatches(results, row, label, CInt(total), "Subjects") Then
                Throw Invalid("A sizing total disagrees with the reported integer allocation.")
            End If
            row += 1
        Next
        If row <> results.GetLength(0) Then Throw Invalid("Unexpected sizing result rows.")
    End Sub

    Private Shared Function RowMatches(table As Object(,), row As Integer, label As String, value As Object, unit As String) As Boolean
        Return Object.Equals(table(row, 0), label) AndAlso Object.Equals(table(row, 1), value) AndAlso Object.Equals(table(row, 2), unit)
    End Function
End Class
