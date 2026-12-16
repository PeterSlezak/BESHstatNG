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
            Case SampleSizeFamily.LogRank : family = AnalysisIds.SampleSizeLogRank
            Case SampleSizeFamily.Cox : family = AnalysisIds.SampleSizeCox
            Case SampleSizeFamily.Icc : family = AnalysisIds.SampleSizeIcc
            Case SampleSizeFamily.BlandAltman : family = AnalysisIds.SampleSizeBlandAltman
            Case Else : Throw Invalid("This sizing variant has no public document route.")
        End Select
        If tables(0).Id <> "table-" & family & "-0" OrElse tables(1).Id <> "table-" & family & "-1" OrElse
            Not Object.Equals(results(1, 1), variantKey) Then Throw Invalid("The sizing tables disagree on their family or variant.")
        If schema.Description.Family = SampleSizeFamily.LogRank OrElse schema.Description.Family = SampleSizeFamily.Cox OrElse
            schema.Description.Family = SampleSizeFamily.Icc OrElse schema.Description.Family = SampleSizeFamily.BlandAltman Then
            ValidateAdvancedSizing(schema, inputs, results)
            Return
        End If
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

    Private Shared Sub ValidateAdvancedSizing(schema As SampleSizeScalarSchema, inputs As Object(,), results As Object(,))
        Dim start = If(schema.Description.BetaVisible, 4, 3)
        Dim variantName = schema.VariantKey
        If Not RowMatches(inputs, 0, "Parameter", "Value", "Unit") OrElse Not RowMatches(results, 0, "Result", "Value", "Unit") OrElse
           Not RowMatches(inputs, 1, "Variant", variantName, "Planning method") OrElse Not RowMatches(results, 1, "Variant", variantName, "Planning method") OrElse
           inputs.GetLength(0) <> start + schema.Fields.Count OrElse
           Not TypeOf inputs(2, 1) Is Double OrElse Not RowMatches(inputs, 2, "Alpha", inputs(2, 1), schema.AlphaConvention) Then
            Throw Invalid("Invalid sizing table headings or fields.")
        End If
        Dim beta As Double? = Nothing
        If schema.Description.BetaVisible Then
            If Not TypeOf inputs(3, 1) Is Double OrElse Not RowMatches(inputs, 3, "Target power", inputs(3, 1), "Probability") Then
                Throw Invalid("Invalid target-power row.")
            End If
            Dim power = CDbl(inputs(3, 1))
            If Not SampleSizeScalarRequest.Finite(power) OrElse power < 0.001R OrElse power > 0.999R Then Throw Invalid("Invalid target power.")
            beta = 1.0R - power
        End If
        Dim supplied As New List(Of SampleSizeScalarValue)
        For i = 0 To schema.Fields.Count - 1
            Dim field = schema.Fields(i)
            Dim value = inputs(start + i, 1)
            If Not RowMatches(inputs, start + i, SampleSizeTables.InputLabel(schema, field), value, field.Units) Then
                Throw Invalid("Unexpected sizing parameter name or unit.")
            End If
            supplied.Add(If(value Is Nothing, SampleSizeScalarValue.Omitted(field.Role), New SampleSizeScalarValue(field.Role, value)))
        Next
        Dim compiled = SampleSizeScalarRequest.Compile(schema.Method, supplied, alpha:=CDbl(inputs(2, 1)), beta:=beta)
        If Not compiled.Success OrElse SampleSizeWorkflow.ValidateCalculator(compiled.Request).HasErrors Then
            Throw Invalid("Sizing parameters fail the declared planning schema.")
        End If
        Dim family = schema.Description.Family, descriptors = schema.ResultFields
        If results.GetLength(0) <> 2 + descriptors.Count + If(family = SampleSizeFamily.LogRank, 1, 0) Then
            Throw Invalid("Unexpected sizing result rows.")
        End If
        Dim values As New Dictionary(Of String, Object)(StringComparer.Ordinal)
        For i = 0 To descriptors.Count - 1
            Dim field = descriptors(i), value = results(i + 2, 1)
            Dim available = field.RequiresProvidedRole Is Nothing OrElse supplied.Single(Function(item) item.Role = field.RequiresProvidedRole).IsProvided
            If Not RowMatches(results, i + 2, SampleSizeTables.ResultLabel(field.Role), value, field.Units) Then Throw Invalid("Unexpected sizing result role or unit.")
            If Not available Then
                If value IsNot Nothing Then Throw Invalid("Event-only Cox estimates require blank enrollment and event fraction.")
            ElseIf field.Kind = SampleSizeResultFieldKind.Count Then
                If Not TypeOf value Is Integer OrElse CInt(value) <= 0 Then Throw Invalid("Invalid sizing count.")
            ElseIf Not (field.MayBeUnrepresentable AndAlso Object.Equals(value, SampleSizeUDFsReports.UnavailableAtScale)) AndAlso
                (Not TypeOf value Is Double OrElse Not SampleSizeScalarRequest.Finite(CDbl(value))) Then
                Throw Invalid("Invalid continuous sizing result.")
            End If
            values.Add(field.Role, value)
        Next
        ValidateAdvancedRelations(family, compiled.Request, values, results)
    End Sub

    Private Shared Sub ValidateAdvancedRelations(family As SampleSizeFamily, request As SampleSizeScalarRequest,
                                                 values As Dictionary(Of String, Object), results As Object(,))
        Dim input = request.Values
        Select Case family
            Case SampleSizeFamily.LogRank
                Dim ratio = CDbl(input(3).Value)
                Dim controlShare = ratio / (1.0R + ratio), experimentalShare = 1.0R / (1.0R + ratio)
                Dim fraction = controlShare * CDbl(input(1).Value) + experimentalShare * CDbl(input(2).Value)
                Dim initial = Math.Ceiling(CDbl(values("RequiredEvents")) / fraction)
                Dim experimental = CInt(values("NumberOfExperimental")), controls = CInt(values("NumberOfControls"))
                Dim initialExperimental = Math.Ceiling(initial / (1.0R + ratio))
                If CDbl(values("ControlAllocationProportion")) <> controlShare OrElse CDbl(values("ExperimentalAllocationProportion")) <> experimentalShare OrElse
                   CDbl(values("AverageEventProportion")) <> fraction OrElse initial > Integer.MaxValue OrElse
                   Not RowMatches(results, results.GetLength(0) - 1, "Initial enrollment", CInt(initial), "Subjects") OrElse
                   experimental < initialExperimental OrElse experimental > initialExperimental + 3.0R OrElse
                   controls <> Math.Ceiling(experimental * ratio) OrElse
                   CLng(controls) + experimental <> CInt(values("TotalNumberOfSubjects")) Then Throw Invalid("Inconsistent log-rank enrollment or allocation.")
            Case SampleSizeFamily.Cox
                Dim binary = request.Method = SampleSizePlanningMethod.CoxEventCountBinaryCovariate
                Dim scale = CDbl(input(1).Value)
                Dim variance = If(binary, (scale / (1.0R + scale)) * (1.0R / (1.0R + scale)), scale * scale)
                Dim logHazard = Math.Log(CDbl(input(0).Value))
                Dim expectedVariance As Object = If(Not binary AndAlso (Not SampleSizeScalarRequest.Finite(variance) OrElse variance = 0.0R),
                    CObj(SampleSizeUDFsReports.UnavailableAtScale), variance)
                If CDbl(values("LogHazardRatio")) <> logHazard OrElse Not Object.Equals(values("EffectiveVariance"), expectedVariance) OrElse
                   CDbl(values("RSquaredWithOtherCovariates")) <> CDbl(input(2).Value) Then Throw Invalid("Inconsistent Cox covariate summary.")
                If input(3).IsProvided Then
                    Dim fraction = CDbl(input(3).Value)
                    If CDbl(values("OverallEventProportion")) <> fraction OrElse
                       CInt(values("EstimatedNumberOfSubjects")) <> Math.Ceiling(CDbl(values("RequiredEvents")) / fraction) Then
                        Throw Invalid("Inconsistent Cox enrollment or event fraction.")
                    End If
                End If
            Case SampleSizeFamily.Icc
                Dim power = CDbl(values("AchievedPower"))
                If CInt(values("NumberOfSubjects")) < 2 OrElse CInt(values("NumberOfSubjects")) > 1000000 OrElse
                   CInt(values("NumberOfObservationsPerSubject")) <> CInt(input(2).Value) OrElse
                   CDbl(values("NullIcc")) <> CDbl(input(0).Value) OrElse CDbl(values("AlternativeIcc")) <> CDbl(input(1).Value) OrElse
                   power > 1.0R OrElse power + 4.0E-15R < request.TargetPower.Value Then Throw Invalid("Inconsistent ICC design or achieved power.")
            Case SampleSizeFamily.BlandAltman
                Dim achieved = values("AchievedHalfWidth")
                Dim pairs = CInt(values("NumberOfPairs"))
                Dim sd = CDbl(input(0).Value)
                ' The central t density is below .4. Thus t critical is above
                ' 1.25*(1-alpha). Use that and a lower bound on the width factor.
                Dim shapeBound = Math.Max(1.0R / Math.Sqrt(pairs), CDbl(input(2).Value) / Math.Sqrt(2.0R * (pairs - 1)))
                Dim unitsBound = (sd / Double.Epsilon) * (1.25R * (1.0R - request.Alpha)) * shapeBound
                Dim belowResolution = unitsBound <= 0.500000000000001R
                Dim validWidth = If(TypeOf achieved Is Double, CDbl(achieved) > 0.0R AndAlso CDbl(achieved) <= CDbl(input(1).Value),
                    belowResolution AndAlso Object.Equals(achieved, SampleSizeUDFsReports.UnavailableAtScale))
                If pairs < 3 OrElse pairs > 1000000 OrElse
                   CDbl(values("ExpectedSdOfDifferences")) <> CDbl(input(0).Value) OrElse
                   CDbl(values("DesiredHalfWidth")) <> CDbl(input(1).Value) OrElse
                   CDbl(values("LoAMultiplier")) <> CDbl(input(2).Value) OrElse
                   CDbl(values("Alpha")) <> request.Alpha OrElse Not validWidth Then
                    Throw Invalid("Inconsistent Bland–Altman precision design.")
                End If
        End Select
    End Sub

    Private Shared Function RowMatches(table As Object(,), row As Integer, label As String, value As Object, unit As String) As Boolean
        Return Object.Equals(table(row, 0), label) AndAlso Object.Equals(table(row, 1), value) AndAlso Object.Equals(table(row, 2), unit)
    End Function
End Class
