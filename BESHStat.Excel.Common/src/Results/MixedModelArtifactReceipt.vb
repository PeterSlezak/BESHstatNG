Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

''' <summary>Checks a detached mixed-model receipt against the prepared worksheet input.</summary>
Friend NotInheritable Class MixedModelArtifactReceipt
    Private Sub New()
    End Sub

    Friend Shared Function Matches(model As SpreadsheetModelInput, roles As MixedModelRangeRoles,
                                   request As MixedModelWorkflowRequest, options As MixedModelReportOptions,
                                   exclusions As IReadOnlyList(Of Integer), document As OutputDocument,
                                   Optional comparisonGroup As MixedModelReferenceColumn = Nothing,
                                   Optional advancedMmrm As Boolean = False) As Boolean
        If document Is Nothing Then Return False
        Dim lmm = request.Kind = MixedModelWorkflowKind.LMM
        Dim family = If(lmm, "lmm", "mmrm")
        Dim prefix = "table-" & family & "-"
        Dim tables = document.Artifacts.OfType(Of OutputTableArtifact)().ToDictionary(Function(table) table.Id, StringComparer.Ordinal)
        If tables.Keys.Any(Function(id) id <> "table-fitted-model-identity" AndAlso Not id.StartsWith(prefix, StringComparison.Ordinal)) Then Return False

        Dim summary = Cells(tables, prefix & "fit")
        Dim status = TryCast(Fact(summary, "Fit status"), String)
        Dim held = document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(
            Function(issue) issue.Code = family & ".unsafe-write" AndAlso issue.Severity = OutputDiagnosticSeverity.Fault)
        If status Is Nothing OrElse (status = "Converged") = held Then Return False
        If Not SameNumber(Fact(summary, "Included rows"), model.ObservationCount) OrElse
            Not SameNumber(Fact(summary, "Excluded rows"), exclusions.Count) Then Return False

        Dim omitted = Cells(tables, prefix & "exclusions")
        If exclusions.Count > 0 Then
            If omitted Is Nothing OrElse omitted.GetLength(0) <> exclusions.Count + 1 OrElse omitted.GetLength(1) < 1 Then Return False
            For i = 0 To exclusions.Count - 1
                If Not SameNumber(omitted(i + 1, 0), exclusions(i)) Then Return False
            Next
        ElseIf omitted IsNot Nothing Then
            Return False
        End If

        Dim names = request.FixedNames
        Dim fixedTable As OutputTableArtifact = Nothing
        Dim beta As Double() = Nothing
        If tables.TryGetValue(prefix & "fixed-effects", fixedTable) OrElse tables.TryGetValue(prefix & "fixed-estimates", fixedTable) Then
            Dim parsed = fixedTable.Model
            Dim values = parsed.Values
            Dim first = parsed.TitleRows + parsed.HeaderTopRows
            If values.GetLength(0) < first + names.Length OrElse values.GetLength(1) < 2 Then Return False
            ReDim beta(names.Length - 1)
            For j = 0 To names.Length - 1
                If Not SameText(values(first + j, 0), names(j)) OrElse Not ReadNumber(values(first + j, 1), beta(j)) Then Return False
            Next
        ElseIf Not held Then
            Return False
        End If

        Dim ordinary As Double(,) = Nothing, adjusted As Double(,) = Nothing
        If Not Covariance(Cells(tables, prefix & "fixed-covariance"), names, ordinary) OrElse
            Not Covariance(Cells(tables, prefix & "kr-fixed-covariance"), names, adjusted) Then Return False

        Dim observations = Cells(tables, prefix & "observations")
        Dim randomEffects = Cells(tables, prefix & "random-effects")
        If observations Is Nothing AndAlso Not held Then Return False
        If observations IsNot Nothing AndAlso Not ObservationAxis(observations, model, roles, request, lmm, held, randomEffects) Then Return False
        If lmm AndAlso randomEffects IsNot Nothing Then
            Dim subjects = roles.Subjects.Select(AddressOf SubjectKey).Distinct(StringComparer.Ordinal).ToArray()
            If randomEffects.GetLength(0) <> subjects.Length + 1 OrElse randomEffects.GetLength(1) <> 2 Then Return False
            Dim admitted As New HashSet(Of String)(subjects, StringComparer.Ordinal)
            For i = 1 To randomEffects.GetLength(0) - 1
                If Not admitted.Remove(SubjectKey(randomEffects(i, 0))) OrElse Not ReadNumber(randomEffects(i, 1), Nothing) Then Return False
            Next
        End If

        If advancedMmrm Then Return Not tables.Keys.Any(Function(id) id.StartsWith(prefix & "comparison-", StringComparison.Ordinal))
        Return ChoiceTables(tables, prefix, names, options, roles, request, comparisonGroup, held, beta, ordinary, adjusted, lmm)
    End Function

    Private Shared Function ObservationAxis(data As Object(,), model As SpreadsheetModelInput, roles As MixedModelRangeRoles,
                                            request As MixedModelWorkflowRequest, lmm As Boolean, held As Boolean,
                                            randomEffects As Object(,)) As Boolean
        Dim n = model.ObservationCount
        Dim names = request.FixedNames
        Dim subjectColumn = 2 + names.Length + If(lmm, 1, 0)
        Dim hasVisit = request.Data.CoreData.HasVisit
        Dim fittedColumn = subjectColumn + If(hasVisit, 2, 1)
        If data.GetLength(0) <> n + 1 OrElse data.GetLength(1) < fittedColumn OrElse
            Not SameText(data(0, 0), "Row ID") OrElse Not SameText(data(0, 1), request.ResponseKey) OrElse
            Not SameText(data(0, subjectColumn), request.SubjectKey) Then Return False
        If hasVisit AndAlso Not SameText(data(0, subjectColumn + 1), request.VisitKey) Then Return False
        For j = 0 To names.Length - 1
            If Not SameText(data(0, j + 2), names(j)) Then Return False
        Next
        If lmm AndAlso Not SameText(data(0, subjectColumn - 1), "Z: " & request.RandomNames(0)) Then Return False

        Dim x = model.DesignMatrix
        Dim y = model.Response
        Dim ids = request.Data.InputRowIds
        Dim subjects = roles.Subjects
        Dim visits = roles.Visits
        Dim hasFitted = data.GetLength(1) > fittedColumn AndAlso SameText(data(0, fittedColumn), "Fitted marginal")
        If Not held AndAlso Not hasFitted Then Return False
        Dim blups As New Dictionary(Of String, Double)(StringComparer.Ordinal)
        If lmm AndAlso Not held AndAlso randomEffects IsNot Nothing AndAlso randomEffects.GetLength(1) = 2 Then
            For i = 1 To randomEffects.GetLength(0) - 1
                Dim key = SubjectKey(randomEffects(i, 0))
                Dim value As Double
                If Not ReadNumber(randomEffects(i, 1), value) OrElse blups.ContainsKey(key) Then Return False
                blups.Add(key, value)
            Next
        End If

        Dim marginalResidual = HeaderIndex(data, If(lmm, "Residual marginal", "Residual"), fittedColumn + 1)
        Dim conditionalFit = HeaderIndex(data, "Fitted conditional", fittedColumn + 1)
        Dim conditionalResidual = HeaderIndex(data, "Residual conditional", fittedColumn + 1)
        If lmm AndAlso Not held AndAlso conditionalFit < 0 Then Return False
        For i = 0 To n - 1
            Dim row = i + 1
            If Not SameNumber(data(row, 0), ids(i)) OrElse Not SameNumber(data(row, 1), y(i)) OrElse
                Not SameSubject(data(row, subjectColumn), subjects(i)) Then Return False
            If hasVisit AndAlso Not SameNumber(data(row, subjectColumn + 1), visits(i)) Then Return False
            If lmm AndAlso Not SameNumber(data(row, subjectColumn - 1), 1) Then Return False
            For j = 0 To names.Length - 1
                If Not SameNumber(data(row, j + 2), x(i, j)) Then Return False
            Next
            If held Then Continue For

            Dim marginal As Double
            If Not ReadNumber(data(row, fittedColumn), marginal) OrElse
                (marginalResidual >= 0 AndAlso Not Near(data(row, marginalResidual), y(i) - marginal)) Then Return False
            If lmm Then
                Dim conditional As Double, blup As Double
                If Not ReadNumber(data(row, conditionalFit), conditional) OrElse
                    (conditionalResidual >= 0 AndAlso Not Near(data(row, conditionalResidual), y(i) - conditional)) OrElse
                    (blups.Count > 0 AndAlso (Not blups.TryGetValue(SubjectKey(subjects(i)), blup) OrElse
                        Not Near(conditional, marginal + blup))) Then Return False
            End If
        Next
        Return True
    End Function

    Private Shared Function ChoiceTables(tables As Dictionary(Of String, OutputTableArtifact), prefix As String, names As String(),
                                         options As MixedModelReportOptions, roles As MixedModelRangeRoles, request As MixedModelWorkflowRequest,
                                         group As MixedModelReferenceColumn, held As Boolean, beta As Double(),
                                         ordinary As Double(,), adjusted As Double(,), lmm As Boolean) As Boolean
        Dim catalog = Cells(tables, prefix & "post-fit-choices")
        Dim choicePrefix = prefix & If(lmm, "population-mean-", "comparison-")
        Dim count = tables.Keys.Where(Function(id) id.StartsWith(choicePrefix, StringComparison.Ordinal)).Count()
        If catalog Is Nothing OrElse catalog.GetLength(1) <> 4 OrElse catalog.GetLength(0) <> count + 1 OrElse
            count > If(lmm, 1, MixedModelPostFitComparisons.MaximumChoices) Then Return False
        If held Then Return count = 0
        If lmm AndAlso count <> 1 Then Return False
        Dim methods = request.Decision.EffectiveInference
        Dim groupValues = group?.Values
        Dim visits = roles.Visits
        For i = 0 To count - 1
            Dim id = choicePrefix & i.ToString(CultureInfo.InvariantCulture)
            If Not SameText(catalog(i + 1, 0), id) Then Return False
            Dim choice = Cells(tables, id)
            If choice Is Nothing OrElse choice.GetLength(1) <> 2 OrElse choice.GetLength(0) <= names.Length Then Return False
            Dim kind = TryCast(Fact(choice, "Kind"), String)
            Dim status = TryCast(Fact(choice, "Status"), String)
            Dim label = TryCast(Fact(choice, "Label"), String)
            If label Is Nothing OrElse Not SameText(catalog(i + 1, 1), label) OrElse Not SameText(catalog(i + 1, 2), kind) OrElse
                Not SameText(catalog(i + 1, 3), status) OrElse (status <> "Available" AndAlso status <> "InferenceUnavailable") OrElse
                Not SameNumber(Fact(choice, "Alpha"), options.Alpha) OrElse Not SameText(Fact(choice, "Inference"), methods.ToString()) Then Return False
            If lmm Then
                If kind <> "PopulationMean" OrElse Not Object.Equals(Fact(choice, "Subject BLUP applied"), False) Then Return False
            ElseIf Not ComparisonProfiles(choice, kind, visits, groupValues) Then
                Return False
            End If
            Dim linear(names.Length - 1) As Double
            For j = 0 To names.Length - 1
                Dim row = choice.GetLength(0) - names.Length + j
                If Not SameText(choice(row, 0), "L: " & names(j)) OrElse Not ReadNumber(choice(row, 1), linear(j)) Then Return False
            Next
            If Not Near(Fact(choice, "Estimate"), MixedModelPostEstimation.LinearEstimate(linear, beta)) Then Return False
            If ordinary IsNot Nothing AndAlso Not Near(Fact(choice, "Model-based variance"),
                MixedModelPostEstimation.LinearCombinationVariance(linear, ordinary)) Then Return False
            If status = "Available" Then
                Dim expected = If(methods = MixedModelFixedInferenceMethod.KenwardRoger, adjusted, ordinary)
                If expected IsNot Nothing AndAlso Not Near(Fact(choice, "Inference variance"),
                    MixedModelPostEstimation.LinearCombinationVariance(linear, expected)) Then Return False
                Dim p As Double, df As Double
                If Not ReadNumber(Fact(choice, "Two-sided p"), p) OrElse p < 0 OrElse p > 1 Then Return False
                If methods <> MixedModelFixedInferenceMethod.WaldNormal AndAlso
                    (Not ReadNumber(Fact(choice, "Denominator df"), df) OrElse df <= 0) Then Return False
            ElseIf Fact(choice, "Two-sided p") IsNot Nothing Then
                Return False
            End If
        Next
        Return True
    End Function

    Private Shared Function ComparisonProfiles(choice As Object(,), kind As String, visits As Double(), groups As Double()) As Boolean
        Dim firstVisit As Double, comparatorVisit As Double, firstGroup As Double, comparatorGroup As Double
        If Not ReadNumber(Fact(choice, "First visit"), firstVisit) OrElse
            Not ReadNumber(Fact(choice, "Comparator visit"), comparatorVisit) Then Return False
        If groups IsNot Nothing AndAlso (Not ReadNumber(Fact(choice, "First group code"), firstGroup) OrElse
            Not ReadNumber(Fact(choice, "Comparator group code"), comparatorGroup)) Then Return False
        If kind = "GroupDifference" Then
            If groups Is Nothing OrElse firstGroup = comparatorGroup OrElse firstVisit <> comparatorVisit Then Return False
        ElseIf kind = "VisitChange" Then
            If firstGroup <> comparatorGroup OrElse firstVisit = comparatorVisit Then Return False
        Else
            Return False
        End If
        Dim firstCount = MixedModelPostEstimation.CountProfileRows(visits, groups, firstVisit, firstGroup, Nothing)
        Dim comparatorCount = MixedModelPostEstimation.CountProfileRows(visits, groups, comparatorVisit, comparatorGroup, Nothing)
        Return firstCount > 0 AndAlso comparatorCount > 0 AndAlso SameNumber(Fact(choice, "First profile retained rows"), firstCount) AndAlso
            SameNumber(Fact(choice, "Comparator retained rows"), comparatorCount)
    End Function

    Private Shared Function Covariance(cells As Object(,), names As String(), ByRef result As Double(,)) As Boolean
        If cells Is Nothing Then Return True
        If cells.GetLength(0) <> names.Length + 1 OrElse cells.GetLength(1) <> names.Length + 1 Then Return False
        ReDim result(names.Length - 1, names.Length - 1)
        For i = 0 To names.Length - 1
            If Not SameText(cells(i + 1, 0), names(i)) OrElse Not SameText(cells(0, i + 1), names(i)) Then Return False
            For j = 0 To names.Length - 1
                If Not ReadNumber(cells(i + 1, j + 1), result(i, j)) Then Return False
            Next
        Next
        Return True
    End Function

    Private Shared Function Cells(tables As Dictionary(Of String, OutputTableArtifact), id As String) As Object(,)
        Dim table As OutputTableArtifact = Nothing
        Return If(tables.TryGetValue(id, table), table.Model.Values, Nothing)
    End Function

    Private Shared Function Fact(cells As Object(,), key As String) As Object
        If cells Is Nothing OrElse cells.GetLength(1) <> 2 Then Return Nothing
        For i = 1 To cells.GetLength(0) - 1
            If SameText(cells(i, 0), key) Then Return cells(i, 1)
        Next
        Return Nothing
    End Function

    Private Shared Function HeaderIndex(cells As Object(,), key As String, first As Integer) As Integer
        For j = first To cells.GetLength(1) - 1
            If SameText(cells(0, j), key) Then Return j
        Next
        Return -1
    End Function

    Private Shared Function SubjectKey(value As Object) As String
        Return Convert.ToString(value, CultureInfo.InvariantCulture)
    End Function

    Private Shared Function SameSubject(value As Object, expected As Object) As Boolean
        If TypeOf expected Is String Then Return SameText(value, DirectCast(expected, String))
        Dim numeric As Double
        Return ReadNumber(expected, numeric) AndAlso SameNumber(value, numeric)
    End Function

    Private Shared Function SameText(value As Object, expected As String) As Boolean
        Return TypeOf value Is String AndAlso String.Equals(DirectCast(value, String), expected, StringComparison.Ordinal)
    End Function

    Private Shared Function SameNumber(value As Object, expected As Double) As Boolean
        Dim numeric As Double
        Return ReadNumber(value, numeric) AndAlso numeric = expected
    End Function

    Private Shared Function Near(value As Object, expected As Double) As Boolean
        Dim numeric As Double
        Return ReadNumber(value, numeric) AndAlso MixedModelWorkflowPolicy.Finite(expected) AndAlso
            Math.Abs(numeric - expected) <= 1.0E-10R * Math.Max(1.0R, Math.Abs(expected))
    End Function

    Private Shared Function ReadNumber(value As Object, ByRef numeric As Double) As Boolean
        If Not (TypeOf value Is Double OrElse TypeOf value Is Integer OrElse TypeOf value Is Long) Then Return False
        numeric = Convert.ToDouble(value, CultureInfo.InvariantCulture)
        Return MixedModelWorkflowPolicy.Finite(numeric)
    End Function
End Class
