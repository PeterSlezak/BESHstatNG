Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Multivariate

Public NotInheritable Class DiscriminantReport
    Public Const SettingsTableId As String = "discriminant-settings"
    Public Const GroupsTableId As String = "discriminant-groups"
    Public Const DataTableId As String = "discriminant-data"
    Public Const RowsTableId As String = "discriminant-source-rows"
    Public Const RolesTableId As String = "discriminant-source-columns"
    Public Const TrainingCasesTableId As String = "discriminant-training-cases"
    Public Const ValidationCasesTableId As String = "discriminant-validation-cases"
    Public Const TrainingScoresTableId As String = "discriminant-training-scores"
    Public Const ValidationScoresTableId As String = "discriminant-validation-scores"
    Public Const CanonicalScoresTableId As String = "discriminant-canonical-scores"
    Public Const PerformanceTableId As String = "discriminant-performance"
    Public Const StatusTableId As String = "discriminant-fit-status"

    Private Sub New()
    End Sub

    Friend Shared Function Create(fit As DiscriminantAnalysis, input As DiscriminantInputReview, projection As MultivariateDiscriminantProjection,
                                  sourceData(,) As Object, sourceGroups() As Object, requestedRows As Integer, requestedColumns As Integer,
                                  cancellation As CancellationToken) As OutputDocument
        Dim artifacts As New List(Of OutputArtifact)
        Dim covarianceOrdinal As Integer = 0
        Dim undefinedValues As Boolean
        For Each table In fit.WrapResultsPortable(cancellation)
            cancellation.ThrowIfCancellationRequested()
            Dim model = table.ToOutputModel()
            Dim title = CStr(model.Values(0, 0))
            For r = 0 To model.Values.GetUpperBound(0)
                cancellation.ThrowIfCancellationRequested()
                For c = 0 To model.Values.GetUpperBound(1)
                    Dim value = model.Values(r, c)
                    If TypeOf value Is Double AndAlso Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(CDbl(value)) Then
                        model.Values(r, c) = Nothing
                        undefinedValues = True
                    End If
                Next
            Next
            artifacts.Add(New OutputTableArtifact(TableId(title, covarianceOrdinal), model, title))
        Next
        Dim requestedRidge = projection.Request.Options.Regularization
        Dim effectiveRidge = If(fit.PooledRegularizationUsed, fit.GroupStatistics.Max(Function(item) item.RegularizationUsed))
        Dim validationRidge = fit.ValidationMaximumRegularizationUsed
        artifacts.Add(FitStatus(projection, requestedRidge, effectiveRidge, validationRidge))
        artifacts.Add(Performance(fit))
        artifacts.Add(SourceSummary(input, requestedRows, requestedColumns))
        artifacts.Add(SourceColumns(input))
        artifacts.Add(SourceRows(projection, cancellation))
        Dim data = projection.Request.DataTable(sourceData, sourceGroups)
        artifacts.Add(CreateTable(DataTableId, projection.Request.DataSection.SheetName, data))

        Dim scoreLabels = projection.Classes.Select(Function(label) "Score[" & label & "]").ToArray()
        artifacts.Add(Scores(TrainingScoresTableId, "Training Raw Classification Scores", fit.TrainingClassification.RawScores,
                             projection.Training.Cases, scoreLabels, cancellation))
        If projection.Validation IsNot Nothing Then
            artifacts.Add(Scores(ValidationScoresTableId, "Validation Raw Classification Scores", fit.ValidationClassification.RawScores,
                                 projection.Validation.Cases, scoreLabels, cancellation))
        End If
        If fit.CanonicalScores IsNot Nothing AndAlso projection.CanonicalFunctions.Count > 0 Then
            Dim functions = Enumerable.Range(1, projection.CanonicalFunctions.Count).
                Select(Function(i) "Function " & i.ToString(CultureInfo.InvariantCulture)).ToArray()
            artifacts.Add(Scores(CanonicalScoresTableId, "Training Canonical Scores", fit.CanonicalScores,
                                 projection.Training.Cases, functions, cancellation))
        End If

        If requestedRows > input.Source.RowCount Then
            AddWarning(artifacts, "input-truncated", "Only the authorized prefix of complete worksheet rows was fitted.")
        End If
        If input.ExcludedRows.Count > 0 Then
            AddWarning(artifacts, "rows-excluded", "Rows without a class or a predictor were excluded. See the worksheet row map.")
        End If
        If effectiveRidge > requestedRidge OrElse validationRidge.GetValueOrDefault() > requestedRidge Then
            AddWarning(artifacts, "regularization-adjusted", "A scoring covariance needed additional regularization. See the effective amounts in Discriminant Fit Status.")
        End If
        If fit.PooledRegularizationUsed.GetValueOrDefault() > 0.0 AndAlso projection.CanonicalFunctions.Count > 0 Then
            AddWarning(artifacts, "canonical-regularized", "Canonical statistics use the fitted pooled covariance with its effective ridge. Interpret them as regularized diagnostics.")
        End If
        If projection.Request.Options.Method = DiscriminantAnalysisMethod.Linear AndAlso projection.CanonicalFunctions.Count = 0 Then
            AddWarning(artifacts, "canonical-unavailable", "The model resolved no positive canonical roots.")
        End If
        If undefinedValues Then
            AddWarning(artifacts, "diagnostics-unavailable", "Undefined values, including class rates without observations, are shown as blank cells.")
        End If
        cancellation.ThrowIfCancellationRequested()
        Return New OutputDocument(artifacts)
    End Function

    Private Shared Function TableId(title As String, ByRef covarianceOrdinal As Integer) As String
        Select Case title
            Case "Discriminant Analysis Settings" : Return SettingsTableId
            Case "Group Summary" : Return GroupsTableId
            Case "Group Means (Original Scale)" : Return "discriminant-means-original"
            Case "Group Means (Working Analysis Scale)" : Return "discriminant-means-working"
            Case "Preprocessing Constants" : Return "discriminant-preprocessing"
            Case "Pooled Covariance Matrix (Working Scale)" : Return "discriminant-pooled-covariance"
            Case "Linear Classification Functions (Original Input Scale)" : Return "discriminant-linear-functions"
            Case "Canonical Discriminant Functions Summary" : Return "discriminant-canonical-summary"
            Case "Canonical Coefficients (Working Scale)" : Return "discriminant-canonical-coefficients"
            Case "Group Centroids in Canonical Space" : Return "discriminant-canonical-centroids"
            Case "Training Classification Matrix (Resubstitution)" : Return "discriminant-training-confusion"
            Case "Training Casewise Classification" : Return TrainingCasesTableId
            Case "Validation Casewise Classification" : Return ValidationCasesTableId
            Case "Rows Removed by Missing-Value Policy" : Return "discriminant-exclusions"
        End Select
        If title.StartsWith("Validation Classification Matrix", StringComparison.Ordinal) Then Return "discriminant-validation-confusion"
        If title.StartsWith("Within-Group Covariance Matrix [", StringComparison.Ordinal) Then
            covarianceOrdinal += 1
            Return "discriminant-class-covariance-" & covarianceOrdinal.ToString(CultureInfo.InvariantCulture)
        End If
        Throw New InvalidOperationException("The discriminant analysis report has an unrecognized section.")
    End Function

    Private Shared Function FitStatus(projection As MultivariateDiscriminantProjection, requestedRidge As Double,
                                      effectiveRidge As Double, validationRidge As Double?) As OutputTableArtifact
        Dim settings = projection.ValidationRequest
        Dim effectiveSeed = projection.EffectiveValidationSeed
        Dim seedOrigin = "Not applicable"
        If effectiveSeed.HasValue Then
            seedOrigin = If(settings.HasExplicitSeed, "Explicit", If(settings.ConfiguredSeed.HasValue, "Configured", "Generated"))
        End If
        Dim covariance = If(projection.Request.Options.Method = DiscriminantAnalysisMethod.Linear, "Pooled", "Class-specific")
        Return CreateTable(StatusTableId, "Discriminant Fit Status", {
            {"Measure", "Value"},
            {"Scoring covariance", covariance},
            {"Requested ridge", requestedRidge},
            {"Maximum ridge used for fitted classification", effectiveRidge},
            {"Maximum ridge used during validation", validationRidge},
            {"Effective validation seed", effectiveSeed},
            {"Validation seed source", seedOrigin},
            {"Resolved canonical functions", If(covariance = "Pooled", CType(projection.CanonicalFunctions.Count, Object), Nothing)}
        })
    End Function

    Private Shared Function Performance(fit As DiscriminantAnalysis) As OutputTableArtifact
        Dim validation = fit.ValidationClassification?.Confusion
        Dim values(If(validation Is Nothing, 1, 2), 5) As Object
        Dim headers = {"Population", "Observations", "Correct", "Incorrect", "Accuracy", "Misclassification"}
        For j = 0 To headers.Length - 1
            values(0, j) = headers(j)
        Next
        AddPerformance(values, 1, "Training (resubstitution)", fit.TrainingClassification.Confusion)
        If validation IsNot Nothing Then AddPerformance(values, 2, "Validation (held-out observations)", validation)
        Return CreateTable(PerformanceTableId, "Classification Performance", values)
    End Function

    Private Shared Sub AddPerformance(values(,) As Object, row As Integer, population As String, confusion As DiscriminantConfusionMatrix)
        Dim total = confusion.RowTotals.Sum()
        Dim correct As Double
        For i = 0 To confusion.ClassLabels.Length - 1
            correct += confusion.Counts(i, i)
        Next
        values(row, 0) = population
        values(row, 1) = total
        values(row, 2) = correct
        values(row, 3) = total - correct
        If total > 0 Then
            values(row, 4) = confusion.OverallAccuracy
            values(row, 5) = (total - correct) / total
        End If
    End Sub

    Private Shared Function SourceSummary(input As DiscriminantInputReview, requestedRows As Integer,
                                          requestedColumns As Integer) As OutputTableArtifact
        Dim frame = input.Source
        Return CreateTable("discriminant-source", "Source and Admitted Dimensions", {
            {"Measure", "Value"},
            {"Source workbook", If(String.IsNullOrWhiteSpace(frame.WorkbookName), "Unavailable", frame.WorkbookName)},
            {"Source worksheet", frame.WorksheetName}, {"Admitted range", frame.SourceAddress},
            {"Requested worksheet rows", requestedRows}, {"Requested worksheet columns", requestedColumns},
            {"Admitted worksheet rows", frame.RowCount}, {"Admitted worksheet columns", frame.ColumnCount},
            {"Headings", input.Request.FirstRowSkipped}, {"Selected predictors", input.Matrix.ColumnCount},
            {"Retained observations", input.RetainedRows.Count}, {"Excluded observations", input.ExcludedRows.Count}
        })
    End Function

    Private Shared Function SourceColumns(input As DiscriminantInputReview) As OutputTableArtifact
        Dim predictors = input.Matrix.Columns
        Dim values(predictors.Count + If(input.LabelColumn Is Nothing, 1, 2), 4) As Object
        values(0, 0) = "Role"
        values(0, 1) = "Predictor order"
        values(0, 2) = "Heading"
        values(0, 3) = "Selection column"
        values(0, 4) = "Worksheet column"
        AddRole(values, 1, "Class", Nothing, input.GroupingColumn)
        For i = 0 To predictors.Count - 1
            AddRole(values, i + 2, "Predictor", i + 1, predictors(i))
        Next
        If input.LabelColumn IsNot Nothing Then AddRole(values, predictors.Count + 2, "Observation label", Nothing, input.LabelColumn)
        Return CreateTable(RolesTableId, "Worksheet Role Columns", values)
    End Function

    Private Shared Sub AddRole(values(,) As Object, row As Integer, role As String, ordinal As Integer?, column As SpreadsheetFrameColumn)
        values(row, 0) = role
        values(row, 1) = ordinal
        values(row, 2) = column.Name
        values(row, 3) = column.SelectedColumn
        If column.WorksheetColumn > 0 Then values(row, 4) = column.WorksheetColumn
    End Sub

    Private Shared Function SourceRows(projection As MultivariateDiscriminantProjection, cancellation As CancellationToken) As OutputTableArtifact
        Dim values(projection.Observations.Count, 4) As Object
        values(0, 0) = "Analysis input row"
        values(0, 1) = "Worksheet row"
        values(0, 2) = "Retained observation"
        values(0, 3) = "Excluded observation"
        values(0, 4) = "Label"
        For i = 0 To projection.Observations.Count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim item = projection.Observations(i)
            values(i + 1, 0) = item.InputOrdinal
            values(i + 1, 1) = item.SourceRowId
            values(i + 1, 2) = item.ActiveOrdinal
            values(i + 1, 3) = item.RemovedOrdinal
            values(i + 1, 4) = item.SourceLabel
        Next
        Return CreateTable(RowsTableId, "Worksheet Rows and Analysis Ordinals", values)
    End Function

    Private Shared Function Scores(id As String, title As String, values(,) As Double,
                                   cases As IReadOnlyList(Of MultivariateDiscriminantCase), columns() As String,
                                   cancellation As CancellationToken) As OutputTableArtifact
        Dim grid(cases.Count, columns.Length + 2) As Object
        grid(0, 0) = "Analysis input row"
        grid(0, 1) = "Worksheet row"
        grid(0, 2) = "Validation fold"
        For j = 0 To columns.Length - 1
            grid(0, j + 3) = columns(j)
        Next
        For i = 0 To cases.Count - 1
            cancellation.ThrowIfCancellationRequested()
            grid(i + 1, 0) = cases(i).CoreInputOrdinal
            grid(i + 1, 1) = cases(i).SourceRowId
            grid(i + 1, 2) = cases(i).Fold
            For j = 0 To columns.Length - 1
                grid(i + 1, j + 3) = values(i, j)
            Next
        Next
        Return CreateTable(id, title, grid)
    End Function

    Private Shared Function CreateTable(id As String, title As String, values(,) As Object) As OutputTableArtifact
        Dim titled(values.GetLength(0), values.GetUpperBound(1)) As Object
        titled(0, 0) = title
        Array.Copy(values, 0, titled, values.GetLength(1), values.Length)
        Return New OutputTableArtifact(id, New ResultTableOutputModel(titled, titleRows:=1, headerTopRows:=1, headerLeftColumns:=1), title)
    End Function

    Private Shared Sub AddWarning(artifacts As List(Of OutputArtifact), code As String, message As String)
        artifacts.Add(New OutputDiagnosticArtifact("discriminant-warning-" & code, OutputDiagnosticSeverity.Warning, "discriminant." & code, message))
    End Sub
End Class
