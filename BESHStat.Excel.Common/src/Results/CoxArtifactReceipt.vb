Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.survival

Friend NotInheritable Class CoxArtifactReceipt
    Private Const BaselineId As String = "table-cox-baseline"
    Private Const ObservationsId As String = "table-cox-observations"
    Private Const ProfilesId As String = "table-cox-profile-predictions"
    Private Const VerticesId As String = "table-cox-survival-vertices"

    Private Sub New()
    End Sub

    Friend Shared Function Validate(input As PreparedCoxInput, request As CoxPredictionRequest, document As OutputDocument,
                                    cancellation As CancellationToken) As Boolean
        cancellation.ThrowIfCancellationRequested()
        If input Is Nothing OrElse document Is Nothing Then Return False
        Dim tables = document.Artifacts.OfType(Of OutputTableArtifact)().
            Where(Function(table) table.Id.StartsWith("table-cox-", StringComparison.Ordinal)).
            ToDictionary(Function(table) table.Id, StringComparer.Ordinal)
        Dim plot = document.Artifacts.OfType(Of OutputPlotArtifact)().SingleOrDefault(
            Function(item) item.Id = CoxSurvivalArtifacts.PlotId)
        Dim records = CoxWorkflowPolicy.BuildExpandedRecords(input.Roles.Input, Nothing)
        Dim stratified = input.Roles.Input.Strata IsNot Nothing
        Dim strata = records.GroupBy(Function(row) row.Stratum, StringComparer.Ordinal).ToArray()
        Dim names = input.Model.PredictorNames.ToArray()
        If Not ExclusionsMatch(tables, input.Roles.Omissions) OrElse Not StrataMatch(tables, strata, stratified) OrElse
           Not ResidualsMatch(tables, records, stratified, names) Then Return False
        Dim coefficients As OutputTableArtifact = Nothing
        If Not tables.TryGetValue("table-cox-coefficients", coefficients) Then
            Return Not tables.ContainsKey(ObservationsId) AndAlso Not tables.ContainsKey(BaselineId) AndAlso
                Not tables.ContainsKey(ProfilesId) AndAlso Not tables.ContainsKey(VerticesId) AndAlso plot Is Nothing AndAlso
                document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(item) item.Code = CoxAnalysisResult.UnsafeWriteCode)
        End If
        Dim observations As OutputTableArtifact = Nothing
        If tables.TryGetValue(ObservationsId, observations) Then
            If Not SameTable(observations, CoxSurvivalArtifacts.ObservationTable(input)) Then Return False
        ElseIf Not document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(item) item.Code = "cox.observations.budget") Then
            Return False
        End If
        Dim coefficientModel = coefficients.Model
        If coefficientModel.HeaderTopRows <> 1 OrElse coefficientModel.TitleRows <> 0 OrElse coefficientModel.FooterRows <> 1 OrElse
           coefficients.ColumnCount <> 8 OrElse coefficients.RowCount <> names.Length + 2 Then Return False
        Dim beta(names.Length - 1) As Double
        For row = 0 To names.Length - 1
            If Not Object.Equals(coefficientModel.Values(row + 1, 0), names(row)) OrElse
               Not FiniteDouble(coefficientModel.Values(row + 1, 1), beta(row)) Then Return False
        Next
        Dim baseline As OutputTableArtifact = Nothing
        If Not tables.TryGetValue(BaselineId, baseline) Then
            Dim warning = document.Artifacts.OfType(Of OutputDiagnosticArtifact)().FirstOrDefault(
                Function(item) item.Code = "cox.baseline.budget" OrElse item.Code = "cox.baseline.unavailable")
            If warning Is Nothing OrElse tables.ContainsKey(ProfilesId) OrElse tables.ContainsKey(VerticesId) Then Return False
            Dim availability = If(warning.Code = "cox.baseline.budget", ChartAvailability.TransportUnavailable, ChartAvailability.ScientificUnavailable)
            Return SamePlot(plot, CoxSurvivalArtifacts.UnavailablePlot(availability, warning.Message, cancellation))
        End If
        Dim curves = ReadBaseline(baseline, strata, stratified, cancellation)
        If curves Is Nothing Then Return False
        Dim snapshot As CoxStratifiedPrediction
        Try
            snapshot = New CoxStratifiedPrediction(beta, curves.ToDictionary(Function(item) CObj(item.Key), Function(item) item.Value))
        Catch ex As ArgumentException
            Return False
        End Try
        ' Recheck profile computations on the captured baseline without invoking the optimizer.
        Dim expected = tables.Values.Where(Function(item) item.Id <> ProfilesId AndAlso item.Id <> VerticesId).Cast(Of OutputArtifact)().ToList()
        Dim profiles As RegressionPredictionRows = Nothing
        Dim labels As String() = Nothing
        If request IsNot Nothing Then
            CoxSurvivalArtifacts.CaptureProfiles(expected, input, snapshot, curves, request, profiles, labels, cancellation)
        End If
        CoxSurvivalArtifacts.AppendVertices(expected, snapshot, curves, strata.Select(Function(group) group.Key),
                                           stratified, profiles, labels, cancellation)
        For Each role In {ProfilesId, VerticesId}
            Dim actual As OutputTableArtifact = Nothing
            tables.TryGetValue(role, actual)
            Dim rebuilt = expected.OfType(Of OutputTableArtifact)().SingleOrDefault(Function(item) item.Id = role)
            If Not SameTable(actual, rebuilt) Then Return False
        Next
        If Not SamePlot(plot, expected.OfType(Of OutputPlotArtifact)().Single()) Then Return False
        Dim codes = document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Select(Function(item) item.Code).ToArray()
        Return expected.OfType(Of OutputDiagnosticArtifact)().All(Function(item) codes.Contains(item.Code, StringComparer.Ordinal))
    End Function

    Private Shared Function SamePlot(left As OutputPlotArtifact, right As OutputPlotArtifact) As Boolean
        Return left IsNot Nothing AndAlso left.ReferenceKey = right.ReferenceKey AndAlso left.Caption = right.Caption AndAlso
            left.Description = right.Description AndAlso left.Purpose = right.Purpose AndAlso left.Data IsNot Nothing AndAlso
            left.Data.Kind = right.Data.Kind AndAlso left.Data.Available = right.Data.Available AndAlso
            left.Data.TransportAvailable = right.Data.TransportAvailable AndAlso left.Data.Diagnostic = right.Data.Diagnostic AndAlso
            left.Data.TransportDiagnostic = right.Data.TransportDiagnostic AndAlso left.Data.Payload = right.Data.Payload AndAlso
            left.Data.GeometryPayload = right.Data.GeometryPayload AndAlso left.Data.Sources.Count = 0
    End Function

    Private Shared Function ExclusionsMatch(tables As Dictionary(Of String, OutputTableArtifact), omissions As IReadOnlyList(Of LinearModelOmission)) As Boolean
        Dim table As OutputTableArtifact = Nothing
        If Not tables.TryGetValue("table-cox-exclusions", table) Then Return omissions.Count = 0
        Dim model = table.Model
        If model.RowCount <> omissions.Count + 1 OrElse model.ColumnCount <> 2 OrElse
           model.HeaderTopRows <> 1 OrElse model.TitleRows <> 0 OrElse model.FooterRows <> 0 Then Return False
        Dim values = model.Values
        For i = 0 To omissions.Count - 1
            If Not Object.Equals(values(i + 1, 0), omissions(i).Row.WorksheetRow) OrElse
               Not Object.Equals(values(i + 1, 1), omissions(i).Reason) Then Return False
        Next
        Return True
    End Function

    Private Shared Function StrataMatch(tables As Dictionary(Of String, OutputTableArtifact), strata As IGrouping(Of String, SurvivalRecord)(),
                                       stratified As Boolean) As Boolean
        Dim table As OutputTableArtifact = Nothing
        If Not tables.TryGetValue("table-cox-strata", table) Then Return False
        Dim model = table.Model
        If model.RowCount <> strata.Length + 1 OrElse model.ColumnCount <> 4 OrElse
           model.HeaderTopRows <> 1 OrElse model.TitleRows <> 0 OrElse model.FooterRows <> 0 Then Return False
        Dim values = model.Values
        For i = 0 To strata.Length - 1
            Dim group = strata(i)
            Dim events = group.Count(Function(row) row.Censorship = 1)
            If Not Object.Equals(values(i + 1, 0), CoxSurvivalArtifacts.DisplayLabel(group.Key, stratified)) OrElse
               Not Object.Equals(values(i + 1, 1), group.Count()) OrElse Not Object.Equals(values(i + 1, 2), events) OrElse
               Not Object.Equals(values(i + 1, 3), group.Count() - events) Then Return False
        Next
        Return True
    End Function

    Private Shared Function ReadBaseline(table As OutputTableArtifact, strata As IGrouping(Of String, SurvivalRecord)(),
                                         stratified As Boolean, cancellation As CancellationToken) As Dictionary(Of String, Double(,))
        Dim model = table.Model
        If model.ColumnCount <> 4 OrElse model.HeaderTopRows <> 1 OrElse model.TitleRows <> 0 OrElse model.FooterRows <> 1 Then Return Nothing
        Dim values = model.Values
        Dim lastDataRow = model.RowCount - model.FooterRows - 1
        Dim index As Integer = 1
        Dim output As New Dictionary(Of String, Double(,))(StringComparer.Ordinal)
        For Each group In strata
            cancellation.ThrowIfCancellationRequested()
            Dim terminal = group.Max(Function(row) row.Time)
            Dim times = group.Where(Function(row) row.Censorship = 1).Select(Function(row) row.Time).
                Append(terminal).Distinct().OrderBy(Function(time) time).ToArray()
            Dim points(times.Length - 1, 2) As Double
            Dim label = CoxSurvivalArtifacts.DisplayLabel(group.Key, stratified)
            For row = 0 To times.Length - 1
                If index > lastDataRow OrElse Not Object.Equals(values(index, 0), label) OrElse
                   Not Object.Equals(values(index, 1), times(row)) OrElse
                   Not FiniteDouble(values(index, 2), points(row, 2)) OrElse
                   Not FiniteDouble(values(index, 3), points(row, 1)) OrElse
                   points(row, 1) <> Math.Exp(-points(row, 2)) Then Return Nothing
                points(row, 0) = times(row)
                index += 1
            Next
            output.Add(group.Key, points)
        Next
        Return If(index = lastDataRow + 1, output, Nothing)
    End Function

    Private Shared Function ResidualsMatch(tables As Dictionary(Of String, OutputTableArtifact), records As List(Of SurvivalRecord),
                                           stratified As Boolean, names As String()) As Boolean
        Dim observations = CoxAnalysisResult.ResidualOrder(records, False)
        Dim events = CoxAnalysisResult.ResidualOrder(records, True)
        For Each id In {"martingale", "deviance", "cox-snell", "score", "schoenfeld", "scaled-schoenfeld", "dfbeta", "dfbetas"}
            Dim table As OutputTableArtifact = Nothing
            If Not tables.TryGetValue("table-cox-" & id, table) Then Continue For
            Dim rows = If(id = "schoenfeld" OrElse id = "scaled-schoenfeld", events, observations)
            Dim columns = If(id = "martingale" OrElse id = "deviance" OrElse id = "cox-snell", {id}, names)
            Dim model = table.Model
            If model.RowCount <> rows.Length + 2 OrElse model.ColumnCount <> columns.Length + 4 OrElse
               model.HeaderTopRows <> 1 OrElse model.TitleRows <> 0 OrElse model.FooterRows <> 1 Then Return False
            Dim values = model.Values
            For c = 0 To columns.Length - 1
                If Not Object.Equals(values(0, c + 4), columns(c)) Then Return False
            Next
            For i = 0 To rows.Length - 1
                Dim record = rows(i)
                If Not Object.Equals(values(i + 1, 0), record.Index) OrElse Not Object.Equals(values(i + 1, 1), record.Time) OrElse
                   Not Object.Equals(values(i + 1, 2), record.Censorship) OrElse
                   Not Object.Equals(values(i + 1, 3), If(stratified, record.Stratum, Nothing)) Then Return False
            Next
        Next
        Return True
    End Function

    Private Shared Function SameTable(left As OutputTableArtifact, right As OutputTableArtifact) As Boolean
        If left Is Nothing OrElse right Is Nothing Then Return left Is right
        Dim expected = left.Model
        Dim actual = right.Model
        Return expected.RowCount = actual.RowCount AndAlso expected.ColumnCount = actual.ColumnCount AndAlso
            expected.HeaderTopRows = actual.HeaderTopRows AndAlso expected.HeaderLeftColumns = actual.HeaderLeftColumns AndAlso
            expected.TitleRows = actual.TitleRows AndAlso expected.FooterRows = actual.FooterRows AndAlso
            expected.PvalueCells.Count = actual.PvalueCells.Count AndAlso expected.PvalueColumns.Count = actual.PvalueColumns.Count AndAlso
            expected.Values.Cast(Of Object)().SequenceEqual(actual.Values.Cast(Of Object)())
    End Function

    Private Shared Function FiniteDouble(value As Object, ByRef number As Double) As Boolean
        If Not TypeOf value Is Double Then Return False
        number = CDbl(value)
        Return CoxFitAvailability.Finite(number)
    End Function
End Class
