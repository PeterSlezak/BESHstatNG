Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Runtime.Serialization
Imports System.Text.RegularExpressions
Imports BESHStatNG.Core

Partial Public NotInheritable Class PortableOutputCodec
    Private Const AnnotationTitle As String = "Outlier row annotations"
    Private Const GrubbsPlotPrefix As String = "plot-grubbs-"
    Private Const GrubbsPlotPurpose As String = "Stored Grubbs result and observation geometry"
    Private Const RosnerMaximum As Integer = 10
    Private Shared ReadOnly BareRange As New Regex("\A\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}(?::\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6})?\z", RegexOptions.CultureInvariant)
    Private Shared ReadOnly AnnotationHeaders As String() = {
        "Group ID", "Group", "Method", "Group decision", "Reported rejections", "Confirmed rows",
        "Candidate rows", "Admitted ordinal", "Raw value", "Status", "Workbook ID", "Worksheet ID",
        "Worksheet", "Worksheet row", "Worksheet column", "Cell", "Step", "Statistic", "Critical"}

    Friend Shared Function CaptureOutlierWitness(result As UnivariateOutliersResult) As OutlierWitness
        Dim budget As New Budget()
        Dim method = result.Options.Method
        Dim groups As New List(Of OutlierGroupWitness)
        For Each group In result.Groups
            Dim candidates = group.Observations.Where(Function(row) row.Status >= OutlierObservationStatus.CandidateNotFlagged).ToArray()
            Dim groupWitness As New OutlierGroupWitness With {
                .Id = group.GroupId, .Label = EncodeText(group.Label, budget), .Count = group.Observations.Count,
                .Decision = group.Decision.ToString(), .Rejected = group.ReportedRejections,
                .Candidates = candidates.Select(Function(row) CaptureOutlierCandidate(row, budget)).ToArray(),
                .Steps = Array.Empty(Of OutlierStepWitness)(), .Termination = ""}
            If method = AssumptionOutlierMethod.Rosner Then
                Dim rosner = result.Report.RosnerResults(group.GroupIndex).Result
                groupWitness.Termination = rosner.Termination.ToString()
                groupWitness.Steps = rosner.Steps.Select(Function(stepResult) New OutlierStepWitness With {
                    .Chosen = stepResult.ObservationIndex, .Remaining = stepResult.RemainingCount,
                    .Candidates = stepResult.CandidateIndices.ToArray(),
                    .Statistic = DoubleBits(stepResult.ObservedStatistic), .Critical = DoubleBits(stepResult.CriticalStatistic)}).ToArray()
            ElseIf method = AssumptionOutlierMethod.Grubbs AndAlso candidates.Length > 0 Then
                Dim grubbs = result.Report.GrubbsResults(group.GroupIndex).Result
                groupWitness.Statistic = DoubleBits(grubbs.ObservedStatistic)
                groupWitness.Critical = DoubleBits(grubbs.CriticalStatistic)
            End If
            groups.Add(groupWitness)
        Next
        Return New OutlierWitness With {.Version = 1, .TableId = "table-" & result.Tables.Last().Index.ToString(Invariant),
            .Method = method.ToString(), .Groups = groups.ToArray()}
    End Function

    Private Shared Function CaptureOutlierCandidate(row As OutlierObservation, budget As Budget) As OutlierCandidateWitness
        Dim source = If(row.Source Is Nothing, Nothing, CapturePlotSources({row.Source}, budget).Single())
        Return New OutlierCandidateWitness With {.Index = row.ObservationIndex, .Value = DoubleBits(row.Value), .Source = source}
    End Function

    'The old Grubbs document's complete typed plot witnesses already bind its rows.
    'Keep that exact encoding. Only documents that need their own witness use v3.
    Private Shared Function SelectPortableOutlierWitness(document As OutputDocument) As OutlierWitness
        Dim witness = document.OutlierWitness
        If witness Is Nothing OrElse witness.Method = "None" Then Return Nothing
        If witness.Method = "Grubbs" AndAlso document.Artifacts.OfType(Of OutputPlotArtifact)().
            Count(Function(plot) IsStoredOutlierPlot(plot) AndAlso plot.Data IsNot Nothing AndAlso plot.Data.TransportAvailable) = witness.Groups.Length Then Return Nothing
        Return witness
    End Function

    Private Shared Function IsStoredOutlierPlot(plot As OutputPlotArtifact) As Boolean
        Return plot.Id.StartsWith(GrubbsPlotPrefix, StringComparison.Ordinal) AndAlso
            plot.ReferenceKey = "grubbs" AndAlso plot.Purpose = GrubbsPlotPurpose
    End Function

    Friend Shared Sub ValidateOutlierAnnotations(document As OutputDocument)
        Dim witness = document.OutlierWitness
        Dim plots = document.Artifacts.OfType(Of OutputPlotArtifact)().Where(AddressOf IsStoredOutlierPlot).ToArray()
        Dim selected As OutputTableArtifact = Nothing
        For Each table In document.Artifacts.OfType(Of OutputTableArtifact)()
            If witness IsNot Nothing Then
                If table.Id <> witness.TableId Then Continue For
            Else
                If Not IndexedOutlierTable(table.Id) OrElse table.ColumnCount <> AnnotationHeaders.Length OrElse table.RowCount < 2 Then Continue For
                Dim cells = table.Model.Values
                If Not Object.Equals(cells(0, 0), AnnotationTitle) AndAlso
                    Not AnnotationHeaders.Select(Function(label, i) Object.Equals(label, cells(1, i))).All(Function(equal) equal) Then Continue For
            End If
            If selected IsNot Nothing Then Throw Invalid("Duplicate outlier annotation table.")
            selected = table
        Next
        If selected Is Nothing Then
            If witness IsNot Nothing OrElse plots.Length > 0 Then Throw Invalid("Missing outlier annotation table.")
            Return
        End If
        Dim groups = ReadOutlierRows(selected)
        Dim groupMethod = groups.First().Value.Method
        If plots.Length > 0 AndAlso groupMethod <> "Grubbs" Then Throw Invalid("Outlier plot and annotation methods disagree.")

        Dim sources As New Dictionary(Of (Integer, Integer), UnivariateObservationSource)
        Dim origins As New Dictionary(Of (String, String, Integer, Integer), (Integer, Integer))
        Dim plotBox = document.Artifacts.OfType(Of OutputPlotArtifact)().SingleOrDefault(
            Function(plot) plot.Id = "plot-box" AndAlso plot.ReferenceKey = "grouped-box" AndAlso plot.Data IsNot Nothing AndAlso
                plot.Data.TransportAvailable AndAlso plot.Data.Kind = "box")
        If plotBox IsNot Nothing Then
            Dim boxGroups = plotBox.Data.BoxPlot.Groups
            If boxGroups.Length <> groups.Count Then Throw Invalid("Outlier box and annotation group counts disagree.")
            For Each source In plotBox.Data.Sources
                RecordOutlierSource(sources, origins, source)
            Next
            For i = 0 To boxGroups.Length - 1
                ValidateOutlierBound(groups("group-" & (i + 1).ToString(Invariant)), boxGroups(i).Aggregate.N)
            Next
        End If

        For Each plot In plots
            Dim groupKey = plot.Id.Substring(GrubbsPlotPrefix.Length)
            Dim group As AnnotationGroup = Nothing
            If Not groups.TryGetValue(groupKey, group) OrElse group.Label <> plot.Caption Then Throw Invalid("Outlier plot and annotation group identities disagree.")
            If plot.Data Is Nothing OrElse Not plot.Data.TransportAvailable Then Continue For
            Dim grubbs = plot.Data.GrubbsPlot
            If grubbs Is Nothing OrElse grubbs.Result Is Nothing Then Throw Invalid("Missing Grubbs annotation witness.")
            For Each source In grubbs.Sources
                RecordOutlierSource(sources, origins, source)
            Next
            MatchGrubbsAnnotation(group, grubbs.Result, sources)
        Next
        If witness IsNot Nothing Then
            MatchOutlierWitness(selected.Id, groups, witness, sources, origins)
        Else
            If groupMethod = "Rosner" Then Throw Invalid("Rosner annotation witness is required.")
            For Each group In groups.Values
                For Each entry In group.Rows
                    Dim source As UnivariateObservationSource = Nothing
                    If sources.TryGetValue((group.Index, entry.Key), source) Then MatchOutlierSource(entry.Value, source)
                Next
            Next
        End If
    End Sub

    Private Shared Function IndexedOutlierTable(id As String) As Boolean
        If Not id.StartsWith("table-", StringComparison.Ordinal) Then Return False
        Dim index As Integer
        Return Integer.TryParse(id.Substring(6), NumberStyles.None, Invariant, index) AndAlso id = "table-" & index.ToString(Invariant)
    End Function

    Private Shared Function ReadOutlierRows(table As OutputTableArtifact) As Dictionary(Of String, AnnotationGroup)
        Dim model = table.Model
        Dim cells = model.Values
        If Not IndexedOutlierTable(table.Id) OrElse table.RowCount < 3 OrElse table.ColumnCount <> AnnotationHeaders.Length OrElse
            model.TitleRows <> 1 OrElse model.HeaderTopRows <> 1 OrElse model.HeaderLeftColumns <> 0 OrElse
            model.FooterRows <> 0 OrElse Not model.IsResultTable OrElse model.PvalueColumns.Count <> 0 OrElse model.PvalueCells.Count <> 0 OrElse
            Not Object.Equals(cells(0, 0), AnnotationTitle) Then Throw Invalid("Invalid outlier annotation table layout.")
        For c = 0 To AnnotationHeaders.Length - 1
            If (c > 0 AndAlso cells(0, c) IsNot Nothing) OrElse
                Not Object.Equals(cells(1, c), AnnotationHeaders(c)) Then Throw Invalid("Invalid outlier annotation table header.")
        Next

        Dim groups As New Dictionary(Of String, AnnotationGroup)(StringComparer.Ordinal)
        Dim origins As New HashSet(Of (String, String, Integer, Integer))
        For r = 2 To table.RowCount - 1
            Dim row(AnnotationHeaders.Length - 1) As Object
            For c = 0 To row.Length - 1
                row(c) = cells(r, c)
            Next
            Dim id = AnnotationText(row(0)), name = AnnotationText(row(1))
            Dim method = AnnotationText(row(2)), decision = AnnotationText(row(3))
            Dim rejected = AnnotationInteger(row(4)), confirmed = AnnotationInteger(row(5)), candidates = AnnotationInteger(row(6))
            Dim groupIndex = OutlierGroupIndex(id)
            If (method <> "Grubbs" AndAlso method <> "Rosner" AndAlso method <> "None") OrElse
                (decision <> "Rejected" AndAlso decision <> "No rejection" AndAlso decision <> "Inference unavailable" AndAlso decision <> "Not tested") OrElse
                (method = "None") <> (decision = "Not tested") OrElse (decision = "Rejected") <> (rejected > 0) OrElse
                confirmed > rejected OrElse rejected > candidates OrElse (method = "Grubbs" AndAlso rejected > 1) OrElse
                (method = "Rosner" AndAlso rejected > RosnerMaximum) OrElse
                ((decision = "Not tested" OrElse decision = "Inference unavailable") AndAlso candidates <> 0) Then
                Throw Invalid("Inconsistent outlier annotation decision or counts.")
            End If
            Dim group As AnnotationGroup = Nothing
            If Not groups.TryGetValue(id, group) Then
                group = New AnnotationGroup(groupIndex, name, method, decision, rejected, confirmed, candidates)
                groups.Add(id, group)
            ElseIf group.Label <> name OrElse group.Method <> method OrElse group.Decision <> decision OrElse
                group.Rejected <> rejected OrElse group.Confirmed <> confirmed OrElse group.Candidates <> candidates Then
                Throw Invalid("Conflicting outlier annotation group metadata.")
            End If
            Dim status = AnnotationText(row(9))
            If status = "Group summary" Then
                If group.HasSummary OrElse row(7) IsNot Nothing OrElse row(8) IsNot Nothing OrElse
                    row.Skip(10).Any(Function(value) value IsNot Nothing) Then Throw Invalid("Duplicate or malformed outlier group summary.")
                group.HasSummary = True
                Continue For
            End If
            Dim ordinal = AnnotationInteger(row(7), 1)
            Dim stepNumber = AnnotationInteger(row(16), 1)
            Dim statistic = AnnotationNumber(row(17)), critical = AnnotationNumber(row(18))
            If statistic < 0 OrElse critical < 0 OrElse stepNumber > If(method = "Grubbs", 1, RosnerMaximum) OrElse
                (status <> "Confirmed outlier" AndAlso status <> "Ambiguous candidate" AndAlso status <> "Candidate, not flagged") OrElse
                (status <> "Candidate, not flagged" AndAlso decision <> "Rejected") OrElse
                (method = "Grubbs" AndAlso (statistic > critical) <> (decision = "Rejected")) OrElse
                group.Rows.ContainsKey(ordinal - 1) Then Throw Invalid("Invalid, conflicting or duplicate outlier annotation row.")
            AnnotationNumber(row(8))
            Dim worksheetRow = AnnotationCoordinate(row(13), SpreadsheetRangeAddress.ExcelMaxRows)
            Dim worksheetColumn = AnnotationCoordinate(row(14), SpreadsheetRangeAddress.ExcelMaxColumns)
            For c = 10 To 12
                If row(c) IsNot Nothing Then AnnotationText(row(c))
            Next
            If Not Object.Equals(row(15), OutlierCellAddress(worksheetRow, worksheetColumn)) Then Throw Invalid("Outlier Cell disagrees with worksheet coordinates.")
            If worksheetRow > 0 AndAlso worksheetColumn > 0 AndAlso
                Not origins.Add(OutlierOrigin(TryCast(row(10), String), TryCast(row(11), String), TryCast(row(12), String), worksheetRow, worksheetColumn)) Then
                Throw Invalid("Duplicate worksheet cell in outlier annotations.")
            End If
            group.Rows.Add(ordinal - 1, row)
        Next
        Dim methodOfDocument = groups.First().Value.Method
        For Each group In groups.Values
            If group.Method <> methodOfDocument OrElse group.Index >= groups.Count OrElse Not group.HasSummary OrElse
                group.Rows.Count <> group.Candidates OrElse
                Enumerable.Count(group.Rows.Values, Function(row) Object.Equals(row(9), "Confirmed outlier")) <> group.Confirmed Then
                Throw Invalid("Outlier annotation groups, summaries or candidate counts disagree.")
            End If
        Next
        Return groups
    End Function

    Private Shared Sub MatchGrubbsAnnotation(group As AnnotationGroup, result As GrubbsResult,
                                             sources As Dictionary(Of (Integer, Integer), UnivariateObservationSource))
        Dim expected = If(Not result.StatisticAvailable, "Inference unavailable", If(result.Rejected, "Rejected", "No rejection"))
        Dim candidates = If(result.StatisticAvailable, result.MaximumCandidateIndices, Array.Empty(Of Integer)())
        If group.Decision <> expected OrElse group.Rejected <> If(expected = "Rejected", 1, 0) OrElse
            group.Rows.Count <> candidates.Length Then Throw Invalid("Outlier annotation disagrees with the stored Grubbs decision or candidate set.")
        ValidateOutlierBound(group, result.N)
        Dim values = result.Values
        For Each index In candidates
            Dim row = ExpectedOutlierRow(group, index)
            Dim status = If(result.SelectedIndex.HasValue AndAlso result.SelectedIndex.Value = index, "Confirmed outlier",
                If(result.Rejected, "Ambiguous candidate", "Candidate, not flagged"))
            MatchOutlierRow(row, DoubleBits(values(index)), status, 1, DoubleBits(result.ObservedStatistic), DoubleBits(result.CriticalStatistic))
            Dim source As UnivariateObservationSource = Nothing
            If sources.TryGetValue((group.Index, index), source) Then MatchOutlierSource(row, source)
        Next
    End Sub

    Private Shared Sub MatchOutlierWitness(tableId As String, groups As Dictionary(Of String, AnnotationGroup), witness As OutlierWitness,
                                           sources As Dictionary(Of (Integer, Integer), UnivariateObservationSource),
                                           origins As Dictionary(Of (String, String, Integer, Integer), (Integer, Integer)))
        If witness.Version <> 1 OrElse witness.TableId <> tableId OrElse witness.Method <> groups.First().Value.Method OrElse
            witness.Groups Is Nothing OrElse witness.Groups.Length <> groups.Count Then Throw Invalid("Invalid outlier annotation witness.")
        Dim seen As New HashSet(Of String)(StringComparer.Ordinal)
        Dim budget As New Budget()
        For Each fact In witness.Groups
            Dim group As AnnotationGroup = Nothing
            If fact Is Nothing OrElse fact.Id Is Nothing OrElse Not groups.TryGetValue(fact.Id, group) OrElse Not seen.Add(fact.Id) OrElse
                DecodeText(fact.Label, budget) <> group.Label OrElse fact.Count < 1 OrElse
                fact.Rejected <> group.Rejected OrElse DecisionLabel(fact.Decision) <> group.Decision OrElse
                fact.Candidates Is Nothing OrElse fact.Candidates.Length <> group.Rows.Count OrElse fact.Steps Is Nothing Then
                Throw Invalid("Outlier annotation group disagrees with its stored result.")
            End If
            ValidateOutlierBound(group, fact.Count)
            Dim candidates As New Dictionary(Of Integer, OutlierCandidateWitness)
            For Each candidate In fact.Candidates
                If candidate Is Nothing OrElse candidate.Index < 0 OrElse candidate.Index >= fact.Count OrElse
                    candidates.ContainsKey(candidate.Index) Then Throw Invalid("Invalid or duplicate outlier witness candidate.")
                FiniteOutlierBits(candidate.Value)
                candidates.Add(candidate.Index, candidate)
                Dim row = ExpectedOutlierRow(group, candidate.Index)
                Dim source As UnivariateObservationSource = Nothing
                If candidate.Source IsNot Nothing Then
                    source = RestorePlotSources({candidate.Source}, budget).Single()
                    If source.GroupIndex <> group.Index OrElse source.ObservationIndex <> candidate.Index Then Throw Invalid("Outlier witness has a conflicting source identity.")
                    RecordOutlierSource(sources, origins, source)
                End If
                MatchOutlierSource(row, source)
                Dim corroboration As UnivariateObservationSource = Nothing
                If sources.TryGetValue((group.Index, candidate.Index), corroboration) Then MatchOutlierSource(row, corroboration)
            Next
            If witness.Method = "Rosner" Then
                MatchRosnerWitness(group, fact, candidates)
            Else
                MatchSingleOutlierWitness(group, fact, candidates)
            End If
        Next
    End Sub

    Private Shared Sub MatchSingleOutlierWitness(group As AnnotationGroup, fact As OutlierGroupWitness,
                                                 candidates As Dictionary(Of Integer, OutlierCandidateWitness))
        If fact.Steps.Length <> 0 OrElse fact.Termination <> "" Then Throw Invalid("Unexpected outlier step or termination.")
        If group.Decision = "Not tested" OrElse group.Decision = "Inference unavailable" Then
            If fact.Statistic IsNot Nothing OrElse fact.Critical IsNot Nothing OrElse candidates.Count > 0 Then Throw Invalid("Unexpected unavailable inference witness.")
            Return
        End If
        Dim rejected = FiniteOutlierBits(fact.Statistic) > FiniteOutlierBits(fact.Critical)
        If (group.Decision = "Rejected") <> rejected OrElse candidates.Count = 0 Then Throw Invalid("Incorrect Grubbs rejection witness.")
        For Each candidate In candidates.Values
            Dim status = If(Not rejected, "Candidate, not flagged", If(candidates.Count = 1, "Confirmed outlier", "Ambiguous candidate"))
            MatchOutlierRow(ExpectedOutlierRow(group, candidate.Index), candidate.Value, status, 1, fact.Statistic, fact.Critical)
        Next
    End Sub

    Private Shared Sub MatchRosnerWitness(group As AnnotationGroup, fact As OutlierGroupWitness,
                                         candidates As Dictionary(Of Integer, OutlierCandidateWitness))
        If fact.Statistic IsNot Nothing OrElse fact.Critical IsNot Nothing OrElse fact.Steps.Length > RosnerMaximum OrElse
            fact.Rejected > fact.Steps.Length OrElse (fact.Steps.Length = 0) <> (group.Decision = "Inference unavailable") OrElse
            Not ValidRosnerTermination(fact) Then Throw Invalid("Invalid Rosner inference or termination witness.")
        Dim earliest As New Dictionary(Of Integer, Integer)
        Dim chosen As New Dictionary(Of Integer, Integer)
        Dim largest As Integer = 0
        For i = 0 To fact.Steps.Length - 1
            Dim witnessStep = fact.Steps(i)
            If witnessStep Is Nothing OrElse witnessStep.Remaining <> fact.Count - i OrElse witnessStep.Remaining <= 2 OrElse
                witnessStep.Candidates Is Nothing OrElse witnessStep.Candidates.Length = 0 OrElse
                witnessStep.Candidates.Length > witnessStep.Remaining OrElse witnessStep.Candidates(0) <> witnessStep.Chosen Then
                Throw Invalid("Invalid Rosner step or selected observation.")
            End If
            Dim statistic = FiniteOutlierBits(witnessStep.Statistic), critical = FiniteOutlierBits(witnessStep.Critical)
            If statistic < 0 OrElse critical <= 0 Then Throw Invalid("Invalid Rosner step statistic or threshold.")
            If statistic > critical Then largest = i + 1
            Dim prior As Integer = -1
            For Each index In witnessStep.Candidates
                If Not candidates.ContainsKey(index) OrElse index <= prior OrElse chosen.ContainsKey(index) Then Throw Invalid("Invalid Rosner step membership.")
                If Not earliest.ContainsKey(index) Then earliest.Add(index, i)
                prior = index
            Next
            chosen.Add(witnessStep.Chosen, i)
        Next
        If largest <> fact.Rejected OrElse candidates.Count <> earliest.Count Then Throw Invalid("Rosner final decisions and step membership disagree.")
        Dim ambiguous = AmbiguousRosnerCandidates(fact, candidates, chosen)
        For Each candidate In candidates.Values
            Dim i As Integer
            Dim confirmed = chosen.TryGetValue(candidate.Index, i) AndAlso i < fact.Rejected AndAlso Not ambiguous.Contains(candidate.Index)
            Dim status = If(confirmed, "Confirmed outlier", If(ambiguous.Contains(candidate.Index), "Ambiguous candidate", "Candidate, not flagged"))
            If Not confirmed Then i = earliest(candidate.Index)
            Dim witnessStep = fact.Steps(i)
            MatchOutlierRow(ExpectedOutlierRow(group, candidate.Index), candidate.Value, status, i + 1, witnessStep.Statistic, witnessStep.Critical)
        Next
    End Sub

    Private Shared Function ValidRosnerTermination(fact As OutlierGroupWitness) As Boolean
        Select Case fact.Termination
            Case "Completed" : Return fact.Count >= 15 AndAlso fact.Steps.Length = RosnerMaximum
            Case "InsufficientSample" : Return fact.Count < 15 AndAlso fact.Steps.Length = 0
            Case "InvalidAlpha", "NonfiniteSample" : Return fact.Steps.Length = 0
            Case "ExhaustedVariance", "NumericalFailure" : Return fact.Count >= 15 AndAlso fact.Steps.Length < RosnerMaximum
            Case Else : Return False
        End Select
    End Function

    'Membership consistency for the recorded path. No ESD statistic or alternative fit is run.
    Private Shared Function AmbiguousRosnerCandidates(fact As OutlierGroupWitness,
                                                      candidates As Dictionary(Of Integer, OutlierCandidateWitness),
                                                      chosen As Dictionary(Of Integer, Integer)) As HashSet(Of Integer)
        Dim ambiguous As New HashSet(Of Integer)
        Dim afterUnequalTie = False
        For i = 0 To fact.Rejected - 1
            Dim witnessStep = fact.Steps(i)
            Dim chosenValue = ReadDouble(candidates(witnessStep.Chosen).Value)
            If witnessStep.Candidates.Any(Function(index) ReadDouble(candidates(index).Value) <> chosenValue) Then afterUnequalTie = True
            If afterUnequalTie OrElse witnessStep.Candidates.Any(Function(index) Not chosen.ContainsKey(index) OrElse chosen(index) >= fact.Rejected) Then
                ambiguous.UnionWith(witnessStep.Candidates)
            End If
        Next
        Dim previous As Integer
        Do
            previous = ambiguous.Count
            For i = 0 To fact.Rejected - 1
                If fact.Steps(i).Candidates.Any(AddressOf ambiguous.Contains) Then ambiguous.UnionWith(fact.Steps(i).Candidates)
            Next
        Loop Until previous = ambiguous.Count
        Return ambiguous
    End Function

    Private Shared Function DecisionLabel(decision As String) As String
        Select Case decision
            Case "NotTested" : Return "Not tested"
            Case "Unavailable" : Return "Inference unavailable"
            Case "NoRejection" : Return "No rejection"
            Case "Rejected" : Return "Rejected"
            Case Else : Throw Invalid("Unknown stored outlier decision.")
        End Select
    End Function

    Private Shared Function ExpectedOutlierRow(group As AnnotationGroup, index As Integer) As Object()
        Dim row As Object() = Nothing
        If Not group.Rows.TryGetValue(index, row) Then Throw Invalid("Missing stored outlier observation annotation.")
        Return row
    End Function

    Private Shared Sub ValidateOutlierBound(group As AnnotationGroup, n As Integer)
        If group.Candidates > n OrElse group.Rows.Keys.Any(Function(index) index >= n) Then Throw Invalid("Outlier annotation ordinal is outside the stored sample.")
    End Sub

    Private Shared Sub MatchOutlierRow(row As Object(), value As String, status As String, stepIndex As Integer, statistic As String, critical As String)
        If DoubleBits(AnnotationNumber(row(8))) <> value OrElse Not Object.Equals(row(9), status) OrElse
            AnnotationInteger(row(16)) <> stepIndex OrElse DoubleBits(AnnotationNumber(row(17))) <> statistic OrElse
            DoubleBits(AnnotationNumber(row(18))) <> critical Then Throw Invalid("Outlier annotation disagrees with stored value, flags or step.")
    End Sub

    Private Shared Sub MatchOutlierSource(row As Object(), source As UnivariateObservationSource)
        If source Is Nothing Then
            If row.Skip(10).Take(6).Any(Function(value) value IsNot Nothing) Then Throw Invalid("Unexpected outlier annotation source.")
            Return
        End If
        If Not Object.Equals(row(10), source.WorkbookId) OrElse Not Object.Equals(row(11), source.WorksheetId) OrElse
            Not Object.Equals(row(12), source.WorksheetName) OrElse
            AnnotationCoordinate(row(13), SpreadsheetRangeAddress.ExcelMaxRows) <> source.WorksheetRow OrElse
            AnnotationCoordinate(row(14), SpreadsheetRangeAddress.ExcelMaxColumns) <> source.WorksheetColumn Then
            Throw Invalid("Outlier annotation disagrees with the stored source cell.")
        End If
    End Sub

    Private Shared Sub RecordOutlierSource(sources As Dictionary(Of (Integer, Integer), UnivariateObservationSource),
                                           origins As Dictionary(Of (String, String, Integer, Integer), (Integer, Integer)),
                                           source As UnivariateObservationSource)
        If source Is Nothing OrElse source.GroupIndex < 0 OrElse source.ObservationIndex < 0 OrElse
            source.SelectedRow < 0 OrElse source.SelectedRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse
            source.SelectedColumn < 0 OrElse source.SelectedColumn > SpreadsheetRangeAddress.ExcelMaxColumns OrElse
            source.WorksheetRow < 0 OrElse source.WorksheetRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse
            source.WorksheetColumn < 0 OrElse source.WorksheetColumn > SpreadsheetRangeAddress.ExcelMaxColumns Then Throw Invalid("Invalid stored outlier source coordinates.")
        If BareRange.IsMatch(source.Address) Then
            Dim selected = SpreadsheetRangeAddress.Parse(source.Address)
            ValidateOutlierAxis(source.SelectedRow, source.WorksheetRow, selected.StartRow, selected.EndRow)
            ValidateOutlierAxis(source.SelectedColumn, source.WorksheetColumn, selected.StartColumn, selected.EndColumn)
        End If
        Dim key = (source.GroupIndex, source.ObservationIndex)
        Dim prior As UnivariateObservationSource = Nothing
        If sources.TryGetValue(key, prior) Then
            If prior.WorkbookId <> source.WorkbookId OrElse prior.WorksheetId <> source.WorksheetId OrElse prior.WorksheetName <> source.WorksheetName OrElse
                prior.SelectedRow <> source.SelectedRow OrElse prior.SelectedColumn <> source.SelectedColumn OrElse
                prior.WorksheetRow <> source.WorksheetRow OrElse prior.WorksheetColumn <> source.WorksheetColumn OrElse
                prior.Address <> source.Address Then Throw Invalid("Conflicting stored outlier source maps.")
        Else
            sources.Add(key, source)
        End If
        If source.WorksheetRow > 0 AndAlso source.WorksheetColumn > 0 Then
            Dim origin = OutlierOrigin(source.WorkbookId, source.WorksheetId, source.WorksheetName, source.WorksheetRow, source.WorksheetColumn)
            Dim previous As (Integer, Integer)
            If origins.TryGetValue(origin, previous) Then
                If Not previous.Equals(key) Then Throw Invalid("Duplicate worksheet cell in stored outlier sources.")
            Else
                origins.Add(origin, key)
            End If
        End If
    End Sub

    Private Shared Sub ValidateOutlierAxis(relative As Integer, physical As Integer, first As Integer, last As Integer)
        If relative > last - first + 1 OrElse (physical > 0 AndAlso (physical < first OrElse physical > last OrElse
            (relative > 0 AndAlso physical <> first + relative - 1))) Then
            Throw Invalid("Stored outlier source disagrees with its selected range.")
        End If
    End Sub

    Private Shared Function OutlierOrigin(book As String, sheet As String, name As String, row As Integer, column As Integer) As (String, String, Integer, Integer)
        Return (If(book, ""), If(String.IsNullOrEmpty(sheet), "name:" & If(name, "").ToUpperInvariant(), "id:" & sheet), row, column)
    End Function

    Private Shared Function OutlierCellAddress(row As Integer, column As Integer) As String
        If row = 0 OrElse column = 0 Then Return Nothing
        Return SpreadsheetRangeAddress.ColumnLetters(column) & row.ToString(Invariant)
    End Function

    Private Shared Function OutlierGroupIndex(id As String) As Integer
        Dim ordinal As Integer
        If Not id.StartsWith("group-", StringComparison.Ordinal) OrElse
            Not Integer.TryParse(id.Substring(6), NumberStyles.None, Invariant, ordinal) OrElse ordinal < 1 OrElse
            id <> "group-" & ordinal.ToString(Invariant) Then Throw Invalid("Invalid outlier annotation group identifier.")
        Return ordinal - 1
    End Function

    Private Shared Function AnnotationText(value As Object) As String
        If Not TypeOf value Is String Then Throw Invalid("An outlier annotation requires a text cell.")
        Return DirectCast(value, String)
    End Function

    Private Shared Function AnnotationInteger(value As Object, Optional minimum As Integer = 0) As Integer
        If Not TypeOf value Is Integer OrElse CInt(value) < minimum Then Throw Invalid("An outlier annotation requires a bounded Int32 cell.")
        Return CInt(value)
    End Function

    Private Shared Function AnnotationCoordinate(value As Object, maximum As Integer) As Integer
        If value Is Nothing Then Return 0
        Dim coordinate = AnnotationInteger(value, 1)
        If coordinate > maximum Then Throw Invalid("Outlier annotation lies outside the worksheet.")
        Return coordinate
    End Function

    Private Shared Function AnnotationNumber(value As Object) As Double
        If Not TypeOf value Is Double Then Throw Invalid("An outlier annotation requires a binary64 cell.")
        Dim result = CDbl(value)
        If Double.IsNaN(result) OrElse Double.IsInfinity(result) Then Throw Invalid("An outlier annotation requires a finite number.")
        Return result
    End Function

    Private Shared Function FiniteOutlierBits(value As String) As Double
        Return AnnotationNumber(ReadDouble(value))
    End Function

    Private NotInheritable Class AnnotationGroup
        Friend Sub New(index As Integer, label As String, method As String, decision As String, rejected As Integer, confirmed As Integer, candidates As Integer)
            Me.Index = index
            Me.Label = label
            Me.Method = method
            Me.Decision = decision
            Me.Rejected = rejected
            Me.Confirmed = confirmed
            Me.Candidates = candidates
        End Sub
        Friend ReadOnly Index As Integer
        Friend ReadOnly Label As String
        Friend ReadOnly Method As String
        Friend ReadOnly Decision As String
        Friend ReadOnly Rejected As Integer
        Friend ReadOnly Confirmed As Integer
        Friend ReadOnly Candidates As Integer
        Friend ReadOnly Rows As New Dictionary(Of Integer, Object())
        Friend HasSummary As Boolean
    End Class

    Private Shared Function OutlierMemberShape(owner As String, name As String) As String
        Select Case owner
            Case "outlier-witness"
                Select Case name
                    Case "version" : Return "number"
                    Case "tableId", "method" : Return "string"
                    Case "groups" : Return "array:outlier-group"
                End Select
            Case "outlier-group"
                Select Case name
                    Case "id", "label", "decision", "termination" : Return "string"
                    Case "n", "rejected" : Return "number"
                    Case "statistic", "critical" : Return "string?"
                    Case "candidates" : Return "array:outlier-observation"
                    Case "steps" : Return "array:outlier-step"
                End Select
            Case "outlier-observation"
                Select Case name
                    Case "index" : Return "number"
                    Case "value" : Return "string"
                    Case "source" : Return "object:plot-source?"
                End Select
            Case "outlier-step"
                Select Case name
                    Case "chosen", "remaining" : Return "number"
                    Case "candidates" : Return "array:number"
                    Case "statistic", "critical" : Return "string"
                End Select
        End Select
        Return Nothing
    End Function

    <DataContract(Name:="outlier-witness", Namespace:=ContractNamespace)>
    Friend NotInheritable Class OutlierWitness
        <DataMember(Name:="version", Order:=0, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="tableId", Order:=1, IsRequired:=True)> Public Property TableId As String
        <DataMember(Name:="method", Order:=2, IsRequired:=True)> Public Property Method As String
        <DataMember(Name:="groups", Order:=3, IsRequired:=True)> Public Property Groups As OutlierGroupWitness()
    End Class

    <DataContract(Name:="outlier-group", Namespace:=ContractNamespace)>
    Friend NotInheritable Class OutlierGroupWitness
        <DataMember(Name:="id", Order:=0, IsRequired:=True)> Public Property Id As String
        <DataMember(Name:="label", Order:=1, IsRequired:=True)> Public Property Label As String
        <DataMember(Name:="n", Order:=2, IsRequired:=True)> Public Property Count As Integer
        <DataMember(Name:="decision", Order:=3, IsRequired:=True)> Public Property Decision As String
        <DataMember(Name:="rejected", Order:=4, IsRequired:=True)> Public Property Rejected As Integer
        <DataMember(Name:="termination", Order:=5, IsRequired:=True)> Public Property Termination As String
        <DataMember(Name:="statistic", Order:=6, IsRequired:=True)> Public Property Statistic As String
        <DataMember(Name:="critical", Order:=7, IsRequired:=True)> Public Property Critical As String
        <DataMember(Name:="candidates", Order:=8, IsRequired:=True)> Public Property Candidates As OutlierCandidateWitness()
        <DataMember(Name:="steps", Order:=9, IsRequired:=True)> Public Property Steps As OutlierStepWitness()
    End Class

    <DataContract(Name:="outlier-observation", Namespace:=ContractNamespace)>
    Friend NotInheritable Class OutlierCandidateWitness
        <DataMember(Name:="index", Order:=0, IsRequired:=True)> Public Property Index As Integer
        <DataMember(Name:="value", Order:=1, IsRequired:=True)> Public Property Value As String
        <DataMember(Name:="source", Order:=2, IsRequired:=True)> Public Property Source As WirePlotSource
    End Class

    <DataContract(Name:="outlier-step", Namespace:=ContractNamespace)>
    Friend NotInheritable Class OutlierStepWitness
        <DataMember(Name:="chosen", Order:=0, IsRequired:=True)> Public Property Chosen As Integer
        <DataMember(Name:="remaining", Order:=1, IsRequired:=True)> Public Property Remaining As Integer
        <DataMember(Name:="candidates", Order:=2, IsRequired:=True)> Public Property Candidates As Integer()
        <DataMember(Name:="statistic", Order:=3, IsRequired:=True)> Public Property Statistic As String
        <DataMember(Name:="critical", Order:=4, IsRequired:=True)> Public Property Critical As String
    End Class
End Class
