Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.Serialization

Partial Public NotInheritable Class PortableOutputCodec
    Friend Const RepeatedMeasuresTableId As String = "table-blocked-repeated-measures"
    Friend Const FriedmanTableId As String = "table-blocked-friedman"

    Friend Shared Function CaptureBlockedSubjects(input As BlockedSubjectPreparation, method As String, alpha As Double) As BlockedSubjectWitness
        Dim frame = input.SourceFrame
        Dim budget As New Budget()
        budget.AddValues(CLng(input.Subjects.Count) * input.TreatmentNames.Count)
        Dim cells As New List(Of BlockedCellWitness)()
        For row = 0 To input.Subjects.Count - 1
            For column = 0 To input.TreatmentNames.Count - 1
                Dim cell = input.Cell(row, column), source = cell.ResponseSource
                cells.Add(New BlockedCellWitness With {
                    .Row = If(source?.WorksheetRow, 0), .Column = If(source?.WorksheetColumn, 0),
                    .Value = If(cell.Response Is Nothing, Nothing, DoubleBits(cell.Response.Value))})
            Next
        Next
        Return New BlockedSubjectWitness With {
            .Method = method, .Alpha = DoubleBits(alpha),
            .Workbook = EncodeText(If(frame?.WorkbookId, ""), budget),
            .Worksheet = EncodeText(If(frame?.WorksheetId, ""), budget),
            .Address = EncodeText(If(frame?.SourceAddress, ""), budget),
            .Revision = EncodeText(If(frame?.SelectionRevision, ""), budget),
            .Labels = input.TreatmentNames.Select(Function(name) EncodeText(name, budget)).ToArray(),
            .Admitted = input.IncludedSubjects.ToArray(), .Cells = cells.ToArray()}
    End Function

    Friend Shared Function OmnibusTableId(method As String, index As Integer) As String
        Return "table-blocked-" & If(method = AnalysisIds.CochranQ, "cochran-q", "skillings-mack") & If(index = 0, "", "-data")
    End Function

    Friend Shared Function CaptureBlockedOmnibus(result As BlockedOmnibusResult) As BlockedSubjectWitness
        Dim witness = CaptureBlockedSubjects(result.Input, result.Method, 0.05R)
        witness.Admitted = result.Admitted.ToArray()
        witness.Status = result.Status
        If result.Statistic.HasValue Then witness.Statistic = DoubleBits(result.Statistic.Value)
        If result.Probability.HasValue Then witness.Probability = DoubleBits(result.Probability.Value)
        Return witness
    End Function

    Friend Shared Sub ValidateBlockedSubjects(document As OutputDocument)
        Dim witness = document.BlockedSubjects
        Dim cochran = document.Artifacts.Any(Function(item) item.Id = OmnibusTableId(AnalysisIds.CochranQ, 0) OrElse item.Id = OmnibusTableId(AnalysisIds.CochranQ, 1))
        Dim skillings = document.Artifacts.Any(Function(item) item.Id = OmnibusTableId(AnalysisIds.SkillingsMack, 0) OrElse item.Id = OmnibusTableId(AnalysisIds.SkillingsMack, 1))
        If cochran OrElse skillings OrElse witness?.Method = AnalysisIds.CochranQ OrElse witness?.Method = AnalysisIds.SkillingsMack Then
            ValidateBlockedOmnibus(document, cochran, skillings)
            Return
        End If
        Dim rm = document.Artifacts.SingleOrDefault(Function(item) item.Id = RepeatedMeasuresTableId)
        Dim friedman = document.Artifacts.SingleOrDefault(Function(item) item.Id = FriedmanTableId)
        Dim rankPlots = document.Artifacts.OfType(Of OutputPlotArtifact)().
            Where(Function(plot) plot.Data IsNot Nothing AndAlso plot.Data.Kind = "friedman").ToArray()
        If witness Is Nothing Then
            If rm IsNot Nothing OrElse friedman IsNot Nothing OrElse rankPlots.Length > 0 Then Throw Invalid("A blocked result requires its preparation witness.")
            Return
        End If
        If (TypeOf rm Is OutputTableArtifact) = (TypeOf friedman Is OutputTableArtifact) OrElse
            (rm IsNot Nothing AndAlso Not TypeOf rm Is OutputTableArtifact) OrElse
            (friedman IsNot Nothing AndAlso Not TypeOf friedman Is OutputTableArtifact) OrElse
            document.OutlierWitness IsNot Nothing OrElse document.PairedWitness IsNot Nothing OrElse
            document.Spearman IsNot Nothing OrElse document.Wilcoxon IsNot Nothing Then Throw Invalid("Invalid blocked result artifacts.")
        If witness.Status IsNot Nothing OrElse witness.Statistic IsNot Nothing OrElse witness.Probability IsNot Nothing Then Throw Invalid("Unexpected blocked omnibus fields.")
        Dim isFriedman = friedman IsNot Nothing
        If witness.Method <> If(isFriedman, AnalysisIds.Friedman, AnalysisIds.RepeatedMeasuresAnova) Then Throw Invalid("Blocked result method mismatch.")
        Dim alpha = ReadDouble(witness.Alpha)
        If Not (alpha > 0 AndAlso alpha < 1) OrElse witness.Labels Is Nothing OrElse
            witness.Cells Is Nothing OrElse witness.Admitted Is Nothing OrElse witness.Labels.Length < 2 OrElse
            witness.Cells.Length > MaximumValues OrElse witness.Cells.Length Mod witness.Labels.Length <> 0 Then
            Throw Invalid("Invalid blocked preparation shape.")
        End If
        Dim budget As New Budget()
        Dim workbook = DecodeText(witness.Workbook, budget), worksheet = DecodeText(witness.Worksheet, budget)
        Dim address = DecodeText(witness.Address, budget), revision = DecodeText(witness.Revision, budget)
        Dim labels = witness.Labels.Select(Function(label) DecodeText(label, budget)).ToArray()
        Dim treatments = labels.Length, blocks = witness.Cells.Length \ treatments
        If labels.Any(Function(label) String.IsNullOrWhiteSpace(label)) OrElse
            witness.Admitted.Length = 0 OrElse witness.Admitted.Length > blocks Then Throw Invalid("Invalid blocked treatment labels or block counts.")
        budget.AddValues(witness.Cells.Length)
        Dim physical = worksheet <> "" AndAlso address <> ""
        Dim seen As New HashSet(Of Tuple(Of Integer, Integer))()
        Dim admissions As New List(Of Integer)()
        For block = 0 To blocks - 1
            Dim complete As Boolean = True
            For treatment = 0 To treatments - 1
                Dim cell = witness.Cells(block * treatments + treatment)
                If cell Is Nothing OrElse cell.Row < 0 OrElse cell.Column < 0 OrElse
                    (physical AndAlso (cell.Row < 1 OrElse cell.Column < 1 OrElse Not seen.Add(Tuple.Create(cell.Row, cell.Column)))) Then
                    Throw Invalid("Invalid blocked source coordinate.")
                End If
                If cell.Value Is Nothing Then
                    complete = False
                ElseIf Not NormalFinite(ReadDouble(cell.Value)) Then
                    Throw Invalid("Nonfinite admitted response.")
                End If
            Next
            If complete Then admissions.Add(block)
        Next
        If Not admissions.SequenceEqual(witness.Admitted) Then Throw Invalid("Blocked admission mismatch.")
        Dim rankSums(treatments - 1) As Double
        If rankPlots.Length > 0 Then
            For Each admitted In admissions
                Dim start = admitted * treatments
                Dim values = Enumerable.Range(0, treatments).Select(Function(i) ReadDouble(witness.Cells(start + i).Value)).ToArray()
                Dim ranks = Global.BESHStatNG.Core.nonparametric.Nonparametric.ComputeAvgRanks(values)
                For treatment = 0 To treatments - 1
                    rankSums(treatment) += ranks(treatment)
                Next
            Next
        End If
        For Each plot In rankPlots
            Dim spec = plot.Data.FriedmanPlot
            If Not isFriedman OrElse plot.Id <> ("plot-" & plot.ReferenceKey) OrElse
                spec.BlockCount <> witness.Admitted.Length OrElse spec.TreatmentCount <> treatments OrElse
                spec.Alpha <> alpha OrElse spec.Points.Any(
                    Function(point) point.Label <> FriedmanRankPoint.DisplayLabel(labels(point.Ordinal - 1), point.Ordinal) OrElse
                        point.SumRank <> rankSums(point.Ordinal - 1) OrElse
                        point.MeanRank <> rankSums(point.Ordinal - 1) / admissions.Count) Then
                Throw Invalid("Friedman chart and prepared blocks disagree.")
            End If
        Next
        ValidateBlockedProbabilityRoles(document)
    End Sub

    Private Shared Sub ValidateBlockedOmnibus(document As OutputDocument, cochran As Boolean, skillings As Boolean)
        Dim witness = document.BlockedSubjects
        If witness Is Nothing OrElse cochran = skillings OrElse witness.Method <> If(cochran, AnalysisIds.CochranQ, AnalysisIds.SkillingsMack) OrElse
            document.OutlierWitness IsNot Nothing OrElse document.PairedWitness IsNot Nothing OrElse document.Spearman IsNot Nothing OrElse
            document.Wilcoxon IsNot Nothing OrElse document.Kendall IsNot Nothing OrElse document.TheilSen IsNot Nothing OrElse
            document.Artifacts.OfType(Of OutputPlotArtifact)().Any() Then Throw Invalid("Blocked omnibus method mismatch.")
        If witness.Labels Is Nothing OrElse witness.Labels.Length < 2 OrElse witness.Labels.Length > BlockedOmnibusApplicationService.MaximumTreatments OrElse
            witness.Cells Is Nothing OrElse witness.Cells.Length > 10000 OrElse witness.Cells.Length Mod witness.Labels.Length <> 0 OrElse
            witness.Admitted Is Nothing OrElse ReadDouble(witness.Alpha) <> 0.05R Then Throw Invalid("Blocked omnibus input shape differs.")
        Dim budget As New Budget(), k = witness.Labels.Length, n = witness.Cells.Length \ k
        Dim labels = witness.Labels.Select(Function(label) DecodeText(label, budget)).ToArray()
        Dim source = DecodeText(witness.Address, budget)
        DecodeText(witness.Workbook, budget)
        DecodeText(witness.Worksheet, budget)
        DecodeText(witness.Revision, budget)
        If labels.Any(Function(label) String.IsNullOrWhiteSpace(label)) Then Throw Invalid("Missing treatment label.")
        Dim firstRow = 0, firstColumn = 0
        If n > 0 Then
            If witness.Cells(0) Is Nothing Then Throw Invalid("Absent blocked response cell.")
            firstRow = witness.Cells(0).Row
            firstColumn = witness.Cells(0).Column
        End If
        If source <> "" Then
            Dim address = SpreadsheetRangeAddress.Parse(source)
            If firstColumn <> address.StartColumn OrElse (firstRow <> address.StartRow AndAlso firstRow <> address.StartRow + 1) OrElse
                address.ColumnCount <> k OrElse address.StartRow + address.RowCount <> firstRow + n Then Throw Invalid("Blocked source bounds disagree.")
        End If
        Dim tables = document.Artifacts.OfType(Of OutputTableArtifact)().ToArray()
        If tables.Length <> 2 OrElse tables(0).Id <> OmnibusTableId(witness.Method, 0) OrElse
            tables(1).Id <> OmnibusTableId(witness.Method, 1) Then Throw Invalid("Blocked omnibus table order differs.")
        Dim primary = tables(0).Model, secondary = tables(1).Model
        If primary.RowCount <> 6 OrElse primary.ColumnCount <> 2 OrElse primary.HeaderTopRows <> 1 OrElse primary.HeaderLeftColumns <> 0 OrElse primary.TitleRows <> 0 OrElse
            secondary.RowCount <> If(cochran, k + 1, n + 1) OrElse secondary.ColumnCount <> If(cochran, 3, k + 1) OrElse
            secondary.HeaderTopRows <> 1 OrElse secondary.HeaderLeftColumns <> 1 OrElse secondary.TitleRows <> 0 OrElse
            primary.PvalueColumns.Count <> 0 OrElse secondary.PvalueCells.Count <> 0 OrElse secondary.PvalueColumns.Count <> 0 Then Throw Invalid("Blocked omnibus table shape differs.")
        Dim admitted As New List(Of Integer), totals(k - 1) As Integer
        Dim status = witness.Status
        If Not {"available", "no-blocks", "no-discordance", "disconnected", "unverified-tail", "numerical-failure", "invalid-response"}.Contains(status) OrElse
            (witness.Probability IsNot Nothing) <> (status = "available") OrElse
            (witness.Statistic IsNot Nothing) <> (status = "available" OrElse status = "unverified-tail") Then Throw Invalid("Invalid blocked omnibus availability.")
        Dim labelsPrimary = {If(cochran, BlockedOmnibusApplicationService.CochranTitle, BlockedOmnibusApplicationService.SkillingsTitle),
            If(cochran, "Q", "Test Statistic"), BlockedOmnibusApplicationService.ProbabilityLabel, "Degrees of freedom", "Analyzed blocks", "Omitted blocks"}
        For r = 0 To labelsPrimary.Length - 1
            OmnibusCell(primary.Values(r, 0), labelsPrimary(r))
        Next
        OmnibusCell(primary.Values(0, 1), Nothing)
        Dim statistic = OmnibusNumber(witness.Statistic), p = OmnibusNumber(witness.Probability)
        If statistic < 0.0R OrElse p < 0.0R OrElse p > 1.0R Then Throw Invalid("Invalid blocked omnibus value.")
        OmnibusCell(primary.Values(1, 1), statistic)
        OmnibusCell(primary.Values(2, 1), p)
        OmnibusCell(primary.Values(3, 1), If(statistic.HasValue, CObj(k - 1), Nothing))
        If primary.PvalueCells.Count <> If(p.HasValue, 1, 0) OrElse primary.PvalueCells.Any(Function(cell) cell.BodyRow <> 2 OrElse cell.BodyColumn <> 2) Then
            Throw Invalid("Blocked omnibus probability role differs.")
        End If
        Dim discordant As Boolean
        For r = 0 To n - 1
            Dim present = 0, ones = 0
            Dim row(k - 1) As Double?
            For c = 0 To k - 1
                Dim cell = witness.Cells(r * k + c)
                If cell Is Nothing OrElse cell.Row <> firstRow + r OrElse cell.Column <> firstColumn + c Then Throw Invalid("Inconsistent blocked source coordinates.")
                row(c) = OmnibusNumber(cell.Value)
                If row(c).HasValue Then
                    present += 1
                    If cochran AndAlso row(c).Value <> 0.0R AndAlso row(c).Value <> 1.0R Then Throw Invalid("Invalid matched binary value.")
                    If row(c).Value = 1.0R Then ones += 1
                End If
                If Not cochran Then OmnibusCell(secondary.Values(r + 1, c + 1), row(c))
            Next
            If Not cochran Then OmnibusCell(secondary.Values(r + 1, 0), firstRow + r)
            If present >= If(cochran, k, 2) Then
                admitted.Add(r)
                If cochran Then
                    If ones > 0 AndAlso ones < k Then discordant = True
                    For c = 0 To k - 1
                        totals(c) += CInt(row(c).Value)
                    Next
                End If
            End If
        Next
        If Not admitted.SequenceEqual(witness.Admitted) OrElse (status = "no-blocks") <> (admitted.Count = 0) OrElse
            (cochran AndAlso status = "disconnected") OrElse (Not cochran AndAlso status = "no-discordance") OrElse
            (cochran AndAlso admitted.Count > 0 AndAlso (status = "no-discordance") <> Not discordant) Then Throw Invalid("Blocked omnibus admission differs.")
        OmnibusCell(primary.Values(4, 1), admitted.Count)
        OmnibusCell(primary.Values(5, 1), n - admitted.Count)
        If cochran Then
            OmnibusCell(secondary.Values(0, 0), "Sample")
            OmnibusCell(secondary.Values(0, 1), "Percent of 1's")
            OmnibusCell(secondary.Values(0, 2), "Count of 1's")
            For c = 0 To k - 1
                OmnibusCell(secondary.Values(c + 1, 0), labels(c))
                OmnibusCell(secondary.Values(c + 1, 1), If(admitted.Count = 0, Nothing, CObj(100.0R * totals(c) / admitted.Count)))
                OmnibusCell(secondary.Values(c + 1, 2), totals(c))
            Next
        Else
            OmnibusCell(secondary.Values(0, 0), "Analyzed table")
            For c = 0 To k - 1
                OmnibusCell(secondary.Values(0, c + 1), labels(c))
            Next
        End If
    End Sub

    Private Shared Function OmnibusNumber(bits As String) As Double?
        If bits Is Nothing Then Return Nothing
        Dim value = ReadDouble(bits)
        If Not NormalFinite(value) Then Throw Invalid("Blocked omnibus number is nonfinite.")
        Return value
    End Function

    Private Shared Sub OmnibusCell(actual As Object, expected As Object)
        If Not Object.Equals(actual, expected) Then Throw Invalid("Blocked omnibus report contradicts the captured result.")
    End Sub

    Private Shared Sub ValidateBlockedProbabilityRoles(document As OutputDocument)
        For Each artifact In document.Artifacts.OfType(Of OutputTableArtifact)()
            Dim table = artifact.Model
            For Each annotation In table.PvalueCells
                Dim value = table.Values(table.TitleRows + table.HeaderTopRows + annotation.BodyRow - 1,
                                         table.HeaderLeftColumns + annotation.BodyColumn - 1)
                If Not TypeOf value Is Double Then Throw Invalid("A blocked probability role requires a numeric value.")
                Dim probability = CDbl(value)
                If Not (probability >= 0 AndAlso probability <= 1) Then Throw Invalid("Invalid blocked probability.")
            Next
        Next
    End Sub

    Private Shared Function BlockedMemberShape(owner As String, name As String) As String
        Select Case owner
            Case "blocked-subjects"
                Select Case name
                    Case "method", "alpha", "workbook", "worksheet", "address", "revision" : Return "string"
                    Case "labels" : Return "array:string"
                    Case "admitted" : Return "array:number"
                    Case "cells" : Return "array:blocked-cell"
                    Case "status", "statistic", "probability" : Return "string?"
                End Select
            Case "blocked-cell"
                Select Case name
                    Case "row", "column" : Return "number"
                    Case "value" : Return "string?"
                End Select
        End Select
        Return Nothing
    End Function

    <DataContract>
    Friend NotInheritable Class BlockedSubjectWitness
        <DataMember(Name:="method", IsRequired:=True)> Public Property Method As String
        <DataMember(Name:="alpha", IsRequired:=True)> Public Property Alpha As String
        <DataMember(Name:="workbook", IsRequired:=True)> Public Property Workbook As String
        <DataMember(Name:="worksheet", IsRequired:=True)> Public Property Worksheet As String
        <DataMember(Name:="address", IsRequired:=True)> Public Property Address As String
        <DataMember(Name:="revision", IsRequired:=True)> Public Property Revision As String
        <DataMember(Name:="labels", IsRequired:=True)> Public Property Labels As String()
        <DataMember(Name:="admitted", IsRequired:=True)> Public Property Admitted As Integer()
        <DataMember(Name:="cells", IsRequired:=True)> Public Property Cells As BlockedCellWitness()
        <DataMember(Name:="status", EmitDefaultValue:=False)> Public Property Status As String
        <DataMember(Name:="statistic", EmitDefaultValue:=False)> Public Property Statistic As String
        <DataMember(Name:="probability", EmitDefaultValue:=False)> Public Property Probability As String
    End Class

    <DataContract>
    Friend NotInheritable Class BlockedCellWitness
        <DataMember(Name:="row", IsRequired:=True)> Public Property Row As Integer
        <DataMember(Name:="column", IsRequired:=True)> Public Property Column As Integer
        <DataMember(Name:="value", IsRequired:=True)> Public Property Value As String
    End Class
End Class
