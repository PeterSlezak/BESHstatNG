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

    Friend Shared Sub ValidateBlockedSubjects(document As OutputDocument)
        Dim witness = document.BlockedSubjects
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
    End Class

    <DataContract>
    Friend NotInheritable Class BlockedCellWitness
        <DataMember(Name:="row", IsRequired:=True)> Public Property Row As Integer
        <DataMember(Name:="column", IsRequired:=True)> Public Property Column As Integer
        <DataMember(Name:="value", IsRequired:=True)> Public Property Value As String
    End Class
End Class
