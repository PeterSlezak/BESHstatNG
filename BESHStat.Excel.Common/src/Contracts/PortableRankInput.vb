Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.Serialization

Partial Public NotInheritable Class PortableOutputCodec
    Private Shared Function CaptureRankInput(input As SpreadsheetPairedNumericInput, budget As Budget) As RankInputWitness
        If input.Count > MaximumPairs Then Throw Invalid("Too many captured pairs.")
        Dim source = input.Provenance
        Dim pairs(input.Count - 1) As WireSpearmanPair
        For index = 0 To pairs.Length - 1
            Dim pair = input.Pairs(index)
            pairs(index) = New WireSpearmanPair With {
                .Ordinal = index + 1,
                .OriginalOrdinal = If(source Is Nothing, Nothing, CType(source.PairOrdinals(index), Integer?)),
                .First = CapturePairedValue(pair.First), .Second = CapturePairedValue(pair.Second)
            }
        Next
        Dim witness As New RankInputWitness With {
            .FirstName = EncodeText(input.FirstName, budget), .SecondName = EncodeText(input.SecondName, budget),
            .Pairs = pairs, .Excluded = Array.Empty(Of WirePairedExclusion)(), .CandidateCount = input.Count
        }
        If source IsNot Nothing Then
            witness.FirstSource = CapturePairedSelection(source.First, budget)
            witness.SecondSource = CapturePairedSelection(source.Second, budget)
            witness.CandidateCount = source.CandidateRowCount
            witness.Excluded = source.ExcludedPairs.Select(Function(pair) New WirePairedExclusion With {
                .Ordinal = pair.Ordinal, .Row = pair.FirstSource.WorksheetRow, .Reason = pair.Reason
            }).ToArray()
        End If
        Return witness
    End Function

    Private Shared Function ReadRankInput(witness As RankInputWitness, budget As Budget) As Double()()
        If witness Is Nothing OrElse witness.Pairs Is Nothing OrElse witness.Pairs.Length > MaximumPairs OrElse witness.Excluded Is Nothing OrElse
            witness.Excluded.Length > MaximumPairs OrElse witness.CandidateCount <> witness.Pairs.Length + witness.Excluded.Length OrElse
            witness.CandidateCount > MaximumPairs OrElse (witness.FirstSource Is Nothing) <> (witness.SecondSource Is Nothing) Then
            Throw Invalid("Invalid rank pair partition.")
        End If
        DecodeText(witness.FirstName, budget)
        DecodeText(witness.SecondName, budget)
        Dim attached = witness.FirstSource IsNot Nothing, overlapStart = 0, overlapEnd = 0
        If attached Then
            Dim first = witness.FirstSource, second = witness.SecondSource
            Dim endFirst = ValidatePairedSelection(first, budget), endSecond = ValidatePairedSelection(second, budget)
            If first.BookId <> second.BookId OrElse first.SheetId <> second.SheetId OrElse first.Revision <> second.Revision OrElse first.Dialect <> second.Dialect OrElse
                Not String.Equals(DecodeText(first.Book, budget), DecodeText(second.Book, budget), StringComparison.OrdinalIgnoreCase) OrElse
                Not String.Equals(DecodeText(first.Sheet, budget), DecodeText(second.Sheet, budget), StringComparison.OrdinalIgnoreCase) OrElse
                first.Column = second.Column OrElse first.Header <> second.Header OrElse CLng(first.RowCount) + second.RowCount > MaximumPairs * 2 Then
                Throw Invalid("rank source owners, roles or cell budget disagree.")
            End If
            overlapStart = Math.Max(first.StartRow + If(first.Header, 1, 0), second.StartRow + If(second.Header, 1, 0))
            overlapEnd = Math.Min(endFirst, endSecond)
            If overlapStart > overlapEnd OrElse witness.CandidateCount <> overlapEnd - overlapStart + 1 Then Throw Invalid("rank source overlap disagrees with the candidate count.")
        ElseIf witness.Excluded.Length <> 0 Then
            Throw Invalid("Detached rank pairs cannot claim worksheet exclusions.")
        End If
        Dim firstPositions As New HashSet(Of Tuple(Of Integer, Integer)), secondPositions As New HashSet(Of Tuple(Of Integer, Integer))
        Dim x(witness.Pairs.Length - 1) As Double, y(witness.Pairs.Length - 1) As Double
        Dim admitted As New HashSet(Of Integer), priorRow = 0
        For i = 0 To witness.Pairs.Length - 1
            Dim pair = witness.Pairs(i)
            If pair Is Nothing OrElse pair.Ordinal <> i + 1 Then Throw Invalid("Missing, duplicate or reordered rank pair.")
            x(i) = ValidatePairedValue(pair.First, firstPositions)
            y(i) = ValidatePairedValue(pair.Second, secondPositions)
            If attached Then
                Dim row = pair.First.WorksheetRow
                If row <= priorRow OrElse row < overlapStart OrElse row > overlapEnd OrElse pair.Second.WorksheetRow <> row OrElse
                    pair.OriginalOrdinal.GetValueOrDefault() <> row - overlapStart + 1 Then Throw Invalid("rank physical row or aligned ordinal disagrees.")
                ValidatePairedMembership(pair.First, witness.FirstSource)
                ValidatePairedMembership(pair.Second, witness.SecondSource)
                priorRow = row
                admitted.Add(pair.OriginalOrdinal.Value)
            ElseIf pair.OriginalOrdinal.HasValue OrElse pair.First.WorksheetRow <> 0 OrElse pair.First.WorksheetColumn <> 0 OrElse
                pair.Second.WorksheetRow <> 0 OrElse pair.Second.WorksheetColumn <> 0 Then
                Throw Invalid("A detached rank pair cannot claim a physical worksheet identity.")
            End If
        Next
        Dim prior = 0
        For Each exclusion In witness.Excluded
            If exclusion Is Nothing OrElse exclusion.Ordinal <= prior OrElse exclusion.Ordinal > witness.CandidateCount OrElse
                exclusion.Row <> overlapStart + exclusion.Ordinal - 1 OrElse admitted.Contains(exclusion.Ordinal) OrElse
                (exclusion.Reason <> "unexpected-observation" AndAlso exclusion.Reason <> "incomplete-pair") Then
                Throw Invalid("Invalid excluded rank pair.")
            End If
            prior = exclusion.Ordinal
        Next
        Return {x, y}
    End Function

    Private Shared Function RankInputMemberShape(owner As String, name As String) As String
        If owner <> "rank-input" Then Return Nothing
        Select Case name
            Case "firstName", "secondName" : Return "string"
            Case "firstSource", "secondSource" : Return "object:paired-selection?"
            Case "pairs" : Return "array:spearman-pair"
            Case "excluded" : Return "array:paired-exclusion"
            Case "candidateCount" : Return "number"
        End Select
        Return Nothing
    End Function

    <DataContract(Name:="rank-input", Namespace:=ContractNamespace)>
    Friend NotInheritable Class RankInputWitness
        <DataMember(Name:="firstName", Order:=0, IsRequired:=True)> Public Property FirstName As String
        <DataMember(Name:="secondName", Order:=1, IsRequired:=True)> Public Property SecondName As String
        <DataMember(Name:="firstSource", Order:=2, IsRequired:=True)> Public Property FirstSource As WirePairedSelection
        <DataMember(Name:="secondSource", Order:=3, IsRequired:=True)> Public Property SecondSource As WirePairedSelection
        <DataMember(Name:="pairs", Order:=4, IsRequired:=True)> Public Property Pairs As WireSpearmanPair()
        <DataMember(Name:="excluded", Order:=5, IsRequired:=True)> Public Property Excluded As WirePairedExclusion()
        <DataMember(Name:="candidateCount", Order:=6, IsRequired:=True)> Public Property CandidateCount As Integer
    End Class
End Class
