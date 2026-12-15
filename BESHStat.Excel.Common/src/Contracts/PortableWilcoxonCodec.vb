Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Runtime.Serialization
Imports BESHStatNG.Core
Imports BESHStatNG.Core.nonparametric

Partial Public NotInheritable Class PortableOutputCodec
    Friend Const WilcoxonTableId As String = "table-wilcoxon-signed-rank"
    Private Const WilcoxonMethod As String = "wilcoxon-signed-midranks"

    Friend Shared Function WilcoxonCaption(first As String, second As String) As String
        Return "First measurement: " & first & " | Second measurement: " & second
    End Function

    ''' <summary>Binds the ordered paired input and completed inference to the table-only output.</summary>
    Friend Shared Function CaptureWilcoxonWitness(prepared As WilcoxonSignedRankAnalysisResult) As WilcoxonWitness
        Dim input = prepared.Input, detail = prepared.Inference, source = input.Provenance, options = prepared.Options
        If input.Count = 0 OrElse input.Count > MaximumPairs OrElse input.Count <> detail.SampleSize Then
            Throw Invalid("Invalid Wilcoxon pair count.")
        End If
        Dim budget As New Budget(), observations(input.Count - 1) As WirePairedRow
        For i = 0 To observations.Length - 1
            Dim pair = input.Pairs(i)
            observations(i) = New WirePairedRow With {
                .Ordinal = i + 1,
                .OriginalOrdinal = If(source Is Nothing, Nothing, CType(source.PairOrdinals(i), Integer?)),
                .First = CapturePairedValue(pair.First), .Second = CapturePairedValue(pair.Second),
                .Difference = DoubleBits(detail.Differences(i))
            }
        Next
        Dim counts = detail.ExactCounts
        Dim witness As New WilcoxonWitness With {
            .Version = 1, .Method = WilcoxonMethod, .Alpha = DoubleBits(options.Alpha),
            .HeaderMode = CInt(options.Header), .UnexpectedCells = CInt(options.UnexpectedCells),
            .FirstName = EncodeText(input.FirstName, budget), .SecondName = EncodeText(input.SecondName, budget),
            .Pairs = observations, .CandidateCount = input.Count, .Excluded = Array.Empty(Of WirePairedExclusion)(),
            .Status = detail.Status.ToString(), .Nonzero = detail.NonzeroDifferenceCount,
            .Positive = detail.PositiveDifferenceCount, .Negative = detail.NegativeDifferenceCount,
            .W = DoubleBits(detail.PositiveRankSum), .Z = WilcoxonBits(detail.Z),
            .NormalP = WilcoxonBits(detail.ApproximateP),
            .ExactCounts = If(counts Is Nothing, Nothing, {
                counts.TwoSided.ToString(Invariant), counts.Lower.ToString(Invariant),
                counts.Upper.ToString(Invariant), counts.Total.ToString(Invariant)}),
            .Shift = WilcoxonBits(detail.ShiftEstimate), .Lower = WilcoxonBits(detail.ShiftLower), .Upper = WilcoxonBits(detail.ShiftUpper),
            .Attained = WilcoxonBits(detail.AttainedConfidenceLevel), .IntervalMethod = detail.ShiftIntervalMethod.ToString(),
            .ShiftReason = detail.ShiftUnavailableReason.ToString(), .SignP = WilcoxonBits(detail.SignP),
            .IncludeSignTest = options.IncludeSignTest, .IncludeDescriptive = options.IncludeDescriptive
        }
        If source IsNot Nothing Then
            witness.FirstSource = CapturePairedSelection(source.First, budget)
            witness.SecondSource = CapturePairedSelection(source.Second, budget)
            witness.CandidateCount = source.CandidateRowCount
            witness.Excluded = source.ExcludedPairs.Select(Function(pair) New WirePairedExclusion With {
                .Ordinal = pair.Ordinal, .Row = pair.FirstSource.WorksheetRow, .Reason = pair.Reason
            }).ToArray()
        End If
        If options.IncludeDescriptive Then
            Dim table = prepared.Tables(prepared.Tables.Count - 1)
            witness.Descriptive = CaptureTable(New OutputTableArtifact("table-" & table.Index.ToString(Invariant), table.Model), budget)
        End If
        Return witness
    End Function

    Private Shared Function WilcoxonBits(value As Double?) As String
        Return If(value.HasValue, DoubleBits(value.GetValueOrDefault()), Nothing)
    End Function

    ''' <summary>Corroborates the stored inference with the same bounded Core method on the
    ''' stored pairs. Workbook authorship and source freshness still require the source lease.</summary>
    Friend Shared Sub ValidateWilcoxonOutput(document As OutputDocument)
        Dim witness = document.Wilcoxon
        Dim primary = document.Artifacts.SingleOrDefault(Function(item) item.Id = WilcoxonTableId)
        If witness Is Nothing Then
            If primary IsNot Nothing Then Throw Invalid("A Wilcoxon table requires its preparation witness.")
            Return
        End If
        If Not TypeOf primary Is OutputTableArtifact OrElse document.OutlierWitness IsNot Nothing OrElse
            document.PairedWitness IsNot Nothing OrElse document.Spearman IsNot Nothing OrElse
            document.Artifacts.OfType(Of OutputPlotArtifact)().Any() OrElse witness.Version <> 1 OrElse
            witness.Method <> WilcoxonMethod OrElse Not [Enum].IsDefined(GetType(SpreadsheetHeaderMode), witness.HeaderMode) OrElse
            Not [Enum].IsDefined(GetType(UnexpectedNumericCellPolicy), witness.UnexpectedCells) Then
            Throw Invalid("Invalid Wilcoxon preparation witness or artifacts.")
        End If
        Dim alpha = ReadDouble(witness.Alpha)
        If Not (alpha >= 0.001R AndAlso alpha <= 0.999R) Then Throw Invalid("Invalid Wilcoxon alpha.")
        Dim budget As New Budget(), first = DecodeText(witness.FirstName, budget), second = DecodeText(witness.SecondName, budget)
        If primary.Caption <> WilcoxonCaption(first, second) Then Throw Invalid("Wilcoxon measurement labels disagree.")
        Dim measurements = ReadWilcoxonPairs(witness, budget)
        Dim model As New WilcoxonTest(measurements, first, second)
        Dim test = model.Compute()
        Dim walshUnavailable = witness.ShiftReason = WilcoxonShiftUnavailableReason.WalshResourceLimit.ToString()
        Dim shift = If(walshUnavailable, Nothing, model.ComputeShift(alpha))
        Dim signs = If(witness.IncludeSignTest, model.signTest(), Nothing)
        Dim expected As New WilcoxonSignedRankInference(model, test, shift, signs)
        If witness.Status <> expected.Status.ToString() OrElse witness.Nonzero <> expected.NonzeroDifferenceCount OrElse
            witness.Positive <> expected.PositiveDifferenceCount OrElse witness.Negative <> expected.NegativeDifferenceCount OrElse
            witness.W <> DoubleBits(expected.PositiveRankSum) OrElse Not String.Equals(witness.Z, WilcoxonBits(expected.Z), StringComparison.Ordinal) OrElse
            Not String.Equals(witness.NormalP, WilcoxonBits(expected.ApproximateP), StringComparison.Ordinal) OrElse
            Not String.Equals(witness.SignP, WilcoxonBits(expected.SignP), StringComparison.Ordinal) Then
            Throw Invalid("Wilcoxon inference disagrees with the stored pairs or options.")
        End If
        If walshUnavailable Then
            'A failed reservation can occur below the deterministic Walsh budget.
            'Its absence is attested by the warning and a fully blank interval.
            If expected.Differences.All(Function(value) value = expected.Differences(0)) OrElse
                witness.Shift IsNot Nothing OrElse witness.Lower IsNot Nothing OrElse witness.Upper IsNot Nothing OrElse
                witness.Attained IsNot Nothing OrElse witness.IntervalMethod <> WilcoxonIntervalMethod.None.ToString() Then
                Throw Invalid("Invalid Wilcoxon Walsh resource diagnostic.")
            End If
        ElseIf Not String.Equals(witness.Shift, WilcoxonBits(expected.ShiftEstimate), StringComparison.Ordinal) OrElse
            Not String.Equals(witness.Lower, WilcoxonBits(expected.ShiftLower), StringComparison.Ordinal) OrElse
            Not String.Equals(witness.Upper, WilcoxonBits(expected.ShiftUpper), StringComparison.Ordinal) OrElse
            Not String.Equals(witness.Attained, WilcoxonBits(expected.AttainedConfidenceLevel), StringComparison.Ordinal) OrElse
            witness.IntervalMethod <> expected.ShiftIntervalMethod.ToString() OrElse witness.ShiftReason <> expected.ShiftUnavailableReason.ToString() Then
            Throw Invalid("Wilcoxon inference disagrees with the stored pairs or options.")
        End If
        Dim counts = expected.ExactCounts
        If If(counts Is Nothing, witness.ExactCounts IsNot Nothing,
            witness.ExactCounts Is Nothing OrElse Not witness.ExactCounts.SequenceEqual({
                counts.TwoSided.ToString(Invariant), counts.Lower.ToString(Invariant),
                counts.Upper.ToString(Invariant), counts.Total.ToString(Invariant)}, StringComparer.Ordinal)) Then
            Throw Invalid("Wilcoxon exact counts disagree with the labelled sign distribution.")
        End If
        Dim reported = document.Artifacts.OfType(Of OutputTableArtifact)().ToArray()
        Dim computed = model.wrapResults(usePortableValues:=True).Select(Function(table) table.ToOutputModel()).ToList()
        If walshUnavailable Then
            Dim cells As Object(,) = {{"Hodges-Lehmann estimate of shift", ""},
                {"Shift estimate", Nothing}, {"Nominal confidence level", 1.0R - alpha},
                {"Interval lower limit", Nothing}, {"Interval upper limit", Nothing},
                {"Attained confidence level", Nothing}, {"Interval method", WilcoxonIntervalMethod.None.ToString()}}
            computed.Insert(1, New ResultTableOutputModel(cells, headerTopRows:=1))
        End If
        If reported.Length <> computed.Count + If(witness.IncludeDescriptive, 1, 0) OrElse
            witness.IncludeDescriptive <> (witness.Descriptive IsNot Nothing) Then Throw Invalid("Wilcoxon supplementary tables disagree with options.")
        For i = 0 To reported.Length - 1
            Dim id = If(i = 0, WilcoxonTableId, "table-" & i.ToString(Invariant))
            If reported(i).Id <> id Then Throw Invalid("Wilcoxon table order or identity disagrees.")
            Dim actual = CaptureTable(reported(i), budget)
            Dim reference = If(i < computed.Count, CaptureTable(New OutputTableArtifact(id, computed(i)), budget), witness.Descriptive)
            If Serialize(actual) <> Serialize(reference) Then Throw Invalid("A Wilcoxon table or numeric role disagrees with the stored inference.")
        Next
        If witness.IncludeDescriptive Then
            ValidateWilcoxonDescriptive(reported(reported.Length - 1).Model, measurements, expected.Differences, first, second)
        End If
        Dim warnings As New HashSet(Of String)(document.Artifacts.OfType(Of OutputDiagnosticArtifact)().
            Where(Function(item) item.Severity = OutputDiagnosticSeverity.Warning).Select(Function(item) item.Code), StringComparer.Ordinal)
        If warnings.Contains("WILCOXON_NO_NONZERO_DIFFERENCES") <> (expected.NonzeroDifferenceCount = 0) OrElse
            warnings.Contains("WILCOXON_EXACT_UNAVAILABLE") <> (expected.NonzeroDifferenceCount > 60) OrElse
            warnings.Contains("WILCOXON_SHIFT_INTERVAL_UNAVAILABLE") <> (walshUnavailable OrElse expected.ShiftIntervalMethod = WilcoxonIntervalMethod.None) Then
            Throw Invalid("Wilcoxon inference diagnostics disagree with availability.")
        End If
    End Sub

    Private Shared Function ReadWilcoxonPairs(witness As WilcoxonWitness, budget As Budget) As Double(,)
        If witness.Pairs Is Nothing OrElse witness.Pairs.Length = 0 OrElse witness.Pairs.Length > MaximumPairs OrElse
            witness.Excluded Is Nothing OrElse witness.Excluded.Length > MaximumPairs OrElse
            witness.CandidateCount <> witness.Pairs.Length + witness.Excluded.Length OrElse witness.CandidateCount > MaximumPairs OrElse
            (witness.FirstSource Is Nothing) <> (witness.SecondSource Is Nothing) Then Throw Invalid("Invalid Wilcoxon pair partition.")
        Dim attached = witness.FirstSource IsNot Nothing, overlapStart = 0, overlapEnd = 0
        If attached Then
            Dim first = witness.FirstSource, second = witness.SecondSource
            Dim firstEnd = ValidatePairedSelection(first, budget), secondEnd = ValidatePairedSelection(second, budget)
            If first.BookId <> second.BookId OrElse first.SheetId <> second.SheetId OrElse
                first.Revision <> second.Revision OrElse first.Dialect <> second.Dialect OrElse first.Column = second.Column OrElse
                Not String.Equals(DecodeText(first.Book, budget), DecodeText(second.Book, budget), StringComparison.OrdinalIgnoreCase) OrElse
                Not String.Equals(DecodeText(first.Sheet, budget), DecodeText(second.Sheet, budget), StringComparison.OrdinalIgnoreCase) OrElse
                first.Header <> second.Header OrElse CLng(first.RowCount) + second.RowCount > MaximumPairs * 2 OrElse
                (witness.HeaderMode = CInt(SpreadsheetHeaderMode.Required) AndAlso Not first.Header) OrElse
                (witness.HeaderMode = CInt(SpreadsheetHeaderMode.None) AndAlso first.Header) Then
                Throw Invalid("Wilcoxon source owners, roles, header or cell budget disagree.")
            End If
            overlapStart = Math.Max(first.StartRow + If(first.Header, 1, 0), second.StartRow + If(second.Header, 1, 0))
            overlapEnd = Math.Min(firstEnd, secondEnd)
            If overlapStart > overlapEnd OrElse witness.CandidateCount <> overlapEnd - overlapStart + 1 Then
                Throw Invalid("Wilcoxon source overlap disagrees with the candidate count.")
            End If
        ElseIf witness.Excluded.Length <> 0 Then
            Throw Invalid("A detached Wilcoxon input cannot claim worksheet exclusions.")
        End If
        Dim firstSeen As New HashSet(Of Tuple(Of Integer, Integer)), secondSeen As New HashSet(Of Tuple(Of Integer, Integer))
        Dim measurements(witness.Pairs.Length - 1, 1) As Double
        Dim admitted As New HashSet(Of Integer), priorRow = 0
        For i = 0 To witness.Pairs.Length - 1
            Dim pair = witness.Pairs(i)
            If pair Is Nothing OrElse pair.Ordinal <> i + 1 Then Throw Invalid("Missing, duplicate or reordered Wilcoxon pair.")
            Dim first = ValidatePairedValue(pair.First, firstSeen), second = ValidatePairedValue(pair.Second, secondSeen)
            Dim difference = first - second
            If Not NormalFinite(difference) OrElse pair.Difference <> DoubleBits(difference) Then
                Throw Invalid("Wilcoxon differences must equal first minus second in binary64.")
            End If
            measurements(i, 0) = first
            measurements(i, 1) = second
            If attached Then
                Dim row = pair.First.WorksheetRow
                If row <= priorRow OrElse row < overlapStart OrElse row > overlapEnd OrElse pair.Second.WorksheetRow <> row OrElse
                    pair.OriginalOrdinal.GetValueOrDefault() <> row - overlapStart + 1 Then
                    Throw Invalid("Wilcoxon physical row or aligned ordinal disagrees.")
                End If
                ValidatePairedMembership(pair.First, witness.FirstSource)
                ValidatePairedMembership(pair.Second, witness.SecondSource)
                priorRow = row
                admitted.Add(pair.OriginalOrdinal.Value)
            ElseIf pair.OriginalOrdinal.HasValue OrElse pair.First.WorksheetRow <> 0 OrElse pair.First.WorksheetColumn <> 0 OrElse
                pair.Second.WorksheetRow <> 0 OrElse pair.Second.WorksheetColumn <> 0 Then
                Throw Invalid("A detached Wilcoxon pair cannot claim a physical worksheet identity.")
            End If
        Next
        Dim priorExcluded = 0
        For Each exclusion In witness.Excluded
            If exclusion Is Nothing OrElse exclusion.Ordinal <= priorExcluded OrElse exclusion.Ordinal > witness.CandidateCount OrElse
                exclusion.Row <> overlapStart + exclusion.Ordinal - 1 OrElse admitted.Contains(exclusion.Ordinal) OrElse
                (exclusion.Reason <> "unexpected-observation" AndAlso exclusion.Reason <> "incomplete-pair") Then
                Throw Invalid("Invalid excluded Wilcoxon worksheet identity.")
            End If
            priorExcluded = exclusion.Ordinal
        Next
        Return measurements
    End Function

    Private Shared Sub ValidateWilcoxonDescriptive(table As ResultTableOutputModel, input As Double(,),
                                                    differences As IReadOnlyList(Of Double), first As String, second As String)
        If table.RowCount <> 19 OrElse table.ColumnCount <> 4 OrElse table.TitleRows <> 1 OrElse table.HeaderTopRows <> 1 OrElse
            table.HeaderLeftColumns <> 0 OrElse table.FooterRows <> 0 OrElse Not table.IsResultTable OrElse table.PvalueColumns.Count <> 0 OrElse
            Not Object.Equals(table.Values(0, 0), "Descriptive Statistics") OrElse
            Not Object.Equals(table.Values(2, 0), "Valid Data") OrElse Not Object.Equals(table.Values(14, 0), "Minimum") OrElse
            Not Object.Equals(table.Values(15, 0), "Maximum") OrElse Not Object.Equals(table.Values(18, 0), "Two-sided p-value") Then
            Throw Invalid("Invalid Wilcoxon descriptive layout.")
        End If
        Dim names = {first, second, "Difference: " & first & " - " & second}
        Dim pColumns As New List(Of Integer)
        For column = 1 To 3
            Dim columnIndex = column - 1
            Dim sample = If(column = 3, differences.ToArray(), Enumerable.Range(0, differences.Count).
                Select(Function(row) input(row, columnIndex)).ToArray())
            If Not Object.Equals(table.Values(1, column), names(columnIndex)) OrElse
                Not Object.Equals(table.Values(2, column), sample.Length) OrElse
                Not TypeOf table.Values(14, column) Is Double OrElse CDbl(table.Values(14, column)) <> sample.Min() OrElse
                Not TypeOf table.Values(15, column) Is Double OrElse CDbl(table.Values(15, column)) <> sample.Max() Then
                Throw Invalid("Wilcoxon descriptives disagree with the admitted measurements.")
            End If
            For row = 3 To table.RowCount - 1
                Dim value = table.Values(row, column)
                If TypeOf value Is Double AndAlso Not NormalFinite(CDbl(value)) Then Throw Invalid("Nonfinite Wilcoxon descriptive value.")
            Next
            Dim pValue = table.Values(18, column)
            If pValue IsNot Nothing Then
                If Not TypeOf pValue Is Double OrElse Not (CDbl(pValue) >= 0.0R AndAlso CDbl(pValue) <= 1.0R) Then
                    Throw Invalid("Invalid Wilcoxon descriptive probability.")
                End If
                pColumns.Add(column + 1)
            End If
        Next
        If table.PvalueCells.Count <> pColumns.Count OrElse Not table.PvalueCells.Select(Function(cell) cell.BodyColumn).
            SequenceEqual(pColumns) OrElse table.PvalueCells.Any(Function(cell) cell.BodyRow <> 17) Then
            Throw Invalid("Wilcoxon descriptive p-value roles disagree.")
        End If
    End Sub

    Private Shared Function WilcoxonMemberShape(owner As String, member As String) As String
        If owner <> "wilcoxon-witness" Then Return Nothing
        Select Case member
            Case "version", "headerMode", "unexpectedCells", "candidateCount", "nonzero", "positive", "negative" : Return "number"
            Case "method", "alpha", "firstName", "secondName", "status", "w", "intervalMethod", "shiftReason" : Return "string"
            Case "z", "normalP", "shift", "lower", "upper", "attained", "signP" : Return "string?"
            Case "firstSource", "secondSource" : Return "object:paired-selection?"
            Case "pairs" : Return "array:paired-row"
            Case "excluded" : Return "array:paired-exclusion"
            Case "exactCounts" : Return "array:string?"
            Case "includeSignTest", "includeDescriptive" : Return "boolean"
            Case "descriptive" : Return "object:table?"
        End Select
        Return Nothing
    End Function

    <DataContract(Name:="wilcoxon-witness", Namespace:=ContractNamespace)>
    Friend NotInheritable Class WilcoxonWitness
        <DataMember(Name:="version", Order:=0, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="method", Order:=1, IsRequired:=True)> Public Property Method As String
        <DataMember(Name:="alpha", Order:=2, IsRequired:=True)> Public Property Alpha As String
        <DataMember(Name:="headerMode", Order:=3, IsRequired:=True)> Public Property HeaderMode As Integer
        <DataMember(Name:="unexpectedCells", Order:=4, IsRequired:=True)> Public Property UnexpectedCells As Integer
        <DataMember(Name:="firstName", Order:=5, IsRequired:=True)> Public Property FirstName As String
        <DataMember(Name:="secondName", Order:=6, IsRequired:=True)> Public Property SecondName As String
        <DataMember(Name:="firstSource", Order:=7, IsRequired:=True)> Public Property FirstSource As WirePairedSelection
        <DataMember(Name:="secondSource", Order:=8, IsRequired:=True)> Public Property SecondSource As WirePairedSelection
        <DataMember(Name:="pairs", Order:=9, IsRequired:=True)> Public Property Pairs As WirePairedRow()
        <DataMember(Name:="candidateCount", Order:=10, IsRequired:=True)> Public Property CandidateCount As Integer
        <DataMember(Name:="excluded", Order:=11, IsRequired:=True)> Public Property Excluded As WirePairedExclusion()
        <DataMember(Name:="status", Order:=12, IsRequired:=True)> Public Property Status As String
        <DataMember(Name:="nonzero", Order:=13, IsRequired:=True)> Public Property Nonzero As Integer
        <DataMember(Name:="positive", Order:=14, IsRequired:=True)> Public Property Positive As Integer
        <DataMember(Name:="negative", Order:=15, IsRequired:=True)> Public Property Negative As Integer
        <DataMember(Name:="w", Order:=16, IsRequired:=True)> Public Property W As String
        <DataMember(Name:="z", Order:=17, IsRequired:=True)> Public Property Z As String
        <DataMember(Name:="normalP", Order:=18, IsRequired:=True)> Public Property NormalP As String
        <DataMember(Name:="exactCounts", Order:=19, IsRequired:=True)> Public Property ExactCounts As String()
        <DataMember(Name:="shift", Order:=20, IsRequired:=True)> Public Property Shift As String
        <DataMember(Name:="lower", Order:=21, IsRequired:=True)> Public Property Lower As String
        <DataMember(Name:="upper", Order:=22, IsRequired:=True)> Public Property Upper As String
        <DataMember(Name:="attained", Order:=23, IsRequired:=True)> Public Property Attained As String
        <DataMember(Name:="intervalMethod", Order:=24, IsRequired:=True)> Public Property IntervalMethod As String
        <DataMember(Name:="shiftReason", Order:=25, IsRequired:=True)> Public Property ShiftReason As String
        <DataMember(Name:="signP", Order:=26, IsRequired:=True)> Public Property SignP As String
        <DataMember(Name:="includeSignTest", Order:=27, IsRequired:=True)> Public Property IncludeSignTest As Boolean
        <DataMember(Name:="includeDescriptive", Order:=28, IsRequired:=True)> Public Property IncludeDescriptive As Boolean
        <DataMember(Name:="descriptive", Order:=29, IsRequired:=True)> Public Property Descriptive As WireTable
    End Class
End Class
