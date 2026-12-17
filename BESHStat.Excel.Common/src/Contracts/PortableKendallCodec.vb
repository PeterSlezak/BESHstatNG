Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.Serialization
Imports BESHStatNG.Core

Partial Public NotInheritable Class PortableOutputCodec
    Friend Const KendallTableId As String = "table-kendall-rank-correlation"
    Private Const KendallMethod As String = "kendall-tau-b"
    Private Const KendallConfidencePrefix As String = "Approximate "
    Private Const KendallConfidenceSuffix As String = "% Confidence Interval"

    Friend Shared Function CaptureKendallWitness(prepared As KendallCorrelationAnalysisResult) As KendallWitness
        Dim detail = prepared.Inference, budget As New Budget()
        Dim witness As New KendallWitness With {
            .Version = 2,
            .Method = KendallMethod,
            .Input = CaptureRankInput(prepared.Input, budget),
            .Reason = detail.UnavailableReason.ToString(),
            .Alpha = DoubleBits(detail.Alpha),
            .Tau = OptionalKendallBits(detail.Tau),
            .ConfidenceLabel = EncodeText(DirectCast(prepared.Tables(0).Model.Values(3, 0), String), budget),
            .IncludeDescriptive = prepared.Options.IncludeDescriptive
        }
        If detail.NormalP.HasValue OrElse detail.NormalLower.HasValue OrElse detail.NormalUpper.HasValue Then
            witness.Normal = New KendallNormalWitness With {
                .TwoSided = OptionalKendallBits(detail.NormalP), .Lower = OptionalKendallBits(detail.NormalLower), .Upper = OptionalKendallBits(detail.NormalUpper)
            }
        End If
        If detail.ExactP.HasValue Then witness.Exact = {DoubleBits(detail.ExactP.Value), DoubleBits(detail.ExactLower.Value), DoubleBits(detail.ExactUpper.Value)}
        If detail.ConfidenceLower.HasValue Then witness.Limits = {DoubleBits(detail.ConfidenceLower.Value), DoubleBits(detail.ConfidenceUpper.Value)}
        If prepared.Tables.Count = 2 Then witness.Descriptive = CaptureTable(New OutputTableArtifact("table-1", prepared.Tables(1).Model), budget)
        Return witness
    End Function

    Private Shared Function OptionalKendallBits(value As Double?) As String
        Return If(value.HasValue, DoubleBits(value.GetValueOrDefault()), Nothing)
    End Function

    Friend Shared Sub ValidateKendallOutput(document As OutputDocument)
        Dim witness = document.Kendall
        Dim primary = document.Artifacts.SingleOrDefault(Function(item) item.Id = KendallTableId)
        If witness Is Nothing Then
            If primary IsNot Nothing OrElse document.Artifacts.OfType(Of OutputTableArtifact)().Any(
                Function(table) table.Model.RowCount > 0 AndAlso table.Model.ColumnCount > 0 AndAlso
                    (table.Model.RowCount > 0 AndAlso table.Model.ColumnCount > 0 AndAlso
                     Object.Equals(table.Model.Values(0, 0), KendallCorrelationApplicationService.TableHeading))) Then
                Throw Invalid("A Kendall table requires its completed Kendall result.")
            End If
            Return
        End If
        If Not TypeOf primary Is OutputTableArtifact OrElse (witness.Version <> 1 AndAlso witness.Version <> 2) OrElse witness.Method <> KendallMethod OrElse
            document.Artifacts.OfType(Of OutputPlotArtifact)().Any() Then Throw Invalid("Invalid Kendall analysis or artifacts.")

        Dim budget As New Budget(), pairs = ReadRankInput(witness.Input, budget)
        Dim n = pairs(0).Length, alpha = ReadDouble(witness.Alpha)
        If Not KendallCorrelationApplicationService.IsAlpha(alpha) Then Throw Invalid("Invalid Kendall alpha.")
        Dim corrected = witness.Version = 2
        Dim domain = If(corrected, KendallCorrelationApplicationService.InspectCorrectedDomain(pairs(0), pairs(1)),
                        KendallCorrelationApplicationService.InspectDomain(pairs(0), pairs(1)))
        Dim tau As Double? = Nothing
        If witness.Tau IsNot Nothing Then
            tau = ReadDouble(witness.Tau)
            If Not NormalFinite(tau.Value) OrElse Math.Abs(tau.Value) > 1.0R Then Throw Invalid("Invalid Kendall coefficient.")
        End If
        If witness.Reason <> domain.Reason.ToString() OrElse tau.HasValue <> (domain.Reason = KendallUnavailableReason.None) Then
            Throw Invalid("Kendall coefficient availability disagrees with the admitted pairs.")
        End If

        Dim normal = ValidateKendallNormal(witness.Normal, n, tau, domain.HasTies, corrected)
        Dim exact = ValidateKendallExact(witness.Exact, n, tau, domain.HasTies, corrected)
        Dim limits = ValidateKendallLimits(witness.Limits, tau)
        Dim label = DecodeText(witness.ConfidenceLabel, budget)
        If Not label.StartsWith(KendallConfidencePrefix, StringComparison.Ordinal) OrElse Not label.EndsWith(KendallConfidenceSuffix, StringComparison.Ordinal) Then
            Throw Invalid("Invalid Kendall confidence interval label.")
        End If
        Dim level = label.Substring(KendallConfidencePrefix.Length, label.Length - KendallConfidencePrefix.Length - KendallConfidenceSuffix.Length)
        If Math.Abs(SpearmanDisplayNumber(level) - 100.0R * (1.0R - alpha)) > 1.0E-10R Then Throw Invalid("Kendall confidence level disagrees with alpha.")
        ValidateKendallTable(DirectCast(primary, OutputTableArtifact).Model, n, label, witness, normal, exact, limits)

        Dim tables = document.Artifacts.OfType(Of OutputTableArtifact)().ToArray()
        Dim warnings As New HashSet(Of String)(document.Artifacts.OfType(Of OutputDiagnosticArtifact)().
            Where(Function(item) item.Severity = OutputDiagnosticSeverity.Warning).Select(Function(item) item.Code), StringComparer.Ordinal)
        If tables.Length <> If(witness.Descriptive Is Nothing, 1, 2) OrElse tables(0).Id <> KendallTableId OrElse
            (tables.Length = 2 AndAlso (Not witness.IncludeDescriptive OrElse tables(1).Id <> "table-1")) OrElse
            warnings.Contains("KENDALL_DESCRIPTIVE_UNAVAILABLE") <> (witness.IncludeDescriptive AndAlso witness.Descriptive Is Nothing) Then
            Throw Invalid("Kendall descriptive selection or artifacts disagree.")
        End If
        If tables.Length = 2 Then
            Dim names = {DecodeText(witness.Input.FirstName, budget), DecodeText(witness.Input.SecondName, budget)}
            ValidateSpearmanDescriptive(tables(1), witness.Descriptive, names, pairs, budget)
        End If
    End Sub

    Private Shared Function ValidateKendallNormal(normal As KendallNormalWitness, n As Integer, tau As Double?, hasTies As Boolean, corrected As Boolean) As String()
        Dim expected = If(Not tau.HasValue, (False, False, False),
                          If(corrected, (True, True, True), KendallCorrelationApplicationService.NormalAvailability(n, tau.GetValueOrDefault(), hasTies)))
        If (normal Is Nothing) <> Not expected.Item2 Then Throw Invalid("Kendall normal inference availability disagrees.")
        If normal Is Nothing Then Return {Nothing, Nothing, Nothing}
        If (normal.TwoSided IsNot Nothing) <> expected.Item1 OrElse normal.Lower Is Nothing OrElse
            (normal.Upper IsNot Nothing) <> expected.Item3 Then Throw Invalid("Kendall normal tail availability disagrees.")
        Dim lower = ReadKendallProbability(normal.Lower)
        Dim upper = If(normal.Upper Is Nothing, 0.0R, ReadKendallProbability(normal.Upper))
        If normal.Upper IsNot Nothing AndAlso Math.Abs(lower + upper - 1.0R) > 2.0E-15R Then Throw Invalid("Kendall normal tails disagree.")
        If normal.TwoSided IsNot Nothing AndAlso Not KendallTailsAgree(ReadKendallProbability(normal.TwoSided), 2.0R * Math.Min(lower, upper), corrected) Then
            Throw Invalid("Kendall normal two-sided p-value disagrees with the tails.")
        End If
        Return {normal.TwoSided, normal.Lower, normal.Upper}
    End Function

    Private Shared Function KendallTailsAgree(actual As Double, expected As Double, corrected As Boolean) As Boolean
        Dim tolerance = If(corrected, Math.Max(Double.Epsilon, expected * 4.0E-13R), 2.0E-15R)
        Return Math.Abs(actual - expected) <= tolerance
    End Function

    Private Shared Function ValidateKendallExact(exact As String(), n As Integer, tau As Double?, hasTies As Boolean, corrected As Boolean) As String()
        If (exact IsNot Nothing) <> (tau.HasValue AndAlso (n <= 10 OrElse (corrected AndAlso n <= 29 AndAlso Not hasTies))) Then Throw Invalid("Kendall exact inference availability disagrees.")
        If exact Is Nothing Then Return Array.Empty(Of String)()
        If exact.Length <> 3 Then Throw Invalid("Invalid Kendall exact inference fields.")
        Dim p = ReadKendallProbability(exact(0)), lower = ReadKendallProbability(exact(1)), upper = ReadKendallProbability(exact(2))
        If n > 10 Then
            Dim expected = If(tau.Value = 0.0R, 1.0R, 2.0R * If(tau.Value < 0.0R, lower, upper))
            If p <= 0.0R OrElse lower <= 0.0R OrElse upper <= 0.0R OrElse lower + upper < 1.0R - 2.0E-15R OrElse
                Not KendallTailsAgree(p, expected, True) Then Throw Invalid("Kendall exact inversion probabilities disagree.")
            Return exact
        End If
        Dim permutations = 1
        For i = 2 To n
            permutations *= i
        Next
        Dim masses = {p * permutations, lower * permutations, upper * permutations}
        Dim counts = masses.Select(Function(mass) Math.Round(mass)).ToArray()
        Dim observedTail = If(tau.Value < 0.0R, lower, upper)
        If counts.Where(Function(count, i) count < 1.0R OrElse Math.Abs(count - masses(i)) > 1.0E-8R).Any() OrElse
            counts(1) + counts(2) <= permutations OrElse p < observedTail OrElse
            (tau.Value = 0.0R AndAlso p <> 1.0R) Then Throw Invalid("Kendall conditional permutation probabilities disagree.")
        Return exact
    End Function

    Private Shared Function ValidateKendallLimits(limits As String(), tau As Double?) As String()
        If (limits IsNot Nothing) <> tau.HasValue Then Throw Invalid("Kendall confidence interval availability disagrees.")
        If limits Is Nothing Then Return {Nothing, Nothing}
        If limits.Length <> 2 Then Throw Invalid("Invalid Kendall confidence interval bounds.")
        Dim lower = ReadDouble(limits(0)), upper = ReadDouble(limits(1))
        If Not NormalFinite(lower) OrElse Not NormalFinite(upper) OrElse lower < -1.0R OrElse upper > 1.0R OrElse
            lower > tau.Value OrElse upper < tau.Value Then Throw Invalid("Invalid Kendall confidence interval bounds.")
        Return limits
    End Function

    Private Shared Function ReadKendallProbability(bits As String) As Double
        Dim value = ReadDouble(bits)
        If Not NormalFinite(value) OrElse value < 0.0R OrElse value > 1.0R Then Throw Invalid("Invalid Kendall probability.")
        Return value
    End Function

    Private Shared Sub ValidateKendallTable(table As ResultTableOutputModel, n As Integer, label As String, witness As KendallWitness,
                                           normal As String(), exact As String(), limits As String())
        Dim rows = If(exact.Length = 0, 8, 10)
        If table.RowCount <> rows OrElse table.ColumnCount <> 3 OrElse table.TitleRows <> 0 OrElse table.HeaderTopRows <> 1 OrElse
            table.HeaderLeftColumns <> 0 OrElse table.FooterRows <> 0 OrElse Not table.IsResultTable OrElse table.PvalueColumns.Count <> 0 OrElse
            Not Object.Equals(table.Values(0, 0), KendallCorrelationApplicationService.TableHeading) OrElse
            Not EmptyKendallHeader(table.Values(0, 1)) OrElse Not EmptyKendallHeader(table.Values(0, 2)) OrElse
            Not Object.Equals(table.Values(1, 1), n) Then Throw Invalid("Kendall primary table layout disagrees.")
        For row = 1 To rows - 1
            If Not Object.Equals(table.Values(row, 0), If(row = 3, label, KendallCorrelationApplicationService.TableLabels(row - 1))) OrElse
                (row <> 3 AndAlso table.Values(row, 2) IsNot Nothing) Then Throw Invalid("Kendall table labels or columns disagree.")
        Next
        CheckKendallBinaryCell(table.Values(2, 1), witness.Tau)
        CheckKendallBinaryCell(table.Values(3, 1), limits(0))
        CheckKendallBinaryCell(table.Values(3, 2), limits(1))
        For row = 4 To 6
            CheckKendallBinaryCell(table.Values(row, 1), normal(row - 4))
        Next
        For row = 7 To rows - 1
            CheckKendallBinaryCell(table.Values(row, 1), If(exact.Length = 0, Nothing, exact(row - 7)))
        Next
        Dim pRows = Enumerable.Range(4, rows - 4).Where(Function(row) table.Values(row, 1) IsNot Nothing).ToArray()
        If Not pRows.SequenceEqual(table.PvalueCells.Select(Function(cell) cell.BodyRow)) OrElse
            table.PvalueCells.Any(Function(cell) cell.BodyColumn <> 2) Then Throw Invalid("Kendall p-value cell roles disagree.")
    End Sub

    Private Shared Function EmptyKendallHeader(cell As Object) As Boolean
        Return cell Is Nothing OrElse Object.Equals(cell, String.Empty)
    End Function

    Private Shared Sub CheckKendallBinaryCell(cell As Object, bits As String)
        If bits Is Nothing Then
            If cell IsNot Nothing Then Throw Invalid("An unavailable Kendall value must be blank.")
        ElseIf Not TypeOf cell Is Double OrElse DoubleBits(CDbl(cell)) <> bits Then
            Throw Invalid("Kendall table values disagree with the completed result.")
        End If
    End Sub

    Private Shared Function KendallMemberShape(owner As String, name As String) As String
        Select Case owner
            Case "kendall-witness"
                Select Case name
                    Case "version" : Return "number"
                    Case "method", "reason", "alpha", "confidenceLabel" : Return "string"
                    Case "input" : Return "object:rank-input"
                    Case "tau" : Return "string?"
                    Case "normal" : Return "object:kendall-normal?"
                    Case "exact", "limits" : Return "array:string?"
                    Case "includeDescriptive" : Return "boolean"
                    Case "descriptive" : Return "object:table?"
                End Select
            Case "kendall-normal"
                Select Case name
                    Case "twoSided", "lower", "upper" : Return "string?"
                End Select
        End Select
        Return Nothing
    End Function

    <DataContract(Name:="kendall-witness", Namespace:=ContractNamespace)>
    Friend NotInheritable Class KendallWitness
        <DataMember(Name:="version", Order:=0, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="method", Order:=1, IsRequired:=True)> Public Property Method As String
        <DataMember(Name:="input", Order:=2, IsRequired:=True)> Public Property Input As RankInputWitness
        <DataMember(Name:="alpha", Order:=3, IsRequired:=True)> Public Property Alpha As String
        <DataMember(Name:="reason", Order:=4, IsRequired:=True)> Public Property Reason As String
        <DataMember(Name:="tau", Order:=5, EmitDefaultValue:=False)> Public Property Tau As String
        <DataMember(Name:="normal", Order:=6, EmitDefaultValue:=False)> Public Property Normal As KendallNormalWitness
        <DataMember(Name:="exact", Order:=7, EmitDefaultValue:=False)> Public Property Exact As String()
        <DataMember(Name:="limits", Order:=8, EmitDefaultValue:=False)> Public Property Limits As String()
        <DataMember(Name:="confidenceLabel", Order:=9, IsRequired:=True)> Public Property ConfidenceLabel As String
        <DataMember(Name:="includeDescriptive", Order:=10, IsRequired:=True)> Public Property IncludeDescriptive As Boolean
        <DataMember(Name:="descriptive", Order:=11, EmitDefaultValue:=False)> Public Property Descriptive As WireTable
    End Class

    <DataContract(Name:="kendall-normal", Namespace:=ContractNamespace)>
    Friend NotInheritable Class KendallNormalWitness
        <DataMember(Name:="twoSided", Order:=0, EmitDefaultValue:=False)> Public Property TwoSided As String
        <DataMember(Name:="lower", Order:=1, IsRequired:=True)> Public Property Lower As String
        <DataMember(Name:="upper", Order:=2, EmitDefaultValue:=False)> Public Property Upper As String
    End Class
End Class
