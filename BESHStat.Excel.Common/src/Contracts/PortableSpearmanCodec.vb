Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Runtime.Serialization
Imports BESHStatNG.Core

Partial Public NotInheritable Class PortableOutputCodec
    Friend Const SpearmanTableId As String = "table-spearman-rank-correlation"
    Private Const SpearmanMethod As String = "spearman-midranks"
    Private Const FisherPrefix As String = "Approximate Fisher "
    Private Const FisherSuffix As String = "% Confidence Interval"
    Private Shared ReadOnly SpearmanLabels As String() = {
        "Number of valid data pairs", "Rho", Nothing, "Two-sided p-value (approx.)",
        "Low-side p-value (approx.)", "Upper-side p-value (approx.)", "Exact Two sided p-value",
        "Exact Low-side p-value", "Exact Upper-side p-value"
    }

    ''' <summary>Attests to the completed calculation and its ordered admitted inputs. The lexical
    ''' interval is a display value; independent binary64 limits are also carried. A source lease,
    ''' rather than the witness, establishes that physical cells belong to a real workbook.</summary>
    Friend Shared Function CaptureSpearmanWitness(prepared As SpearmanCorrelationAnalysisResult) As SpearmanWitness
        Dim input = prepared.Input, detail = prepared.Inference, source = input.Provenance, budget As New Budget()
        If input.Count > MaximumPairs OrElse input.Count <> detail.SampleSize Then Throw Invalid("Invalid Spearman pair count.")
        Dim observations(input.Count - 1) As WireSpearmanPair
        For i = 0 To observations.Length - 1
            Dim pair = input.Pairs(i), first = CapturePairedValue(pair.First), second = CapturePairedValue(pair.Second)
            If source Is Nothing Then
                first.WorksheetRow = 0 : first.WorksheetColumn = 0
                second.WorksheetRow = 0 : second.WorksheetColumn = 0
            End If
            observations(i) = New WireSpearmanPair With {
                .Ordinal = i + 1,
                .OriginalOrdinal = If(source Is Nothing, Nothing, CType(source.PairOrdinals(i), Integer?)),
                .First = first, .Second = second
            }
        Next
        Dim primary = prepared.Tables(0).Model
        Dim result As New SpearmanWitness With {
            .Version = 1, .Method = SpearmanMethod, .Alpha = DoubleBits(detail.Alpha),
            .FirstName = EncodeText(input.FirstName, budget), .SecondName = EncodeText(input.SecondName, budget),
            .Pairs = observations, .CandidateCount = input.Count, .Excluded = Array.Empty(Of WirePairedExclusion)(),
            .Reason = detail.UnavailableReason.ToString(), .Rho = SpearmanBits(detail.Rho),
            .Df = If(detail.TAvailable, CType(input.Count - 2, Integer?), Nothing),
            .Student = If(detail.TAvailable, New String() {DoubleBits(detail.P), DoubleBits(detail.TLower), DoubleBits(detail.TUpper)}, Nothing),
            .Exact = If(detail.ExactAvailable, New String() {DoubleBits(detail.ExactP), DoubleBits(detail.ExactLower), DoubleBits(detail.ExactUpper)}, Nothing),
            .Limits = If(detail.HasConfidenceInterval, New String() {DoubleBits(detail.ConfidenceLower), DoubleBits(detail.ConfidenceUpper)}, Nothing),
            .ConfidenceLabel = EncodeText(DirectCast(primary.Values(3, 0), String), budget),
            .IncludeDescriptive = prepared.Options.IncludeDescriptive
        }
        If source IsNot Nothing Then
            result.FirstSource = CapturePairedSelection(source.First, budget)
            result.SecondSource = CapturePairedSelection(source.Second, budget)
            result.CandidateCount = source.CandidateRowCount
            result.Excluded = source.ExcludedPairs.Select(Function(pair) New WirePairedExclusion With {
                .Ordinal = pair.Ordinal, .Row = pair.FirstSource.WorksheetRow, .Reason = pair.Reason
            }).ToArray()
        End If
        If prepared.Tables.Count > 1 Then
            result.Descriptive = CaptureTable(New OutputTableArtifact("table-1", prepared.Tables(1).Model), budget)
        End If
        Return result
    End Function

    Private Shared Function SpearmanBits(value As Double) As String
        Return If(NormalFinite(value), DoubleBits(value), Nothing)
    End Function

    Friend Shared Sub ValidateSpearmanOutput(document As OutputDocument)
        Dim witness = document.Spearman
        Dim primary = document.Artifacts.SingleOrDefault(Function(item) item.Id = SpearmanTableId)
        If witness Is Nothing Then
            If primary IsNot Nothing Then Throw Invalid("A Spearman table requires its preparation witness.")
            Return
        End If
        If Not TypeOf primary Is OutputTableArtifact OrElse document.OutlierWitness IsNot Nothing OrElse document.PairedWitness IsNot Nothing OrElse
            witness.Version <> 1 OrElse witness.Method <> SpearmanMethod OrElse
            document.Artifacts.OfType(Of OutputPlotArtifact)().Any() Then Throw Invalid("Invalid Spearman preparation witness or artifacts.")
        Dim budget As New Budget(), names = {DecodeText(witness.FirstName, budget), DecodeText(witness.SecondName, budget)}
        Dim pairs = ReadSpearmanPairs(witness, budget)
        Dim alpha = ReadDouble(witness.Alpha)
        If Not NormalFinite(alpha) OrElse alpha < 0.001R OrElse alpha > 0.999R Then Throw Invalid("Invalid Spearman alpha.")
        Dim n = pairs(0).Length, rho As Double? = ExpectedSpearmanRho(pairs(0), pairs(1))
        Dim expectedReason = If(n < 2, "InsufficientPairs", If(rho.HasValue, "None", "ConstantRanks"))
        If witness.Reason <> expectedReason OrElse rho.HasValue <> (witness.Rho IsNot Nothing) Then Throw Invalid("Inconsistent Spearman coefficient availability.")
        If rho.HasValue Then
            Dim storedRho = ReadDouble(witness.Rho)
            If Not NormalFinite(storedRho) OrElse Math.Abs(storedRho) > 1 OrElse
                Math.Abs(storedRho - rho.Value) > 8.0E-15R OrElse
                (Math.Abs(storedRho) = 1.0R) <> (Math.Abs(rho.Value) = 1.0R) Then
                Throw Invalid("Spearman coefficient disagrees with admitted midranks.")
            End If
            rho = storedRho
        End If
        Dim hasT = rho.HasValue AndAlso n >= 3, hasExact = rho.HasValue AndAlso n <= 10
        Dim hasLimits = rho.HasValue AndAlso n >= 4 AndAlso Math.Abs(rho.GetValueOrDefault()) < 1.0R
        If hasT <> (witness.Student IsNot Nothing) OrElse hasT <> witness.Df.HasValue OrElse
            (hasT AndAlso witness.Df.GetValueOrDefault() <> n - 2) OrElse
            hasExact <> (witness.Exact IsNot Nothing) OrElse hasLimits <> (witness.Limits IsNot Nothing) Then
            Throw Invalid("Inconsistent Spearman inference availability.")
        End If
        Dim t = ReadSpearmanProbabilities(witness.Student), exact = ReadSpearmanProbabilities(witness.Exact)
        If hasT Then ValidateSpearmanT(t, rho.Value)
        If hasExact Then ValidateSpearmanExact(exact, n, rho.Value)
        Dim model = DirectCast(primary, OutputTableArtifact).Model
        ValidateSpearmanPrimary(model, witness, n, rho, alpha, t, exact, budget)
        Dim warnings As New HashSet(Of String)(document.Artifacts.OfType(Of OutputDiagnosticArtifact)().
            Where(Function(item) item.Severity = OutputDiagnosticSeverity.Warning).Select(Function(item) item.Code), StringComparer.Ordinal)
        If warnings.Contains("SPEARMAN_RHO_UNAVAILABLE") = rho.HasValue OrElse
            warnings.Contains("SPEARMAN_T_UNAVAILABLE") <> (rho.HasValue AndAlso Not hasT) OrElse
            warnings.Contains("SPEARMAN_EXACT_UNAVAILABLE") <> (rho.HasValue AndAlso Not hasExact) OrElse
            warnings.Contains("SPEARMAN_FISHER_UNAVAILABLE") <> (rho.HasValue AndAlso Not hasLimits) Then
            Throw Invalid("Spearman inference diagnostics disagree with availability.")
        End If
        Dim tables = document.Artifacts.OfType(Of OutputTableArtifact)().ToArray()
        If tables.Length <> If(witness.Descriptive Is Nothing, 1, 2) OrElse tables(0).Id <> SpearmanTableId OrElse
            (tables.Length = 2 AndAlso (Not witness.IncludeDescriptive OrElse tables(1).Id <> "table-1")) OrElse
            warnings.Contains("SPEARMAN_DESCRIPTIVE_UNAVAILABLE") <>
                (witness.IncludeDescriptive AndAlso witness.Descriptive Is Nothing) Then
            Throw Invalid("Spearman descriptive selection or artifacts disagree.")
        End If
        If tables.Length = 2 Then ValidateSpearmanDescriptive(tables(1), witness.Descriptive, names, pairs, budget)
    End Sub

    Private Shared Function ReadSpearmanPairs(witness As SpearmanWitness, budget As Budget) As Double()()
        If witness.Pairs Is Nothing OrElse witness.Pairs.Length > MaximumPairs OrElse witness.Excluded Is Nothing OrElse
            witness.Excluded.Length > MaximumPairs OrElse witness.CandidateCount <> witness.Pairs.Length + witness.Excluded.Length OrElse
            witness.CandidateCount > MaximumPairs OrElse (witness.FirstSource Is Nothing) <> (witness.SecondSource Is Nothing) Then
            Throw Invalid("Invalid Spearman pair partition.")
        End If
        Dim attached = witness.FirstSource IsNot Nothing, overlapStart = 0, overlapEnd = 0
        If attached Then
            Dim first = witness.FirstSource, second = witness.SecondSource
            Dim endFirst = ValidatePairedSelection(first, budget), endSecond = ValidatePairedSelection(second, budget)
            If first.BookId <> second.BookId OrElse first.SheetId <> second.SheetId OrElse first.Revision <> second.Revision OrElse first.Dialect <> second.Dialect OrElse
                Not String.Equals(DecodeText(first.Book, budget), DecodeText(second.Book, budget), StringComparison.OrdinalIgnoreCase) OrElse
                Not String.Equals(DecodeText(first.Sheet, budget), DecodeText(second.Sheet, budget), StringComparison.OrdinalIgnoreCase) OrElse
                first.Column = second.Column OrElse first.Header <> second.Header OrElse CLng(first.RowCount) + second.RowCount > MaximumPairs * 2 Then
                Throw Invalid("Spearman source owners, roles or cell budget disagree.")
            End If
            overlapStart = Math.Max(first.StartRow + If(first.Header, 1, 0), second.StartRow + If(second.Header, 1, 0))
            overlapEnd = Math.Min(endFirst, endSecond)
            If overlapStart > overlapEnd OrElse witness.CandidateCount <> overlapEnd - overlapStart + 1 Then Throw Invalid("Spearman source overlap disagrees with the candidate count.")
        ElseIf witness.Excluded.Length <> 0 Then
            Throw Invalid("Detached Spearman pairs cannot claim worksheet exclusions.")
        End If
        Dim firstPositions As New HashSet(Of Tuple(Of Integer, Integer)), secondPositions As New HashSet(Of Tuple(Of Integer, Integer))
        Dim x(witness.Pairs.Length - 1) As Double, y(witness.Pairs.Length - 1) As Double
        Dim admitted As New HashSet(Of Integer), priorRow = 0
        For i = 0 To witness.Pairs.Length - 1
            Dim pair = witness.Pairs(i)
            If pair Is Nothing OrElse pair.Ordinal <> i + 1 Then Throw Invalid("Missing, duplicate or reordered Spearman pair.")
            x(i) = ValidatePairedValue(pair.First, firstPositions)
            y(i) = ValidatePairedValue(pair.Second, secondPositions)
            If attached Then
                Dim row = pair.First.WorksheetRow
                If row <= priorRow OrElse row < overlapStart OrElse row > overlapEnd OrElse pair.Second.WorksheetRow <> row OrElse
                    pair.OriginalOrdinal.GetValueOrDefault() <> row - overlapStart + 1 Then Throw Invalid("Spearman physical row or aligned ordinal disagrees.")
                ValidatePairedMembership(pair.First, witness.FirstSource)
                ValidatePairedMembership(pair.Second, witness.SecondSource)
                priorRow = row
                admitted.Add(pair.OriginalOrdinal.Value)
            ElseIf pair.OriginalOrdinal.HasValue OrElse pair.First.WorksheetRow <> 0 OrElse pair.First.WorksheetColumn <> 0 OrElse
                pair.Second.WorksheetRow <> 0 OrElse pair.Second.WorksheetColumn <> 0 Then
                Throw Invalid("A detached Spearman pair cannot claim a physical worksheet identity.")
            End If
        Next
        Dim prior = 0
        For Each exclusion In witness.Excluded
            If exclusion Is Nothing OrElse exclusion.Ordinal <= prior OrElse exclusion.Ordinal > witness.CandidateCount OrElse
                exclusion.Row <> overlapStart + exclusion.Ordinal - 1 OrElse admitted.Contains(exclusion.Ordinal) OrElse
                (exclusion.Reason <> "unexpected-observation" AndAlso exclusion.Reason <> "incomplete-pair") Then
                Throw Invalid("Invalid excluded Spearman pair.")
            End If
            prior = exclusion.Ordinal
        Next
        Return {x, y}
    End Function

    Private Shared Function ExpectedSpearmanRho(first As Double(), second As Double()) As Double?
        If first.Length < 2 Then Return Nothing
        Dim x = Global.BESHStatNG.Core.nonparametric.ComputeAvgRanks(first)
        Dim y = Global.BESHStatNG.Core.nonparametric.ComputeAvgRanks(second)
        Dim center = (first.Length + 1) / 2.0R, dot = 0.0R, x2 = 0.0R, y2 = 0.0R
        For i = 0 To x.Length - 1
            Dim dx = x(i) - center, dy = y(i) - center
            dot += dx * dy : x2 += dx * dx : y2 += dy * dy
        Next
        If x2 = 0.0R OrElse y2 = 0.0R Then Return Nothing
        Return dot / Math.Sqrt(x2 * y2)
    End Function

    Private Shared Function ReadSpearmanProbabilities(points As String()) As Double()
        If points Is Nothing Then Return Nothing
        If points.Length <> 3 Then Throw Invalid("Spearman probability tails have an invalid shape.")
        Dim values = points.Select(Function(bits) ReadDouble(bits)).ToArray()
        If values.Any(Function(value) Not NormalFinite(value) OrElse value < 0.0R OrElse value > 1.0R) Then Throw Invalid("Invalid Spearman probability.")
        Return values
    End Function

    Private Shared Sub ValidateSpearmanT(t As Double(), rho As Double)
        If Math.Abs(t(1) + t(2) - 1.0R) > 1.0E-12R OrElse Math.Abs(t(0) - 2 * Math.Min(t(1), t(2))) > 1.0E-12R OrElse
            (rho > 0 AndAlso t(1) < t(2)) OrElse (rho < 0 AndAlso t(1) > t(2)) OrElse
            (rho = 1 AndAlso (t(0) <> 0 OrElse t(1) <> 1 OrElse t(2) <> 0)) OrElse
            (rho = -1 AndAlso (t(0) <> 0 OrElse t(1) <> 0 OrElse t(2) <> 1)) OrElse
            (rho = 0 AndAlso (t(0) <> 1 OrElse t(1) <> 0.5R OrElse t(2) <> 0.5R)) Then
            Throw Invalid("Inconsistent Spearman t probabilities.")
        End If
    End Sub

    Private Shared Sub ValidateSpearmanExact(exact As Double(), n As Integer, rho As Double)
        Dim permutations = 1
        For i = 2 To n
            permutations *= i
        Next
        Dim mass = exact.Select(Function(value) value * permutations).ToArray()
        If mass.Any(Function(value) Math.Abs(value - Math.Round(value)) > 1.0E-8R OrElse Math.Round(value) < 1) OrElse
            Math.Round(mass(1)) + Math.Round(mass(2)) <= permutations OrElse
            (rho = 0.0R AndAlso exact(0) <> 1.0R) OrElse
            (rho > 0.0R AndAlso exact(0) < exact(2)) OrElse (rho < 0.0R AndAlso exact(0) < exact(1)) Then
            Throw Invalid("Inconsistent Spearman conditional permutation probabilities.")
        End If
    End Sub

    Private Shared Sub ValidateSpearmanPrimary(table As ResultTableOutputModel, witness As SpearmanWitness, n As Integer, rho As Double?,
                                                alpha As Double, t As Double(), exact As Double(), budget As Budget)
        Dim rows = If(exact Is Nothing, 8, 10)
        If table.RowCount <> rows OrElse table.ColumnCount <> 2 OrElse table.HeaderTopRows <> 1 OrElse table.TitleRows <> 0 OrElse
            table.HeaderLeftColumns <> 0 OrElse table.FooterRows <> 0 OrElse Not table.IsResultTable OrElse table.PvalueColumns.Count <> 0 OrElse
            Not Object.Equals(table.Values(0, 0), "Spearman rank correlation coefficient") OrElse
            (table.Values(0, 1) IsNot Nothing AndAlso Not Object.Equals(table.Values(0, 1), "")) OrElse Not Object.Equals(table.Values(1, 1), n) Then
            Throw Invalid("Spearman primary report layout disagrees.")
        End If
        Dim confidenceLabel = DecodeText(witness.ConfidenceLabel, budget)
        If Not confidenceLabel.StartsWith(FisherPrefix, StringComparison.Ordinal) OrElse Not confidenceLabel.EndsWith(FisherSuffix, StringComparison.Ordinal) Then
            Throw Invalid("Spearman confidence level is not labelled approximate Fisher.")
        End If
        Dim level = confidenceLabel.Substring(FisherPrefix.Length, confidenceLabel.Length - FisherPrefix.Length - FisherSuffix.Length)
        If Math.Abs(SpearmanDisplayNumber(level) - 100.0R * (1.0R - alpha)) > 1.0E-10R Then Throw Invalid("Spearman confidence level disagrees with alpha.")
        For row = 1 To rows - 1
            If Not Object.Equals(table.Values(row, 0), If(row = 3, confidenceLabel, SpearmanLabels(row - 1))) Then
                Throw Invalid("Spearman result labels disagree.")
            End If
        Next
        CheckSpearmanBinaryCell(table.Values(2, 1), witness.Rho)
        If witness.Limits Is Nothing Then
            If table.Values(3, 1) IsNot Nothing Then Throw Invalid("Unavailable Spearman confidence interval must be blank.")
        Else
            If witness.Limits.Length <> 2 OrElse Not TypeOf table.Values(3, 1) Is String Then Throw Invalid("Invalid Spearman confidence interval.")
            Dim lower = ReadDouble(witness.Limits(0)), upper = ReadDouble(witness.Limits(1))
            If Not NormalFinite(lower) OrElse Not NormalFinite(upper) OrElse
                lower < -1 OrElse upper > 1 OrElse lower > rho.Value OrElse upper < rho.Value OrElse lower >= upper Then
                Throw Invalid("Invalid Spearman confidence interval bounds.")
            End If
            Dim interval = CStr(table.Values(3, 1)).Split(New String() {" to "}, StringSplitOptions.None)
            If interval.Length <> 2 OrElse Not MatchesSpearmanLimit(interval(0), lower) OrElse Not MatchesSpearmanLimit(interval(1), upper) Then
                Throw Invalid("Displayed Spearman confidence limits disagree with the stored endpoints.")
            End If
        End If
        For row = 4 To 6
            CheckSpearmanBinaryCell(table.Values(row, 1), If(t Is Nothing, Nothing, witness.Student(row - 4)))
        Next
        For row = 7 To rows - 1
            CheckSpearmanBinaryCell(table.Values(row, 1), If(exact Is Nothing, Nothing, witness.Exact(row - 7)))
        Next
        Dim pRows = Enumerable.Range(4, rows - 4).Where(Function(row) table.Values(row, 1) IsNot Nothing).ToArray()
        If Not pRows.SequenceEqual(table.PvalueCells.Select(Function(cell) cell.BodyRow)) OrElse
            table.PvalueCells.Any(Function(cell) cell.BodyColumn <> 2) Then Throw Invalid("Spearman p-value roles disagree.")
    End Sub

    Private Shared Sub CheckSpearmanBinaryCell(cell As Object, bits As String)
        If bits Is Nothing Then
            If cell IsNot Nothing Then Throw Invalid("Unavailable Spearman inference must be blank.")
        ElseIf Not TypeOf cell Is Double OrElse DoubleBits(CDbl(cell)) <> bits Then
            Throw Invalid("Spearman inference cells disagree with the stored binary64 values.")
        End If
    End Sub

    Private Shared Function SpearmanDisplayNumber(value As String) As Double
        Dim normalized = value.Replace(","c, "."c).Replace(ChrW(&H66B), "."c).Replace(ChrW(&H2212), "-"c).
            Replace(ChrW(&H61C).ToString(), "").Replace(ChrW(&H200E).ToString(), "").Replace(ChrW(&H200F).ToString(), "")
        Dim parsed As Double
        If Not Double.TryParse(normalized, NumberStyles.Float, Invariant, parsed) OrElse Not NormalFinite(parsed) Then Throw Invalid("Invalid Spearman display number.")
        Return parsed
    End Function

    Private Shared Function MatchesSpearmanLimit(display As String, value As Double) As Boolean
        'The legacy label prints a Single using the host culture. Framework versions
        'differ in default precision; allow the known binary32 and display rounding.
        Return Math.Abs(SpearmanDisplayNumber(display) - value) <= Math.Max(1.0E-44R, Math.Abs(value) * 5.0E-7R)
    End Function

    Private Shared Sub ValidateSpearmanDescriptive(artifact As OutputTableArtifact, stored As WireTable, names As String(),
                                                    pairs As Double()(), budget As Budget)
        Dim current = CaptureTable(artifact, budget)
        If Serialize(current) <> Serialize(stored) Then Throw Invalid("Spearman descriptives disagree with the completed preparation.")
        Dim table = artifact.Model
        If table.RowCount <> 19 OrElse table.ColumnCount <> 3 OrElse table.TitleRows <> 1 OrElse table.HeaderTopRows <> 1 OrElse
            Not Object.Equals(table.Values(0, 0), "Descriptive Statistics") OrElse Not Object.Equals(table.Values(2, 0), "Valid Data") OrElse
            Not Object.Equals(table.Values(14, 0), "Minimum") OrElse Not Object.Equals(table.Values(15, 0), "Maximum") OrElse
            Not Object.Equals(table.Values(18, 0), "Two-sided p-value") Then Throw Invalid("Unexpected Spearman descriptive layout.")
        For column = 1 To 2
            Dim source = pairs(column - 1)
            If source.Length = 0 OrElse Not Object.Equals(table.Values(1, column), names(column - 1)) OrElse
                Not Object.Equals(table.Values(2, column), source.Length) OrElse
                Not Object.Equals(table.Values(14, column), source.Min()) OrElse Not Object.Equals(table.Values(15, column), source.Max()) Then
                Throw Invalid("Spearman descriptives disagree with the admitted measurements.")
            End If
            Dim mean = source.Average()
            If NormalFinite(mean) Then
                Dim scale = source.Max(Function(value) Math.Abs(value))
                Dim reported = table.Values(3, column)
                'Sorting in the legacy descriptive implementation can change the
                'summation order. Bound the binary64 accumulation error by n and scale.
                If Not TypeOf reported Is Double OrElse Not NormalFinite(CDbl(reported)) OrElse
                    Math.Abs(CDbl(reported) - mean) > Math.Max(1.0E-300R, source.Length * 1.0E-15R * scale) Then
                    Throw Invalid("Spearman descriptive mean disagrees with the admitted measurements.")
                End If
            End If
        Next
    End Sub

    Private Shared Function SpearmanMemberShape(owner As String, name As String) As String
        Select Case owner
            Case "spearman-witness"
                Select Case name
                    Case "version", "candidateCount" : Return "number"
                    Case "df" : Return "number?"
                    Case "method", "alpha", "firstName", "secondName", "reason", "confidenceLabel" : Return "string"
                    Case "rho" : Return "string?"
                    Case "firstSource", "secondSource" : Return "object:paired-selection?"
                    Case "pairs" : Return "array:spearman-pair"
                    Case "excluded" : Return "array:paired-exclusion"
                    Case "student", "exact", "limits" : Return "array:string?"
                    Case "includeDescriptive" : Return "boolean"
                    Case "descriptive" : Return "object:table?"
                End Select
            Case "spearman-pair"
                Select Case name
                    Case "ordinal" : Return "number"
                    Case "originalOrdinal" : Return "number?"
                    Case "first", "second" : Return "object:paired-value"
                End Select
        End Select
        Return Nothing
    End Function

    <DataContract(Name:="spearman-witness", Namespace:=ContractNamespace)>
    Friend NotInheritable Class SpearmanWitness
        <DataMember(Name:="version", Order:=0, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="method", Order:=1, IsRequired:=True)> Public Property Method As String
        <DataMember(Name:="alpha", Order:=2, IsRequired:=True)> Public Property Alpha As String
        <DataMember(Name:="firstName", Order:=3, IsRequired:=True)> Public Property FirstName As String
        <DataMember(Name:="secondName", Order:=4, IsRequired:=True)> Public Property SecondName As String
        <DataMember(Name:="firstSource", Order:=5, IsRequired:=True)> Public Property FirstSource As WirePairedSelection
        <DataMember(Name:="secondSource", Order:=6, IsRequired:=True)> Public Property SecondSource As WirePairedSelection
        <DataMember(Name:="pairs", Order:=7, IsRequired:=True)> Public Property Pairs As WireSpearmanPair()
        <DataMember(Name:="candidateCount", Order:=8, IsRequired:=True)> Public Property CandidateCount As Integer
        <DataMember(Name:="excluded", Order:=9, IsRequired:=True)> Public Property Excluded As WirePairedExclusion()
        <DataMember(Name:="reason", Order:=10, IsRequired:=True)> Public Property Reason As String
        <DataMember(Name:="rho", Order:=11, IsRequired:=True)> Public Property Rho As String
        <DataMember(Name:="df", Order:=12, IsRequired:=True)> Public Property Df As Integer?
        <DataMember(Name:="student", Order:=13, IsRequired:=True)> Public Property Student As String()
        <DataMember(Name:="exact", Order:=14, IsRequired:=True)> Public Property Exact As String()
        <DataMember(Name:="limits", Order:=15, IsRequired:=True)> Public Property Limits As String()
        <DataMember(Name:="confidenceLabel", Order:=16, IsRequired:=True)> Public Property ConfidenceLabel As String
        <DataMember(Name:="includeDescriptive", Order:=17, IsRequired:=True)> Public Property IncludeDescriptive As Boolean
        <DataMember(Name:="descriptive", Order:=18, IsRequired:=True)> Public Property Descriptive As WireTable
    End Class

    <DataContract(Name:="spearman-pair", Namespace:=ContractNamespace)>
    Friend NotInheritable Class WireSpearmanPair
        <DataMember(Name:="ordinal", Order:=0, IsRequired:=True)> Public Property Ordinal As Integer
        <DataMember(Name:="originalOrdinal", Order:=1, IsRequired:=True)> Public Property OriginalOrdinal As Integer?
        <DataMember(Name:="first", Order:=2, IsRequired:=True)> Public Property First As WirePairedValue
        <DataMember(Name:="second", Order:=3, IsRequired:=True)> Public Property Second As WirePairedValue
    End Class
End Class
