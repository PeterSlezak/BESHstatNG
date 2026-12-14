Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.Serialization
Imports BESHStatNG.Core

Partial Public NotInheritable Class PortableOutputCodec
    Friend Const PairedTableId As String = "table-paired-t-test"
    Friend Const PairedPlotId As String = "plot-paired-differences"
    Private Const PairedReferenceKey As String = "paired-differences"
    Private Const PairedPurpose As String = "Paired differences (0 = no difference)"
    Private Const MaximumPairs As Integer = 5000
    Private Shared ReadOnly PairedLabels As String() = {
        "Number of valid data pairs", "Mean of differences", "Standard deviation", "Standard error",
        "df", "t", "Two-sided p-value"
    }

    ''' <summary>A consistency witness from one completed preparation. It does not authenticate a workbook
    ''' or recalculate inference. Versions 1 and 2 retain their existing framing and optional-member rules.</summary>
    Friend Shared Function CapturePairedTTestWitness(result As PairedTTestAnalysisResult) As PairedTTestWitness
        Dim input = result.Input, differences = result.Differences
        Dim provenance = input.Provenance, budget As New Budget()
        If input.Count > MaximumPairs OrElse differences.Length <> input.Count Then Throw Invalid("Invalid paired result shape or limit.")
        Dim rows As New List(Of WirePairedRow)(input.Count)
        For i = 0 To input.Count - 1
            Dim pair = input.Pairs(i), difference = differences(i)
            rows.Add(New WirePairedRow With {
                .Ordinal = i + 1,
                .OriginalOrdinal = If(provenance Is Nothing, Nothing, CType(provenance.PairOrdinals(i), Integer?)),
                .First = CapturePairedValue(pair.First), .Second = CapturePairedValue(pair.Second),
                .Difference = If(NormalFinite(difference), DoubleBits(difference), Nothing)
            })
        Next
        Dim witness As New PairedTTestWitness With {
            .Version = 1, .FirstName = EncodeText(input.FirstName, budget), .SecondName = EncodeText(input.SecondName, budget),
            .PlotRequested = result.Options.IncludeDifferenceBoxPlot, .Pairs = rows.ToArray(),
            .CandidateCount = input.Count, .Excluded = Array.Empty(Of WirePairedExclusion)()
        }
        If provenance IsNot Nothing Then
            witness.FirstSource = CapturePairedSelection(provenance.First, budget)
            witness.SecondSource = CapturePairedSelection(provenance.Second, budget)
            witness.CandidateCount = provenance.CandidateRowCount
            witness.Excluded = provenance.ExcludedPairs.Select(Function(pair) New WirePairedExclusion With {
                .Ordinal = pair.Ordinal, .Row = pair.FirstSource.WorksheetRow, .Reason = pair.Reason
            }).ToArray()
        End If
        Dim cells = result.Tables(0).Model.Values
        witness.Report = Enumerable.Range(1, PairedLabels.Length).Select(Function(row) CaptureCell(cells(row, 1), budget)).ToArray()
        Return witness
    End Function

    Private Shared Function CapturePairedValue(observation As SpreadsheetNumericObservation) As WirePairedValue
        Return New WirePairedValue With {
            .Value = DoubleBits(observation.Value), .SelectedRow = observation.SelectedRow, .SelectedColumn = observation.SelectedColumn,
            .WorksheetRow = observation.WorksheetRow, .WorksheetColumn = observation.WorksheetColumn
        }
    End Function

    Private Shared Function CapturePairedSelection(source As SpreadsheetPairedSelection, budget As Budget) As WirePairedSelection
        Return New WirePairedSelection With {
            .BookId = EncodeText(source.WorkbookId, budget), .Book = EncodeText(source.WorkbookName, budget),
            .SheetId = EncodeText(source.WorksheetId, budget), .Sheet = EncodeText(source.WorksheetName, budget),
            .Address = EncodeText(source.Address, budget), .Revision = EncodeText(If(source.SelectionRevision, ""), budget),
            .SelectionId = EncodeText(If(source.SelectionId, ""), budget), .Dialect = CInt(source.AddressDialect),
            .StartRow = source.StartRow, .Column = source.Column, .RowCount = source.RowCount, .Header = source.HasHeader
        }
    End Function

    Friend Shared Sub ValidatePairedTTestOutput(document As OutputDocument)
        Dim witness = document.PairedWitness
        Dim primary = document.Artifacts.SingleOrDefault(Function(item) item.Id = PairedTableId)
        Dim plots = document.Artifacts.OfType(Of OutputPlotArtifact)().Where(
            Function(candidate) candidate.Id = PairedPlotId OrElse candidate.ReferenceKey = PairedReferenceKey OrElse
                (candidate.Data IsNot Nothing AndAlso candidate.Data.Kind = "paired-differences")).ToArray()
        If witness Is Nothing Then
            If primary IsNot Nothing OrElse plots.Length <> 0 Then Throw Invalid("A paired output requires its preparation witness.")
            Return
        End If
        If Not TypeOf primary Is OutputTableArtifact OrElse document.OutlierWitness IsNot Nothing OrElse witness.Version <> 1 OrElse
            witness.Pairs Is Nothing OrElse witness.Pairs.Length = 0 OrElse witness.Pairs.Length > MaximumPairs OrElse
            witness.Report Is Nothing OrElse witness.Report.Length <> PairedLabels.Length OrElse
            witness.Excluded Is Nothing OrElse witness.Excluded.Length > MaximumPairs OrElse
            witness.CandidateCount <> witness.Pairs.Length + witness.Excluded.Length OrElse witness.CandidateCount > MaximumPairs OrElse
            (witness.FirstSource Is Nothing) <> (witness.SecondSource Is Nothing) Then Throw Invalid("Invalid paired preparation witness.")
        Dim budget As New Budget()
        Dim firstName = DecodeText(witness.FirstName, budget), secondName = DecodeText(witness.SecondName, budget)
        Dim attached = witness.FirstSource IsNot Nothing
        Dim overlapStart = 0, overlapEnd = 0
        If attached Then
            Dim first = witness.FirstSource, second = witness.SecondSource
            Dim firstEnd = ValidatePairedSelection(first, budget), secondEnd = ValidatePairedSelection(second, budget)
            If first.BookId <> second.BookId OrElse first.SheetId <> second.SheetId OrElse first.Revision <> second.Revision OrElse first.Dialect <> second.Dialect OrElse
                Not String.Equals(DecodeText(first.Book, budget), DecodeText(second.Book, budget), StringComparison.OrdinalIgnoreCase) OrElse
                Not String.Equals(DecodeText(first.Sheet, budget), DecodeText(second.Sheet, budget), StringComparison.OrdinalIgnoreCase) OrElse
                first.Column = second.Column OrElse first.Header <> second.Header OrElse CLng(first.RowCount) + second.RowCount > MaximumPairs * 2 Then
                Throw Invalid("Paired worksheet owners, selected roles or cell budget disagree.")
            End If
            overlapStart = Math.Max(first.StartRow + If(first.Header, 1, 0), second.StartRow + If(second.Header, 1, 0))
            overlapEnd = Math.Min(firstEnd, secondEnd)
            If overlapStart > overlapEnd OrElse witness.CandidateCount <> overlapEnd - overlapStart + 1 Then Throw Invalid("Paired source overlap and candidate count disagree.")
        ElseIf witness.Excluded.Length <> 0 Then
            Throw Invalid("A detached pairing cannot claim excluded worksheet pairs.")
        End If
        Dim firstPositions As New HashSet(Of Tuple(Of Integer, Integer))
        Dim secondPositions As New HashSet(Of Tuple(Of Integer, Integer))
        Dim admitted As New HashSet(Of Integer)
        Dim priorRow = 0, allSingleWorksheetRows = True
        For index = 0 To witness.Pairs.Length - 1
            Dim pair = witness.Pairs(index)
            If pair Is Nothing OrElse pair.Ordinal <> index + 1 Then Throw Invalid("Missing, duplicate or reordered admitted pair.")
            Dim a = ValidatePairedValue(pair.First, firstPositions), b = ValidatePairedValue(pair.Second, secondPositions)
            Dim difference = a - b
            If If(NormalFinite(difference), DoubleBits(difference), Nothing) <> pair.Difference Then Throw Invalid("Stored difference does not match first minus second.")
            Dim row = pair.First.WorksheetRow
            allSingleWorksheetRows = allSingleWorksheetRows AndAlso row > 0 AndAlso row = pair.Second.WorksheetRow
            If attached Then
                If row <= priorRow OrElse row < overlapStart OrElse row > overlapEnd OrElse pair.Second.WorksheetRow <> row OrElse
                    pair.OriginalOrdinal.GetValueOrDefault() <> row - overlapStart + 1 Then Throw Invalid("Paired physical row or aligned ordinal disagrees.")
                ValidatePairedMembership(pair.First, witness.FirstSource)
                ValidatePairedMembership(pair.Second, witness.SecondSource)
                priorRow = row
                admitted.Add(pair.OriginalOrdinal.Value)
            ElseIf pair.OriginalOrdinal.HasValue Then
                Throw Invalid("A detached pair cannot claim an aligned worksheet ordinal.")
            End If
        Next
        Dim priorExcluded = 0
        For Each exclusion In witness.Excluded
            If exclusion Is Nothing OrElse exclusion.Ordinal <= priorExcluded OrElse exclusion.Ordinal > witness.CandidateCount OrElse
                exclusion.Row <> overlapStart + exclusion.Ordinal - 1 OrElse admitted.Contains(exclusion.Ordinal) OrElse
                (exclusion.Reason <> "unexpected-observation" AndAlso exclusion.Reason <> "incomplete-pair") Then
                Throw Invalid("Invalid excluded paired worksheet identity.")
            End If
            priorExcluded = exclusion.Ordinal
        Next
        ValidatePairedTTestTable(DirectCast(primary, OutputTableArtifact).Model, witness, budget)
        If plots.Length <> If(witness.PlotRequested, 1, 0) Then Throw Invalid("Paired plot selection disagrees with the preparation.")
        If Not witness.PlotRequested Then Return
        Dim artifact = plots(0)
        Dim label = If(firstName = secondName,
            "Difference: " & firstName & " [first] - " & secondName & " [second]",
            "Difference: " & firstName & " - " & secondName)
        If artifact.Id <> PairedPlotId OrElse artifact.ReferenceKey <> PairedReferenceKey OrElse artifact.Purpose <> PairedPurpose OrElse
            artifact.Caption <> label Then Throw Invalid("Paired plot identity, labels or zero-reference role disagree.")
        If artifact.Data Is Nothing Then
            If Not document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(
                Function(item) item.Code = "plot.transport-unavailable" AndAlso item.FieldPath = PairedPlotId) Then
                Throw Invalid("A requested paired plot is missing without a transport diagnostic.")
            End If
            Return
        End If
        If artifact.Data.Kind <> "paired-differences" Then Throw Invalid("Paired plot has the wrong geometry kind.")
        'The optional projection may discard a payload before transport if the existing
        'plot size budget is exceeded. The paired preparation witness remains authoritative.
        If Not artifact.Data.TransportAvailable Then Return
        Dim plot = artifact.Data.PairedDifferences, stored = plot.Differences, storedRows = plot.SourceRows
        If plot.Label <> label OrElse stored.Length <> witness.Pairs.Length OrElse
            (storedRows IsNot Nothing) <> allSingleWorksheetRows OrElse
            (storedRows IsNot Nothing AndAlso storedRows.Length <> stored.Length) Then Throw Invalid("Paired plot sources disagree with the preparation.")
        For i = 0 To stored.Length - 1
            If If(NormalFinite(stored(i)), DoubleBits(stored(i)), Nothing) <> witness.Pairs(i).Difference OrElse
                (storedRows IsNot Nothing AndAlso storedRows(i) <> witness.Pairs(i).First.WorksheetRow) Then
                Throw Invalid("Paired plot differences or rows disagree with the preparation.")
            End If
        Next
    End Sub

    Private Shared Function ValidatePairedSelection(source As WirePairedSelection, budget As Budget) As Integer
        Dim sheet = DecodeText(source.Sheet, budget), book = DecodeText(source.Book, budget)
        If String.IsNullOrWhiteSpace(DecodeText(source.BookId, budget)) OrElse String.IsNullOrWhiteSpace(DecodeText(source.SheetId, budget)) OrElse
            source.StartRow < 1 OrElse source.Column < 1 OrElse source.Column > SpreadsheetRangeAddress.ExcelMaxColumns OrElse source.RowCount < 1 OrElse
            CLng(source.StartRow) + source.RowCount - 1 > SpreadsheetRangeAddress.ExcelMaxRows Then Throw Invalid("Invalid paired source identity or bounds.")
        Dim rawAddress = DecodeText(source.Address, budget)
        DecodeText(source.Revision, budget)
        DecodeText(source.SelectionId, budget)
        If String.IsNullOrWhiteSpace(rawAddress) OrElse (source.Dialect <> CInt(SpreadsheetAddressDialect.ExcelA1) AndAlso
            source.Dialect <> CInt(SpreadsheetAddressDialect.HostNative)) Then Throw Invalid("Invalid paired address or dialect.")
        If source.Dialect = CInt(SpreadsheetAddressDialect.ExcelA1) Then
            Dim address = SpreadsheetRangeAddress.Parse(rawAddress, sheet)
            If address.WorkbookName <> "" AndAlso Not String.Equals(address.WorkbookName, book, StringComparison.OrdinalIgnoreCase) OrElse
                address.StartRow <> source.StartRow OrElse address.RowCount <> source.RowCount OrElse address.ColumnCount <> 1 OrElse
                address.StartColumn <> source.Column Then Throw Invalid("Paired address and source bounds disagree.")
        End If
        Return source.StartRow + source.RowCount - 1
    End Function

    Private Shared Function ValidatePairedValue(value As WirePairedValue, positions As HashSet(Of Tuple(Of Integer, Integer))) As Double
        If value Is Nothing OrElse value.SelectedRow < 1 OrElse value.SelectedRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse
            value.SelectedColumn < 1 OrElse value.SelectedColumn > SpreadsheetRangeAddress.ExcelMaxColumns OrElse
            value.WorksheetRow < 0 OrElse value.WorksheetRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse
            value.WorksheetColumn < 0 OrElse value.WorksheetColumn > SpreadsheetRangeAddress.ExcelMaxColumns OrElse
            Not positions.Add(Tuple.Create(value.SelectedRow, value.SelectedColumn)) Then Throw Invalid("Invalid or duplicate paired cell identity.")
        Dim number = ReadDouble(value.Value)
        If Not NormalFinite(number) Then Throw Invalid("An admitted paired measurement must be finite.")
        Return number
    End Function

    Private Shared Sub ValidatePairedMembership(value As WirePairedValue, source As WirePairedSelection)
        If value.WorksheetColumn <> source.Column OrElse value.SelectedColumn <> 1 OrElse
            value.SelectedRow <> value.WorksheetRow - source.StartRow + 1 OrElse value.SelectedRow > source.RowCount Then
            Throw Invalid("Paired role does not identify the selected physical cell.")
        End If
    End Sub

    Private Shared Sub ValidatePairedTTestTable(model As ResultTableOutputModel, witness As PairedTTestWitness, budget As Budget)
        If model.RowCount <> 8 OrElse model.ColumnCount <> 2 OrElse model.HeaderTopRows <> 1 OrElse
            model.TitleRows <> 0 OrElse model.HeaderLeftColumns <> 0 OrElse model.FooterRows <> 0 OrElse Not model.IsResultTable OrElse
            model.PvalueColumns.Count <> 0 OrElse model.PvalueCells.Count <> 1 OrElse model.PvalueCells(0).BodyRow <> 7 OrElse
            model.PvalueCells(0).BodyColumn <> 2 OrElse Not Object.Equals(model.Values(0, 0), "Paired T-test") OrElse
            (model.Values(0, 1) IsNot Nothing AndAlso Not Object.Equals(model.Values(0, 1), "")) Then Throw Invalid("Paired primary table layout or p-value role disagrees.")
        For i = 0 To PairedLabels.Length - 1
            Dim stored = witness.Report(i)
            If stored Is Nothing OrElse Not Object.Equals(model.Values(i + 1, 0), PairedLabels(i)) Then Throw Invalid("Paired primary report identity disagrees.")
            Dim entry = CaptureCell(model.Values(i + 1, 1), budget)
            If entry.Kind <> stored.Kind OrElse entry.Data <> stored.Data Then Throw Invalid("Paired primary test cells disagree with the stored inference.")
            Dim value = RestoreCell(stored, budget)
            If i = 0 Then
                If Not Object.Equals(value, witness.Pairs.Length) Then Throw Invalid("Paired report count disagrees with admitted pairs.")
            ElseIf value IsNot Nothing Then
                If Not TypeOf value Is Double Then Throw Invalid("A paired inference cell must be a binary64 number or unavailable.")
                Dim number = CDbl(value)
                If Not NormalFinite(number) OrElse ((i = 2 OrElse i = 3) AndAlso number < 0) OrElse
                    (i = 4 AndAlso number <> witness.Pairs.Length - 1) OrElse (i = 6 AndAlso (number < 0 OrElse number > 1)) Then
                    Throw Invalid("A stored paired inference cell is outside its domain.")
                End If
            End If
        Next
    End Sub

    Private Shared Function PairedTTestMemberShape(owner As String, member As String) As String
        Select Case owner
            Case "paired-t-witness"
                Select Case member
                    Case "version" : Return "number"
                    Case "firstName", "secondName" : Return "string"
                    Case "firstSource", "secondSource" : Return "object:paired-selection?"
                    Case "plotRequested" : Return "boolean"
                    Case "pairs" : Return "array:paired-row"
                    Case "report" : Return "array:cell"
                    Case "candidateCount" : Return "number"
                    Case "excluded" : Return "array:paired-exclusion"
                End Select
            Case "paired-selection"
                Select Case member
                    Case "workbookId", "workbookName", "worksheetId", "worksheetName", "address", "revision", "selectionId" : Return "string"
                    Case "startRow", "column", "rowCount", "dialect" : Return "number"
                    Case "header" : Return "boolean"
                End Select
            Case "paired-row"
                Select Case member
                    Case "ordinal" : Return "number"
                    Case "originalOrdinal" : Return "number?"
                    Case "first", "second" : Return "object:paired-value"
                    Case "difference" : Return "string?"
                End Select
            Case "paired-exclusion"
                If member = "ordinal" OrElse member = "row" Then Return "number"
                If member = "reason" Then Return "string"
            Case "paired-value"
                Select Case member
                    Case "value" : Return "string"
                    Case "selectedRow", "selectedColumn", "worksheetRow", "worksheetColumn" : Return "number"
                End Select
        End Select
        Return Nothing
    End Function

    <DataContract(Name:="paired-t-witness", Namespace:=ContractNamespace)>
    Friend NotInheritable Class PairedTTestWitness
        <DataMember(Name:="version", Order:=0, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="firstName", Order:=1, IsRequired:=True)> Public Property FirstName As String
        <DataMember(Name:="secondName", Order:=2, IsRequired:=True)> Public Property SecondName As String
        <DataMember(Name:="firstSource", Order:=3, IsRequired:=True)> Public Property FirstSource As WirePairedSelection
        <DataMember(Name:="secondSource", Order:=4, IsRequired:=True)> Public Property SecondSource As WirePairedSelection
        <DataMember(Name:="plotRequested", Order:=5, IsRequired:=True)> Public Property PlotRequested As Boolean
        <DataMember(Name:="pairs", Order:=6, IsRequired:=True)> Public Property Pairs As WirePairedRow()
        <DataMember(Name:="report", Order:=7, IsRequired:=True)> Public Property Report As WireCell()
        <DataMember(Name:="candidateCount", Order:=8, IsRequired:=True)> Public Property CandidateCount As Integer
        <DataMember(Name:="excluded", Order:=9, IsRequired:=True)> Public Property Excluded As WirePairedExclusion()
    End Class

    <DataContract(Name:="paired-selection", Namespace:=ContractNamespace)>
    Friend NotInheritable Class WirePairedSelection
        <DataMember(Name:="workbookId", Order:=0, IsRequired:=True)> Public Property BookId As String
        <DataMember(Name:="workbookName", Order:=1, IsRequired:=True)> Public Property Book As String
        <DataMember(Name:="worksheetId", Order:=2, IsRequired:=True)> Public Property SheetId As String
        <DataMember(Name:="worksheetName", Order:=3, IsRequired:=True)> Public Property Sheet As String
        <DataMember(Name:="address", Order:=4, IsRequired:=True)> Public Property Address As String
        <DataMember(Name:="revision", Order:=5, IsRequired:=True)> Public Property Revision As String
        <DataMember(Name:="startRow", Order:=6, IsRequired:=True)> Public Property StartRow As Integer
        <DataMember(Name:="column", Order:=7, IsRequired:=True)> Public Property Column As Integer
        <DataMember(Name:="rowCount", Order:=8, IsRequired:=True)> Public Property RowCount As Integer
        <DataMember(Name:="header", Order:=9, IsRequired:=True)> Public Property Header As Boolean
        <DataMember(Name:="selectionId", Order:=10, IsRequired:=True)> Public Property SelectionId As String
        <DataMember(Name:="dialect", Order:=11, IsRequired:=True)> Public Property Dialect As Integer
    End Class

    <DataContract(Name:="paired-exclusion", Namespace:=ContractNamespace)>
    Friend NotInheritable Class WirePairedExclusion
        <DataMember(Name:="ordinal", Order:=0, IsRequired:=True)> Public Property Ordinal As Integer
        <DataMember(Name:="row", Order:=1, IsRequired:=True)> Public Property Row As Integer
        <DataMember(Name:="reason", Order:=2, IsRequired:=True)> Public Property Reason As String
    End Class

    <DataContract(Name:="paired-row", Namespace:=ContractNamespace)>
    Friend NotInheritable Class WirePairedRow
        <DataMember(Name:="ordinal", Order:=0, IsRequired:=True)> Public Property Ordinal As Integer
        <DataMember(Name:="originalOrdinal", Order:=1, IsRequired:=True)> Public Property OriginalOrdinal As Integer?
        <DataMember(Name:="first", Order:=2, IsRequired:=True)> Public Property First As WirePairedValue
        <DataMember(Name:="second", Order:=3, IsRequired:=True)> Public Property Second As WirePairedValue
        <DataMember(Name:="difference", Order:=4, IsRequired:=True)> Public Property Difference As String
    End Class

    <DataContract(Name:="paired-value", Namespace:=ContractNamespace)>
    Friend NotInheritable Class WirePairedValue
        <DataMember(Name:="value", Order:=0, IsRequired:=True)> Public Property Value As String
        <DataMember(Name:="selectedRow", Order:=1, IsRequired:=True)> Public Property SelectedRow As Integer
        <DataMember(Name:="selectedColumn", Order:=2, IsRequired:=True)> Public Property SelectedColumn As Integer
        <DataMember(Name:="worksheetRow", Order:=3, IsRequired:=True)> Public Property WorksheetRow As Integer
        <DataMember(Name:="worksheetColumn", Order:=4, IsRequired:=True)> Public Property WorksheetColumn As Integer
    End Class
End Class
