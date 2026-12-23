Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports System.Threading.Tasks
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class CompetingRiskApplicationTests
    Private Shared Function Numeric(code As Double, label As String) As CompetingRiskStatusDefinition
        Return New CompetingRiskStatusDefinition(SpreadsheetCellValue.NumberCell(code), label)
    End Function

    Private Shared Function Codes() As CompetingRiskStatusMap
        Return New CompetingRiskStatusMap(Numeric(0, "Censored"), {Numeric(1, "First"), Numeric(2, "Second")})
    End Function

    Private Shared Function Capture(rows As IEnumerable(Of SpreadsheetCellValue()), width As Integer,
                                    Optional startRow As Integer = 19, Optional startColumn As Integer = 5) As SpreadsheetRangeData
        Dim input As New SpreadsheetRangeData With {.StartRow = startRow, .StartColumn = startColumn, .ColumnCount = width,
            .WorkbookName = "Synthetic", .WorksheetName = "Data"}
        input.Rows.AddRange(rows.Select(Function(row) row.ToList()))
        input.RowCount = input.Rows.Count
        Return input
    End Function

    Private Shared Function HandControl(Optional startRow As Integer = 19, Optional reverse As Boolean = False) As SpreadsheetRangeData
        Dim times = {0, 1, 1, 1, 2, 3, 3, 3, 4, 4}
        Dim status = {0, 1, 2, 0, 0, 1, 1, 2, 2, 0}
        Dim rows = Enumerable.Range(0, times.Length).Select(Function(i) {
            SpreadsheetCellValue.TextCell("S" & (i + 1).ToString("00", CultureInfo.InvariantCulture)),
            SpreadsheetCellValue.NumberCell(times(i)), SpreadsheetCellValue.NumberCell(status(i))})
        Return Capture(If(reverse, rows.Reverse(), rows).Prepend(
                       {SpreadsheetCellValue.TextCell("ID"), SpreadsheetCellValue.TextCell("Time"), SpreadsheetCellValue.TextCell("Status")}), 3, startRow)
    End Function

    Private Shared Function Parsed(input As SpreadsheetRangeData, options As CompetingRiskAnalysisOptions,
                                   Optional limits As InputSizeLimits = Nothing) As PreparedCompetingRiskInput
        Dim preparation = CompetingRiskPreparation.Prepare(input, options, limits:=limits)
        Assert.IsTrue(preparation.Success, String.Join("; ", preparation.Validation.Issues.Select(Function(issue) issue.Message)))
        Return preparation.Data
    End Function

    Private Shared Function Table(output As OutputDocument, id As String) As OutputTableArtifact
        Return output.Artifacts.OfType(Of OutputTableArtifact).Single(Function(item) item.Id = id)
    End Function

    <DataTestMethod>
    <DataRow(99997, "competing-risk-incidence", 7688, 13)>
    <DataRow(99998, "competing-risk-gray-tests", 1, 1)>
    <DataRow(99999, "competing-risk-gray-tests", 1, 2)>
    <DataRow(100000, "competing-risk-gray-tests", 1, 3)>
    <DataRow(100016, "competing-risk-gray-groups", 1, 1)>
    <DataRow(100051, Nothing, 0, 0)>
    <DataRow(100052, Nothing, 0, 0)>
    Public Sub GrayOutputPrefixRetainsExactlyTheRequestedWorksheetPositions(limit As Integer, omitted As String,
                                                                           omittedRow As Integer, omittedColumn As Integer)
        Dim rows = Enumerable.Range(1, 7687).Select(Function(i) {SpreadsheetCellValue.NumberCell(i),
            SpreadsheetCellValue.NumberCell(i Mod 3), SpreadsheetCellValue.TextCell(If(i Mod 2 = 0, "A", "B"))}).
            Prepend({SpreadsheetCellValue.TextCell("Time"), SpreadsheetCellValue.TextCell("Status"), SpreadsheetCellValue.TextCell("Group")})
        Dim input = Parsed(Capture(rows, 3, 1, 1), New CompetingRiskAnalysisOptions(Codes(), 0, 1, groupColumn:=2), InputSizeLimits.NativeWorksheet)
        Dim result = CompetingRiskApplicationService.Run(input, Nothing, True, False)
        Dim counts = result.Output.Artifacts.OfType(Of OutputTableArtifact)().Select(Function(t) t.RowCount * t.ColumnCount).ToArray()
        CollectionAssert.AreEqual({16, 20, 18, 99944, 18, 35}, counts)
        Dim target As New SpreadsheetOutputTarget With {.StartRow = 7, .StartColumn = 4}
        Dim full = OutputLayoutPlanner.Create(result.Output, target)
        Dim prefix = WorksheetOutputPrefix.Create(result.Output, target, limit)
        Assert.AreEqual(100051L, prefix.Requested)
        Assert.AreEqual(CLng(Math.Min(limit, 100051)), prefix.Retained)
        Assert.AreEqual(omitted, prefix.FirstOmittedTable)
        Assert.AreEqual(omittedRow, prefix.FirstOmittedRow)
        Assert.AreEqual(omittedColumn, prefix.FirstOmittedColumn)
        Dim expected = Flatten(full).Take(CInt(prefix.Retained)).ToArray()
        CollectionAssert.AreEqual(expected, Flatten(prefix.Layout).ToArray())
    End Sub

    <DataTestMethod>
    <DataRow(1, 0, 1)>
    <DataRow(23, 5, 3)>
    <DataRow(24, 6, 0)>
    <DataRow(28, 7, 0)>
    Public Sub InputRectangleReportsTheIncompleteRowOutsideTheCohort(limit As Integer, complete As Integer, partialColumns As Integer)
        Dim prefix As New WorksheetCellPrefix(7, 4, limit)
        Assert.AreEqual(28L, prefix.Requested)
        Assert.AreEqual(CLng(limit), prefix.Retained)
        Assert.AreEqual(complete, prefix.CompleteRows)
        Assert.AreEqual(partialColumns, prefix.PartialColumns)
    End Sub

    Private Shared Iterator Function Flatten(layout As OutputLayoutPlan) As IEnumerable(Of Tuple(Of Integer, Integer, Object))
        For Each block In layout.Placements.Where(Function(item) item.IsPlaced)
            Dim values = DirectCast(block.Artifact, OutputTableArtifact).Model.Values
            For row = 0 To block.RowCount - 1
                For column = 0 To block.ColumnCount - 1
                    Yield Tuple.Create(block.Bounds.StartRow + row, block.Bounds.StartColumn + column, values(row, column))
                Next
            Next
        Next
    End Function

    <TestMethod>
    Public Sub DisplaySubsetAndReorderingRetainTheCompleteProcessThroughWireProjection()
        Dim input = Parsed(HandControl(), New CompetingRiskAnalysisOptions(Codes(), 1, 2, idColumn:=0, timeUnit:="days"))
        Dim first = CompetingRiskApplicationService.Run(input)
        Dim subset = CompetingRiskApplicationService.Run(input, {SpreadsheetCellValue.NumberCell(1)})
        Dim reversed = CompetingRiskApplicationService.Run(input, {SpreadsheetCellValue.NumberCell(2), SpreadsheetCellValue.NumberCell(1)})
        Dim data = Table(first.Output, "competing-risk-incidence").Model
        Assert.AreEqual(0, data.PvalueCells.Count)
        Assert.AreEqual(0, data.PvalueColumns.Count)
        Assert.AreEqual(6, data.RowCount)
        Assert.AreEqual(13, data.ColumnCount)
        Assert.AreEqual(1, data.HeaderTopRows)
        Dim subsetData = Table(subset.Output, "competing-risk-incidence").Model.Values
        Dim reversedData = Table(reversed.Output, "competing-risk-incidence").Model.Values
        Assert.AreEqual(10, subsetData.GetLength(1))
        For row = 1 To data.RowCount - 1
            For col = 0 To 9
                Assert.AreEqual(data.Values(row, col), subsetData(row, col))
                Assert.AreEqual(data.Values(row, col), reversedData(row, If(col < 7, col, col + 3)))
            Next
        Next
        Assert.AreEqual(19.0 / 45, CDbl(subsetData(5, 9)), 1.0E-12)
        Assert.AreEqual(2, subset.Groups(0).Curve.Steps.Last().Causes.Count)
        Dim legend = Table(subset.Output, "competing-risk-statuses").Model.Values
        Assert.AreEqual(4, CInt(legend(1, 4)))
        Assert.AreEqual(3, CInt(legend(2, 4)))
        Assert.AreEqual(3, CInt(legend(3, 4)))
        Assert.IsNull(legend(3, 3))
        Dim json = PortableOutputCodec.WriteDocument(subset.Output)
        Assert.AreEqual(json, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(json)))
        Assert.IsFalse(subset.UncertaintyAvailable)
        Assert.AreEqual(AnalysisDocumentStatus.Succeeded, subset.Status)
        For Each invalid In {New Double() {0}, New Double() {3}, New Double() {1, 1}, Array.Empty(Of Double)()}
            Dim fault = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
                Function() CompetingRiskApplicationService.Run(input, invalid.Select(AddressOf SpreadsheetCellValue.NumberCell)))
            Assert.AreEqual("competing-risk.display", fault.Report.Issues.Single().Code)
        Next
    End Sub

    <TestMethod>
    Public Sub ProvenanceFollowsReversedWorksheetRowsAndHeaders()
        Dim options As New CompetingRiskAnalysisOptions(Codes(), 1, 2, idColumn:=0)
        Dim original = CompetingRiskApplicationService.Run(Parsed(HandControl(), options))
        Dim reversed = CompetingRiskApplicationService.Run(Parsed(HandControl(101, reverse:=True), options))
        Assert.AreEqual(PortableOutputCodec.WriteDocument(original.Output), PortableOutputCodec.WriteDocument(reversed.Output))
        Dim point = reversed.Groups(0).Curve.Steps.Single(Function(item) item.Time = 1)
        Dim subjects As New List(Of String)
        For i = point.FirstObservation To point.FirstObservation + point.ObservationCount - 1
            Dim source = reversed.Input.Rows(reversed.Groups(0).Curve.Observations(i).SourceIndex)
            subjects.Add(source.Id.TextValue)
            Assert.AreEqual(111 - (Integer.Parse(source.Id.TextValue.Substring(1), CultureInfo.InvariantCulture) - 1), source.TimeSource.WorksheetRow)
            Assert.AreEqual(6, source.TimeSource.WorksheetColumn)
            Assert.AreEqual(7, source.StatusSource.WorksheetColumn)
            Assert.AreEqual(5, source.IdSource.WorksheetColumn)
        Next
        CollectionAssert.AreEqual(New String() {"S04", "S03", "S02"}, subjects)
        Dim reverseSelection = HandControl(201, reverse:=True)
        Dim physicalRows = New Integer() {201}.Concat(Enumerable.Range(202, 10).Reverse()).ToArray()
        Dim frame = SpreadsheetSelectionTransport.Capture(reverseSelection, physicalRows).Data
        Dim prepared = CompetingRiskPreparation.Prepare(frame, options)
        Assert.IsTrue(prepared.Success)
        Assert.AreEqual(211, prepared.Data.Rows.First().IdSource.WorksheetRow)
        Assert.AreEqual(202, prepared.Data.Rows.Last().IdSource.WorksheetRow)
        Assert.AreEqual("S01", prepared.Data.Rows.Last().Id.TextValue)
        Assert.AreEqual(PortableOutputCodec.WriteDocument(original.Output),
                        PortableOutputCodec.WriteDocument(CompetingRiskApplicationService.Run(prepared.Data).Output))
    End Sub

    <TestMethod>
    Public Sub NumericZeroAsEventAndTextCodesAllowDistinctCompleteGroupProcesses()
        Dim numericMap As New CompetingRiskStatusMap(Numeric(8, "Censor"), {Numeric(-0.0, "Primary"), Numeric(-20, "Competing")})
        Dim numericInput = Capture({New SpreadsheetCellValue() {SpreadsheetCellValue.NumberCell(0), SpreadsheetCellValue.NumberCell(0)}}, 2)
        Dim numericResult = CompetingRiskApplicationService.Run(Parsed(numericInput,
            New CompetingRiskAnalysisOptions(numericMap, 0, 1, header:=SpreadsheetHeaderMode.None)))
        Assert.AreEqual(1.0, numericResult.Groups(0).Curve.Steps(0).Causes(0).Probability)
        Dim textMap As New CompetingRiskStatusMap(New CompetingRiskStatusDefinition(SpreadsheetCellValue.TextCell("lost"), "Censor"),
            {New CompetingRiskStatusDefinition(SpreadsheetCellValue.TextCell("A"), "Upper"),
             New CompetingRiskStatusDefinition(SpreadsheetCellValue.TextCell("a"), "Lower"),
             New CompetingRiskStatusDefinition(SpreadsheetCellValue.TextCell(" A"), "Leading space")})
        Dim rows = Capture({New SpreadsheetCellValue() {SpreadsheetCellValue.NumberCell(0), SpreadsheetCellValue.TextCell("A"), SpreadsheetCellValue.TextCell("G")},
                            New SpreadsheetCellValue() {SpreadsheetCellValue.NumberCell(0), SpreadsheetCellValue.TextCell("a"), SpreadsheetCellValue.TextCell("H")},
                            New SpreadsheetCellValue() {SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.TextCell("lost"), SpreadsheetCellValue.TextCell("G")}}, 3)
        Dim parsedInput = Parsed(rows, New CompetingRiskAnalysisOptions(textMap, 0, 1, groupColumn:=2, header:=SpreadsheetHeaderMode.None))
        Dim result = CompetingRiskApplicationService.Run(parsedInput)
        Assert.AreEqual("G", result.Groups(0).Identity.TextValue)
        Assert.AreEqual(0.5, result.Groups(0).Curve.Steps.Last().Causes(0).Probability)
        Assert.AreEqual(0.0, result.Groups(0).Curve.Steps.Last().Causes(1).Probability)
        Assert.AreEqual(1.0, result.Groups(1).Curve.Steps.Last().Causes(1).Probability)
        Assert.AreEqual(0.0, result.Groups(1).Curve.Steps.Last().Causes(2).Probability)
        Dim pooled = CompetingRiskApplicationService.Run(Parsed(rows, New CompetingRiskAnalysisOptions(textMap, 0, 1, header:=SpreadsheetHeaderMode.None)))
        Assert.IsNull(pooled.Groups(0).Identity)
        Assert.AreEqual(1.0 / 3, pooled.Groups(0).Curve.Steps.Last().Causes(0).Probability, 1.0E-12)
    End Sub

    <TestMethod>
    Public Sub MissingAndMalformedCellsTakeDifferentAdmissionPaths()
        Dim input = HandControl()
        input.Rows(2)(2) = SpreadsheetCellValue.TextCell(" ")
        Dim options As New CompetingRiskAnalysisOptions(Codes(), 1, 2, idColumn:=0)
        Dim prepared = Parsed(input, options)
        Assert.AreEqual(9, prepared.Rows.Count)
        Dim exclusion = prepared.ExcludedRows.Single()
        Assert.AreEqual(21, exclusion.Source.WorksheetRow)
        Assert.AreEqual("status", exclusion.MissingFields.Single().FieldPath)
        Assert.AreEqual(7, exclusion.MissingFields.Single().WorksheetColumn)
        Dim result = CompetingRiskApplicationService.Run(prepared)
        Assert.AreEqual(21, CInt(Table(result.Output, "competing-risk-exclusions").Model.Values(1, 0)))

        For Each invalid In {SpreadsheetCellValue.NumberCell(3), SpreadsheetCellValue.NumberCell(1.25), SpreadsheetCellValue.NumberCell(Double.NaN),
                              SpreadsheetCellValue.NumberCell(Double.PositiveInfinity), SpreadsheetCellValue.NumberCell(9007199254740992.0),
                              SpreadsheetCellValue.BooleanCell(True), SpreadsheetCellValue.TextCell("1"), SpreadsheetCellValue.ErrorCell("#N/A", "native-code")}
            input.Rows(2)(1) = SpreadsheetCellValue.BlankCell()
            input.Rows(2)(2) = invalid
            Dim rejected = CompetingRiskPreparation.Prepare(input, options)
            Assert.IsFalse(rejected.Success)
            Assert.IsNull(rejected.Data)
            Assert.AreEqual("competing-risk.invalid-status", rejected.Validation.Issues.Single().Code)
            If invalid.Kind = SpreadsheetCellKind.CellError Then StringAssert.Contains(rejected.Validation.Issues.Single().Message, "native-code")
        Next
        For Each invalidTime In {Double.NaN, Double.PositiveInfinity, -1.0}
            input.Rows(2)(1) = SpreadsheetCellValue.NumberCell(invalidTime)
            input.Rows(2)(2) = SpreadsheetCellValue.BlankCell()
            Assert.AreEqual("competing-risk.invalid-time", CompetingRiskPreparation.Prepare(input, options).Validation.Issues.Single().Code)
        Next
        input.Rows(2)(1) = SpreadsheetCellValue.NumberCell(1)
        Dim reject As New CompetingRiskAnalysisOptions(Codes(), 1, 2, idColumn:=0, missing:=SpreadsheetIncompleteObservationPolicy.Reject)
        Assert.AreEqual("competing-risk.missing", CompetingRiskPreparation.Prepare(input, reject).Validation.Issues.Single().Code)
        For Each row In input.Rows.Skip(1)
            row(2) = SpreadsheetCellValue.BlankCell()
        Next
        Dim empty = CompetingRiskPreparation.Prepare(input, options)
        Assert.IsNull(empty.Data)
        Assert.IsTrue(empty.Validation.Issues.Any(Function(issue) issue.Code = "competing-risk.empty"))
        Assert.AreEqual(10, empty.Validation.Issues.Where(Function(issue) issue.Code = "competing-risk.missing").Count())
    End Sub

    <TestMethod>
    Public Sub InvalidMapsRolesAndDuplicatedSubjectIdsAreRejected()
        Assert.ThrowsException(Of ArgumentException)(Function() New CompetingRiskStatusMap(Numeric(0, "C"), {Numeric(-0.0, "A")}))
        Assert.ThrowsException(Of ArgumentException)(Function() New CompetingRiskStatusMap(Numeric(0, "C"), {Numeric(1, "A"), Numeric(1, "B")}))
        Assert.ThrowsException(Of ArgumentException)(Function() New CompetingRiskStatusMap(Numeric(0, "C"), {Numeric(1, " c ")}))
        Assert.ThrowsException(Of ArgumentException)(Function() New CompetingRiskStatusMap(Numeric(0, "C"), Array.Empty(Of CompetingRiskStatusDefinition)()))
        Assert.ThrowsException(Of ArgumentException)(Function() New CompetingRiskStatusMap(Numeric(0, "C"),
            {New CompetingRiskStatusDefinition(SpreadsheetCellValue.TextCell("1"), "A")}))
        Dim input = HandControl()
        input.Rows(3)(0) = input.Rows(1)(0)
        Dim options As New CompetingRiskAnalysisOptions(Codes(), 1, 2, idColumn:=0)
        Assert.AreEqual("competing-risk.invalid-id", CompetingRiskPreparation.Prepare(input, options).Validation.Issues.Single().Code)
        Assert.AreEqual("competing-risk.roles", CompetingRiskPreparation.Prepare(input,
            New CompetingRiskAnalysisOptions(Codes(), 1, 1)).Validation.Issues.Single().Code)
        For Each design As CompetingRiskObservationDesign In [Enum].GetValues(GetType(CompetingRiskObservationDesign))
            If design = CompetingRiskObservationDesign.FirstEventRightCensored Then Continue For
            Assert.AreEqual("competing-risk.design", CompetingRiskPreparation.Prepare(input,
                New CompetingRiskAnalysisOptions(Codes(), 1, 2, design:=design)).Validation.Issues.Single().Code)
        Next
    End Sub

    <TestMethod>
    Public Sub SeparateRangesRequireExactPhysicalAlignmentAndKeepColumnOrigins()
        Dim source = HandControl()
        Dim time = Capture(source.Rows.Select(Function(r) {r(1)}), 1, 19, 8)
        Dim status = Capture(source.Rows.Select(Function(r) {r(2)}), 1, 19, 10)
        Dim areas As New SpreadsheetRangeSetData With {.Ranges = New List(Of SpreadsheetRangeData) From {time, status}}
        Dim options As New CompetingRiskAnalysisOptions(Codes(), 0, 1)
        Dim prepared = CompetingRiskPreparation.Prepare(areas, options, limits:=New InputSizeLimits(maxRangeCells:=11, maxTotalCells:=22))
        Assert.IsTrue(prepared.Success)
        Assert.AreEqual(8, prepared.Data.Rows(1).TimeSource.WorksheetColumn)
        Assert.AreEqual(10, prepared.Data.Rows(1).StatusSource.WorksheetColumn)
        status.StartRow += 1
        Assert.AreEqual("transport.row-alignment", CompetingRiskPreparation.Prepare(areas, options).Validation.Issues.Single().Code)
        Dim intersected = SpreadsheetSelectionTransport.JoinColumns(areas, SpreadsheetAreaAlignment.PhysicalIntersection)
        Assert.IsTrue(intersected.Success)
        Assert.AreEqual("competing-risk.row-alignment",
                        CompetingRiskPreparation.Prepare(intersected.Data, options).Validation.Issues.Single().Code)
        status.StartRow -= 1
        status.WorkbookName = "Different"
        Assert.AreEqual("transport.identity", CompetingRiskPreparation.Prepare(areas, options).Validation.Issues.Single().Code)
    End Sub

    <TestMethod>
    Public Sub TransportBudgetCountsActualAuditRowsAndAllProjectedCells()
        Dim options As New CompetingRiskAnalysisOptions(Codes(), 0, 1, header:=SpreadsheetHeaderMode.None)
        Dim limits As New InputSizeLimits(20000, 20000)
        Dim sourceRows = Enumerable.Range(0, 7688).Select(Function(i) {
            SpreadsheetCellValue.NumberCell(i), SpreadsheetCellValue.NumberCell(i Mod 3)}).ToArray()
        Dim boundary = Parsed(Capture(sourceRows.Take(7687), 2), options, limits)
        Dim result = CompetingRiskApplicationService.Run(boundary)
        Assert.AreEqual(7688, Table(result.Output, "competing-risk-incidence").RowCount)
        Assert.IsTrue(PortableOutputCodec.WriteDocument(result.Output).Length < PortableOutputCodec.MaximumCharacters)
        Dim overflow = Parsed(Capture(sourceRows, 2), options, limits)
        Dim fault = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() CompetingRiskApplicationService.Run(overflow))
        Assert.AreEqual("competing-risk.output-budget", fault.Report.Issues.Single().Code)
        Assert.AreEqual(7689, Table(CompetingRiskApplicationService.Run(overflow, {SpreadsheetCellValue.NumberCell(2)}).Output,
                                    "competing-risk-incidence").RowCount)
        Dim sameTime = sourceRows.Select(Function(row) New SpreadsheetCellValue() {SpreadsheetCellValue.NumberCell(0), row(1)})
        Assert.AreEqual(2, Table(CompetingRiskApplicationService.Run(Parsed(Capture(sameTime, 2), options, limits)).Output,
                                "competing-risk-incidence").RowCount)
    End Sub

    <TestMethod>
    Public Sub CompositePlacementRespectsReservationsAndGridCapacity()
        Dim parsedInput = Parsed(HandControl(), New CompetingRiskAnalysisOptions(Codes(), 1, 2, idColumn:=0))
        Dim result = CompetingRiskApplicationService.Run(parsedInput)
        Dim target = TargetPlanner.Create(New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.NewWorksheet,
            .WorksheetName = "AJ", .StartRow = 10, .StartColumn = 3}, HostCapabilityProfiles.OfficeJsExcel("OfficeOnline"))
        Dim items = result.Output.Artifacts.Select(Function(artifact) CompositeOutputItem.FromArtifact(artifact)).ToList()
        items.Add(CompositeOutputItem.Note("notes", "Point estimates only.", 1, 3))
        Dim occupiedStart = {New OutputRectangle(10, 3, 11, 8)}
        Assert.ThrowsException(Of InvalidOperationException)(Function() CompositeOutputPlanner.Create(
            "aalen-johansen", result.Output, items, target, reservations:=occupiedStart))
        Dim reservations = {New OutputRectangle(10, 20, 11, 22)}
        Dim plan = CompositeOutputPlanner.Create("aalen-johansen", result.Output, items, target, reservations:=reservations)
        Assert.AreEqual(5, plan.OccupiedRectangles.Count)
        For i = 0 To plan.OccupiedRectangles.Count - 1
            Assert.IsFalse(plan.OccupiedRectangles(i).Intersects(reservations(0)))
            For j = 0 To i - 1
                Assert.IsFalse(plan.OccupiedRectangles(i).Intersects(plan.OccupiedRectangles(j)))
            Next
        Next
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Function() CompositeOutputPlanner.Create(
            "aalen-johansen", result.Output, items, target, New OutputLayoutOptions(maxColumns:=10)))
    End Sub

    <TestMethod>
    Public Sub SamePreparedInputRemainsDeterministicAndIsolatedAcrossCallers()
        Dim input = Parsed(HandControl(), New CompetingRiskAnalysisOptions(Codes(), 1, 2, idColumn:=0))
        Dim baseline = PortableOutputCodec.WriteDocument(CompetingRiskApplicationService.Run(input).Output)
        Dim firstCause = {SpreadsheetCellValue.NumberCell(1)}
        Dim selectedCause = PortableOutputCodec.WriteDocument(CompetingRiskApplicationService.Run(input, firstCause).Output)
        Assert.AreNotEqual(baseline, selectedCause)
        Dim jobs = Enumerable.Range(0, 4).Select(Function(i) Task.Run(
            Function() PortableOutputCodec.WriteDocument(CompetingRiskApplicationService.Run(input, If(i Mod 2 = 0, Nothing, firstCause)).Output))).ToArray()
        Task.WaitAll(jobs.Cast(Of Task)().ToArray())
        For i = 0 To jobs.Length - 1
            Assert.AreEqual(If(i Mod 2 = 0, baseline, selectedCause), jobs(i).Result)
        Next
        Using cancellation As New CancellationTokenSource
            cancellation.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(Function() CompetingRiskApplicationService.Run(input, cancellation:=cancellation.Token))
        End Using
        Assert.AreEqual(baseline, PortableOutputCodec.WriteDocument(CompetingRiskApplicationService.Run(input).Output))
    End Sub
End Class
