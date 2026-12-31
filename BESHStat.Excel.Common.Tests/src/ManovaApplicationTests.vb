Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text.Json
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ManovaApplicationTests
    <DataTestMethod>
    <DataRow("one", 0.00084961975536068548)>
    <DataRow("two", 0.0044980835537285395)>
    <DataRow("unbalanced", 0.05984948685583184)>
    <DataRow("repeated", 0.00084961975536068548)>
    Public Sub ReportsAnchorAndEditableSeries(example As String, primaryP As Double)
        Dim source = ExampleData(example)
        Dim two = example = "two" OrElse example = "unbalanced"
        Dim repeated = example = "repeated"
        Dim options As New ManovaOptions(1, If(two, {3, 4}, If(repeated, {2, 3, 4}, {2, 3})), If(two, 2, -1),
            If(two, ManovaDesign.Crossed, ManovaDesign.OneWay), repeated, rowLabel:=0,
            output:=ManovaOutput.DefaultPairs Or ManovaOutput.ResponseTests Or ManovaOutput.MeanCharts Or ManovaOutput.Covariance Or
                    ManovaOutput.Diagnostics Or ManovaOutput.SourceRows Or ManovaOutput.IntervalCharts Or ManovaOutput.CanonicalChart Or ManovaOutput.HypothesisErrorChart)
        Dim result = ManovaApplicationService.Run(source, options)
        Dim tables = result.Output.Artifacts.OfType(Of OutputTableArtifact)().ToDictionary(Function(table) table.Id)
        Dim row = If(repeated, 3, 2)
        Assert.AreEqual(primaryP, CDbl(tables("table-manova-primary").Model.Values(row, 8)), 1.0E-10)
        Dim plots = result.Output.Artifacts.OfType(Of OutputPlotArtifact)().ToArray()
        Dim mean = plots.Single(Function(p) p.Id = "manova-means-0").Data.PreparedXY
        Assert.AreEqual(ChartAvailability.Available, mean.Availability)
        If Not repeated Then Assert.AreEqual(0.0, mean.Series(0).Points(0).Y.Value, 1.0E-10)
        Assert.IsTrue(tables.ContainsKey("table-manova-distances"))
        Assert.IsTrue(tables.ContainsKey("table-manova-canonical-coefficients"))
        Assert.IsTrue(plots.Any(Function(artifact) artifact.Id = "manova-hypothesis-error"))
        Assert.AreEqual(source.StartRow + 1, CInt(tables("table-manova-source-rows").Model.Values(2, 0)))
        Dim slovak = ManovaApplicationService.Project(result, New ManovaOptions(1, options.Responses, options.FactorB,
              options.Design, repeated, rowLabel:=0, primary:=ManovaCriterion.Wilks, culture:="sk-SK", output:=options.Output))
        Assert.AreEqual("Primárne omnibusové testy", slovak.Artifacts.OfType(Of OutputTableArtifact)().First().Caption)
        Assert.AreEqual("Wilks", CStr(slovak.Artifacts.OfType(Of OutputTableArtifact)().First().Model.Values(row, 1)))
    End Sub

    <TestMethod>
    Public Sub AdmissionUsesPhysicalIdentitiesAndJointRows()
        Dim source = ExampleData("one")
        source.Rows(0)(3) = SpreadsheetCellValue.TextCell("Y1")
        source.LinearModelPhysicalColumns = {2, 3, 8, 12}
        source.Rows(1)(0) = SpreadsheetCellValue.TextCell("=2+2")
        source.Rows(2)(3) = SpreadsheetCellValue.BlankCell()
        Dim options As New ManovaOptions(1, {3, 2}, rowLabel:=0, output:=ManovaOutput.SourceRows)
        Dim preview = ManovaApplicationService.Evaluate(source, options, True)
        Assert.IsNull(preview.Fit)
        Assert.IsFalse(preview.Validation.HasErrors)
        Assert.IsTrue(preview.Validation.Issues.Any(Function(issue) issue.Code = "manova.omitted"))
        Dim fit = ManovaApplicationService.Run(source, options)
        Assert.AreEqual(11, fit.Fit.SampleSize)
        Dim table = fit.Output.Artifacts.OfType(Of OutputTableArtifact)().Single(Function(item) item.Id = "table-manova-source-rows")
        Assert.AreEqual("Y1 [L]", table.Model.Values(2, 3))
        Assert.AreEqual("=2+2", table.Model.Values(2, 1))
        Assert.IsFalse(Enumerable.Range(2, table.RowCount - 2).Any(Function(i) CInt(table.Model.Values(i, 0)) = source.StartRow + 2))
        source.Rows(3)(3) = SpreadsheetCellValue.ErrorCell("#N/A", "native-code")
        Dim invalid = ManovaApplicationService.Evaluate(source, options, False)
        Assert.IsTrue(invalid.Validation.HasErrors)
        Dim fault = invalid.Validation.Issues.Single()
        Assert.AreEqual(12, fault.WorksheetColumn)
        Assert.AreEqual(source.StartRow + 3, fault.WorksheetRow)
        StringAssert.Contains(fault.Message, "native-code")
    End Sub

    <TestMethod>
    Public Sub PlannedMappingAndDesignValidationRetainFit()
        Dim source = ExampleData("two")
        Dim options As New ManovaOptions(1, {3, 4}, 2, ManovaDesign.Crossed, output:=ManovaOutput.None)
        Dim fit = ManovaApplicationService.Run(source, options)
        Dim raw = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "Manova", "contrasts.csv")).Replace(","c, Convert.ToChar(9))
        Dim projected = ManovaApplicationService.Project(fit, New ManovaOptions(1, {3, 4}, 2, ManovaDesign.Crossed,
            output:=ManovaOutput.None, contrastText:=raw))
        Assert.IsTrue(projected.Artifacts.Any(Function(artifact) artifact.Id = "table-manova-planned-joint"))
        Assert.ThrowsException(Of ArgumentException)(Sub() ManovaApplicationService.Project(fit, New ManovaOptions(1, {3, 4}, 2, ManovaDesign.Additive)))
        For i = 1 To 4
            source.Rows(i)(4) = SpreadsheetCellValue.BlankCell()
        Next
        Assert.IsTrue(ManovaApplicationService.Evaluate(source, options, True).Validation.Issues.Any(Function(issue) issue.Code = "manova.empty-cell"))
        Assert.IsFalse(ManovaApplicationService.Evaluate(source, New ManovaOptions(1, {3, 4}, 2, ManovaDesign.Additive), True).Validation.HasErrors)
    End Sub

    <TestMethod>
    Public Sub RejectsAmbiguousTypedFactorAndRepeatedDuplicateSubject()
        Dim source = ExampleData("one")
        source.Rows(1)(1) = SpreadsheetCellValue.NumberCell(1)
        source.Rows(2)(1) = SpreadsheetCellValue.TextCell("1")
        Assert.AreEqual("manova.ambiguous-level", ManovaApplicationService.Evaluate(source, New ManovaOptions(1, {2, 3}), True).Validation.Issues.Single().Code)
        source = ExampleData("repeated")
        source.Rows(2)(0) = source.Rows(1)(0)
        Dim options As New ManovaOptions(1, {2, 3, 4}, repeated:=True, rowLabel:=0)
        Assert.AreEqual("manova.subject-key", ManovaApplicationService.Evaluate(source, options, True).Validation.Issues.Single().Code)
        Assert.ThrowsException(Of OperationCanceledException)(
            Sub() ManovaApplicationService.Evaluate(source, options, False, New CancellationToken(True)))
    End Sub


    <TestMethod>
    Public Sub TukeyHasIndependentSixCellFamilies()
        Dim output = ManovaApplicationService.Run(ExampleData("two"), New ManovaOptions(1, {3, 4}, 2,
            ManovaDesign.Crossed, output:=ManovaOutput.Tukey)).Output
        Dim tables = output.Artifacts.OfType(Of OutputTableArtifact)().ToDictionary(Function(table) table.Id)
        Assert.IsFalse(tables.Keys.Any(Function(key) key.EndsWith("-joint", StringComparison.Ordinal)))
        Dim tukey = tables("table-manova-tukey")
        Assert.AreEqual(30, Enumerable.Range(2, tukey.RowCount - 2).Count(Function(i) TypeOf tukey.Model.Values(i, 2) Is Double))
        Assert.AreEqual(15, tukey.Model.Values(2, 9))
        Assert.AreEqual(6, tukey.Model.Values(2, 3))
        Assert.AreEqual(18, tukey.Model.Values(2, 4))
        Assert.AreEqual(-2.0, CDbl(tukey.Model.Values(3, 7)), 1.0E-10)
        Assert.AreEqual(Math.Sqrt(12), CDbl(tukey.Model.Values(3, 2)), 1.0E-10)
        Assert.AreEqual(0.1914419707299313, CDbl(tukey.Model.Values(3, 5)), 1.0E-6)
        Assert.AreEqual(ManovaOutput.None, New ManovaOptions(output:=ManovaOutput.MarginalPairs).Output)
        Assert.AreEqual(ManovaOutput.None, New ManovaOptions(design:=ManovaDesign.Additive, output:=ManovaOutput.Tukey Or ManovaOutput.CellPairs).Output)
        Assert.AreEqual("Occasion", New ManovaOptions(repeated:=True, plotEffect:="A:B").PlotEffect)
    End Sub

    <TestMethod>
    Public Sub InvalidPlannedPasteBlocksValidationComputeAndProjection()
        Dim source = ExampleData("two")
        Dim baseOptions As New ManovaOptions(1, {3, 4}, 2, ManovaDesign.Crossed)
        Dim fit = ManovaApplicationService.Run(source, baseOptions)
        Dim grid = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "Manova", "contrasts.csv")).Replace(","c, Convert.ToChar(9))
        Dim invalid As New ManovaOptions(1, {3, 4}, 2, ManovaDesign.Crossed, contrastText:=grid.Replace("-0.25", "NaN"))
        For Each validationOnly In {True, False}
            Dim result = ManovaApplicationService.Evaluate(source, invalid, validationOnly)
            Assert.IsNull(result.Output)
            Assert.IsNull(result.Fit)
            StringAssert.Contains(result.Validation.Issues.First().Message, "[3, 4]")
        Next
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() ManovaApplicationService.Project(fit, invalid))
        Dim lines = grid.TrimEnd().Split(Convert.ToChar(10))
        Dim shuffled = String.Join(Convert.ToChar(10).ToString(), lines.Select(Function(line)
            Dim fields = line.TrimEnd().Split(Convert.ToChar(9))
            Return String.Join(Convert.ToChar(9).ToString(), {fields(0)}.Concat(fields.Skip(1).Reverse()))
        End Function))
        Dim valid As New ManovaOptions(1, {3, 4}, 2, ManovaDesign.Crossed, contrastText:=shuffled)
        Dim table = ManovaApplicationService.Project(fit, valid).Artifacts.OfType(Of OutputTableArtifact)().
            Single(Function(item) item.Id = "table-manova-planned-components")
        Assert.AreEqual(1.0, CDbl(table.Model.Values(2, 4)), 1.0E-10)
        Assert.AreEqual(-1.0, CDbl(table.Model.Values(3, 4)), 1.0E-10)
    End Sub

    <TestMethod>
    Public Sub DiagnosticPairIsIndependentOfProfilesAndHeCoordinates()
        Dim result = ManovaApplicationService.Run(ExampleData("repeated"), New ManovaOptions(1, {2, 3, 4},
            repeated:=True, diagnosticX:=2, diagnosticY:=0, output:=ManovaOutput.DiagnosticCharts))
        Dim charts = result.Output.Artifacts.OfType(Of OutputPlotArtifact)().ToDictionary(Function(plot) plot.Id)
        Assert.IsFalse(charts.ContainsKey("manova-means-0"))
        Dim scatter = charts("manova-observed-pair").Data.PreparedXY
        Assert.AreEqual("T3 [F]", scatter.XAxis.Title)
        Assert.AreEqual("T1 [D]", scatter.YAxis.Title)
        Assert.AreEqual(8.0, scatter.Series(0).Points(0).X.Value)
        Assert.AreEqual(10.0, scatter.Series(0).Points(0).Y.Value)
    End Sub

    Private Shared Function ExampleData(name As String) As SpreadsheetRangeData
        Dim rows = File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "Manova", name & ".csv")).Select(Function(line) line.Split(","c)).ToArray()
        Dim source As New SpreadsheetRangeData With {.WorksheetName = "Trial", .StartRow = 11, .StartColumn = 2,
            .RowCount = rows.Length, .ColumnCount = rows(0).Length,
            .Address = $"B11:{SpreadsheetRangeAddress.ColumnLetters(rows(0).Length + 1)}{10 + rows.Length}"}
        For Each row In rows
            Dim cells As New List(Of SpreadsheetCellValue)
            For Each value As String In row
                Dim number As Double
                cells.Add(If(Double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, number),
                          SpreadsheetCellValue.NumberCell(number), SpreadsheetCellValue.TextCell(value)))
            Next
            source.Rows.Add(cells)
        Next
        Return source
    End Function

    <DataTestMethod>
    <DataRow("repeated-constant","en-US")>
    <DataRow("repeated-constant","sk-SK")>
    <DataRow("repeated-middle-shift","en-US")>
    <DataRow("repeated-crossed","en-US")>
    <DataRow("repeated-crossed","sk-SK")>
    Public Sub RepeatedWorksheetRowsMatchDirectPairOracle(name As String, culture As String)
        Dim crossed = name = "repeated-crossed"
        Dim path = System.IO.Path.Combine(AppContext.BaseDirectory,"ManovaRepeated")
        Dim fixture = If(name = "repeated-middle-shift","repeated-middle",name)
        Dim lines = File.ReadAllLines(System.IO.Path.Combine(path,fixture & ".csv"))
        Dim width = If(crossed,6,5)
        Dim source As New SpreadsheetRangeData With {.Address=$"A1:{If(crossed,"F","E")}{lines.Length}",
            .WorksheetName="Study",.StartColumn=1,.StartRow=1,.RowCount=lines.Length,.ColumnCount=width}
        For i = 0 To lines.Length - 1
            Dim row As New List(Of SpreadsheetCellValue)
            Dim fields = lines(i).Split(","c)
            For j = 0 To width - 1
                Dim number As Double
                If Double.TryParse(fields(j),NumberStyles.Float,CultureInfo.InvariantCulture,number) Then
                    If name = "repeated-middle-shift" AndAlso j=3 Then number += 2.0 ^ 54
                    row.Add(SpreadsheetCellValue.NumberCell(number))
                Else
                    row.Add(SpreadsheetCellValue.TextCell(fields(j)))
                End If
            Next
            source.Rows.Add(row)
        Next
        Dim output = ManovaOutput.DefaultPairs Or ManovaOutput.ResponseTests Or ManovaOutput.Covariance
        Dim options As New ManovaOptions(1,If(crossed,{3,4,5},{2,3,4}),If(crossed,2,-1),
            If(crossed,ManovaDesign.Crossed,ManovaDesign.OneWay),True,rowLabel:=0,output:=output,culture:=culture)
        Dim result = ManovaApplicationService.Run(source,options)
        Dim tables = result.Output.Artifacts.OfType(Of OutputTableArtifact)().ToDictionary(Function(table) table.Id)
        Dim tablePairs = tables("table-manova-occasion-pairs").Model
        Using oracle = JsonDocument.Parse(File.ReadAllText(System.IO.Path.Combine(path,"repeated-oracle.json")))
            Dim reference = oracle.RootElement.GetProperty("fixtures").GetProperty(name)
            Dim pairs = reference.GetProperty("pairs")
            Dim expectedCount = If(crossed,21,9)
            Assert.AreEqual(expectedCount+3,tablePairs.RowCount)
            Dim seen As New HashSet(Of String)(StringComparer.Ordinal)
            For i = 2 To 1 + expectedCount
                Dim group = CStr(tablePairs.Values(i,0))
                If group = "Fitted grand mean" OrElse group = "Vyrovnaný celkový priemer" Then group = "grand"
                Dim labels = System.Text.RegularExpressions.Regex.Matches(CStr(tablePairs.Values(i,1)),"T[123]").
                    Cast(Of System.Text.RegularExpressions.Match)().Select(Function(item) item.Value).ToArray()
                Dim key = group & ":" & String.Join("-",labels)
                Assert.IsTrue(seen.Add(key),key)
                Dim row = pairs.GetProperty(key)
                Assert.AreEqual(expectedCount,CInt(tablePairs.Values(i,12)))
                Assert.AreEqual(row.GetProperty("estimate").GetDouble(),CDbl(tablePairs.Values(i,2)),1.0E-10,key)
                If row.GetProperty("p").ValueKind = JsonValueKind.Null Then
                    For Each column In {3,4,6,7,8,9}
                        Assert.IsNull(tablePairs.Values(i,column),key)
                    Next
                    Assert.AreEqual(If(culture="sk-SK","Nedostupné","Unavailable"),tablePairs.Values(i,10))
                    StringAssert.Contains(CStr(tablePairs.Values(i,13)),If(culture="sk-SK","nulový","zero"))
                Else
                    Assert.AreEqual(row.GetProperty("SE").GetDouble(),CDbl(tablePairs.Values(i,3)),1.0E-10,key)
                    Dim statistic = row.GetProperty("F").GetDouble()
                    Assert.AreEqual(statistic,CDbl(tablePairs.Values(i,4)),1.0E-10*(1+statistic),key)
                    Assert.AreEqual(row.GetProperty("df2").GetDouble(),CDbl(tablePairs.Values(i,5)))
                    Assert.AreEqual(1.0,CDbl(tablePairs.Values(i,11)))
                    Assert.AreEqual(Math.Log(row.GetProperty("p").GetDouble()),Math.Log(CDbl(tablePairs.Values(i,6))),1.0E-10,key)
                    Assert.AreEqual(Math.Log(row.GetProperty("Holm").GetDouble()),Math.Log(CDbl(tablePairs.Values(i,7))),1.0E-10,key)
                    For endpoint = 0 To 1
                        Dim limit = row.GetProperty("interval")(endpoint).GetDouble()
                        Assert.AreEqual(limit,CDbl(tablePairs.Values(i,8+endpoint)),1.0E-10*(1+Math.Abs(limit)),key)
                    Next
                    Dim rejects = row.GetProperty("reject").GetBoolean()
                    Assert.AreEqual(If(culture="sk-SK",If(rejects,"Zamietnuť","Nezamietnuť"),
                        If(rejects,"Reject","Do not reject")),tablePairs.Values(i,10),key)
                End If
            Next
            Assert.AreEqual(expectedCount,seen.Count)
            If crossed Then CheckCrossedRepeatedEffects(tables, reference.GetProperty("effects"), culture)

        End Using
    End Sub

    Private Shared Sub CheckCrossedRepeatedEffects(tables As Dictionary(Of String, OutputTableArtifact), oracle As JsonElement, culture As String)
        Dim omnibus = tables("table-manova-omnibus").Model
        Dim seen As New HashSet(Of String)(StringComparer.Ordinal)
        Assert.AreEqual(31, omnibus.RowCount)
        For i = 2 To 29
            Dim effect = CStr(omnibus.Values(i, 0)).Replace("Meranie", "Occasion").Replace("Priemer subjektu", "Subject average")
            Dim criterion = CStr(omnibus.Values(i, 1))
            Assert.IsTrue(seen.Add(effect & "|" & criterion))
            Dim expected = oracle.GetProperty(effect).GetProperty("criteria").GetProperty(criterion)
            Assert.AreEqual(expected.GetProperty("statistic").GetDouble(), CDbl(omnibus.Values(i, 4)), 1.0E-10, effect)
            Assert.AreEqual(expected.GetProperty("F").GetDouble(), CDbl(omnibus.Values(i, 5)), 1.0E-10, effect)
            Assert.AreEqual(expected.GetProperty("df1").GetDouble(), CDbl(omnibus.Values(i, 6)), 1.0E-12, effect)
            Assert.AreEqual(expected.GetProperty("df2").GetDouble(), CDbl(omnibus.Values(i, 7)), 1.0E-12, effect)
            Assert.AreEqual(Math.Log(expected.GetProperty("p").GetDouble()), Math.Log(CDbl(omnibus.Values(i, 8))), 1.0E-10, effect)
            If expected.GetProperty("bound").GetBoolean() Then
                Assert.AreEqual(If(culture="sk-SK","Horná hranica F / dolná hranica p","F upper bound / p lower bound"), omnibus.Values(i, 10))
            End If
        Next
        Assert.AreEqual(28, seen.Count)
        For Each effect In oracle.EnumerateObject()
            Dim id = effect.Name.Replace("Subject average · ", "Average:").Replace("×", ":").Replace(":", "-").ToLowerInvariant()
            For Each kind In {"H","E"}
                Dim matrix = tables($"table-manova-{kind.ToLowerInvariant()}-{id}").Model
                Dim expected = effect.Value.GetProperty(kind)
                Assert.AreEqual(expected.GetArrayLength()+2, matrix.RowCount)
                For i = 0 To expected.GetArrayLength()-1
                    For j = 0 To expected(i).GetArrayLength()-1
                        Assert.AreEqual(expected(i)(j).GetDouble(), CDbl(matrix.Values(i+2,j+1)), 1.0E-10, effect.Name)
                    Next
                Next
            Next
        Next
    End Sub
End Class
