Option Explicit On
Option Strict On
Imports BESHStatNG.Core.assumptions
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports System.Threading.Tasks
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class AssumptionReportTests
    Public Shared Function Sample(Optional n As Integer = 30) As Double()
        Return Enumerable.Range(1, n).Select(Function(i) Math.Sin(i * 1.7) + i * 0.11 + (i Mod 5) * 0.2).Reverse().ToArray()
    End Function
    Private Shared Function Input(Optional n As Integer = 30) As AssumptionReportInput
        Return New AssumptionReportInput({Sample(n), Sample(n + 2)}, {"Z'eta", "0"})
    End Function
    <DataTestMethod>
    <DataRow(8)> <DataRow(9)> <DataRow(4999)>
    Public Sub ShippingEligibilityAndFiveBlocks(n As Integer)
        Dim original = Sample(n)
        Dim result = AssumptionReportPolicy.Build(New AssumptionReportInput({original}, {"Name"}), New AssumptionReportOptions(AssumptionReportKind.Normality))
        Dim eligible As New NormalityReportEligibility(n)
        Assert.AreEqual(n > 3 AndAlso n < 5000, eligible.Shapiro)
        Assert.AreEqual(n >= 9, eligible.DAgostino)
        Assert.AreEqual(n > 1, eligible.AndersonDarling)
        If n >= 4999 Then
            ' Independent biased-moment/D'Agostino transforms on this exact generated input.
            ' The chi-square2 tail exp(-K2/2) is below the positive Double range.
            Dim direct = Global.BESHStatNG.Core.assumptions.DAgostino(DirectCast(original.Clone(), Double()), "")
            Assert.AreEqual(4256.080801494699, direct.TestStatistics1, 2.0E-8)
            Assert.AreEqual(0.0, direct.Pvalue)
            result.ThrowIfFailed()
        End If
        Assert.IsTrue(result.Success, String.Join("; ", result.Validation.Issues.Select(Function(i) i.Code & ": " & i.Message)))
        Dim table = result.Tables(0).ToLegacyTable().ToOutputModel()
        Assert.AreEqual(16, table.RowCount)
        Assert.AreEqual(2, table.ColumnCount)
        Assert.AreEqual("Normality Tests", table.Values(0, 0))
        Assert.AreEqual("Name", table.Values(0, 1))
        CollectionAssert.AreEqual(New Integer() {3, 6, 9, 12, 15}, table.PvalueCells.Select(Function(c) c.BodyRow).ToArray())
        Assert.IsTrue(table.PvalueCells.All(Function(c) c.BodyColumn = 2))
        If n > 3 AndAlso n < 5000 Then
            Dim err As String = Nothing
            Dim expected = Global.BESHStatNG.Core.assumptions.ShapiroWilk(DirectCast(original.Clone(), Double()), err)
            Assert.AreEqual(expected.TestStatistics1, CDbl(table.Values(2, 1)), 1.0E-12)
            Assert.AreEqual(expected.Pvalue, CDbl(table.Values(3, 1)), 1.0E-12)
        Else
            Assert.AreEqual("Unavailable: Shapiro–Wilk requires 4 to 4,999 observations.", table.Values(1, 1))
            Assert.IsTrue(result.Validation.Issues.Any(Function(i) i.Code = "NORMALITY_SW_NOT_APPLICABLE"))
        End If
        If n >= 9 Then
            ' Match the actual preceding Shapiro-Wilk stage, which sorts the report's working copy.
            Dim ordered = DirectCast(original.Clone(), Double())
            Array.Sort(ordered)
            Dim expected = Global.BESHStatNG.Core.assumptions.DAgostino(ordered, "")
            Assert.AreEqual(expected.TestStatistics1, CDbl(table.Values(5, 1)), 1.0E-12)
            Assert.AreEqual(expected.Pvalue, CDbl(table.Values(6, 1)), 1.0E-12)
            If n = 4999 Then Assert.AreEqual(4256.080801494699, CDbl(table.Values(5, 1)), 2.0E-8, "Independent omnibus reference also verifies the report stage")
        Else
            Assert.AreEqual("NA n<9", table.Values(4, 1))
        End If
        Dim ad = Global.BESHStatNG.Core.assumptions.AndersonDarlingTEST(DirectCast(original.Clone(), Double()))
        If n = 4999 Then
            ' The defined fitted-normal statistic exceeds the accepted1.159 calibration limit.
            Assert.AreEqual(55.54935226107054, ad.TestStatistics1, 1.0E-8, "Independent fitted-normal A2 with Stephens adjustment")
            Assert.AreEqual(ad.TestStatistics1, CDbl(table.Values(8, 1)), 1.0E-12)
            Assert.IsTrue(Double.IsNaN(ad.Pvalue), "No tail probability is certified beyond the accepted calibration range")
            Dim unavailable = "Beyond the approximate 0.005 critical value (adjusted AD statistic exceeds 1.159). Approximate fitted-normal AD calibration unavailable; no p-value or decision is inferred."
            Assert.AreEqual(unavailable, ad.strSpecialInformation)
            Assert.AreEqual(unavailable, table.Values(7, 1))
            Assert.AreEqual(unavailable, table.Values(9, 1))
            Assert.IsTrue(result.Validation.Issues.Any(Function(i) i.Code = "NORMALITY_AD_CALIBRATION_UNAVAILABLE"))
        Else
            Assert.AreEqual(ad.Pvalue, CDbl(table.Values(9, 1)), 1.0E-12)
        End If
        CollectionAssert.AreEqual(Sample(n), original)
    End Sub

    <DataTestMethod>
    <DataRow(False, False)> <DataRow(True, False)> <DataRow(False, True)> <DataRow(True, True)>
    Public Sub SupplementPlanAndImmutability(descriptive As Boolean, box As Boolean)
        Dim source = Input()
        Dim before = source.Groups
        Dim result = AssumptionReportPolicy.Build(source, New AssumptionReportOptions(AssumptionReportKind.Normality, descriptive:=descriptive, boxSummary:=box))
        Assert.IsTrue(result.Success)
        Assert.AreEqual(1 + If(descriptive, 1, 0), result.Tables.Count)
        Assert.AreEqual(1 + If(descriptive, 1, 0) + If(box, 1, 0), result.Stages.Count)
        Assert.AreEqual(1, result.BlankRowsBetweenTables)
        If box Then Assert.AreEqual(AssumptionOutputStage.WindowsBoxSummaryAndChart, result.Stages.Last())
        Dim artifact = result.Tables(0).ToArtifact(0)
        Dim copy = artifact.Model
        copy.Values(0, 0) = "mutated"
        Assert.AreEqual("Normality Tests", artifact.Model.Values(0, 0))
        Dim scratch = result.LegacyWorkingGroups
        scratch(0)(0) = 10000
        CollectionAssert.AreEqual(before(0), source.Groups(0))
        Assert.AreNotEqual(10000.0, result.LegacyWorkingGroups(0)(0))
    End Sub

    <DataTestMethod>
    <DataRow("n")> <DataRow("mean")> <DataRow("median")> <DataRow("cv")>
    <DataRow("variance")> <DataRow("sd")> <DataRow("sem")> <DataRow("skewness")>
    <DataRow("kurtosis")> <DataRow("q1")> <DataRow("q3")> <DataRow("iqr")>
    <DataRow("minimum")> <DataRow("maximum")> <DataRow("range")> <DataRow("swstat")> <DataRow("swpvalue")>
    Public Sub EveryDescriptiveSelectionUsesCore(key As String)
        Dim inputData = Input()
        Dim result = AssumptionReportPolicy.Build(inputData, New AssumptionReportOptions(AssumptionReportKind.Descriptive, statistics:={key}))
        Assert.IsTrue(result.Success)
        Dim table = result.Tables(0).ToLegacyTable().ToOutputModel()
        Dim core As New DescriptiveStat(inputData.Groups(0))
        core.compute()
        Dim expected = core.wrapSelf(True, New List(Of String) From {key})
        Assert.AreEqual(expected(0, 0), table.Values(2, 0))
        Assert.AreEqual(expected(0, 1), table.Values(2, 1))
        Assert.AreEqual("Z'eta", table.Values(1, 1))
        Assert.AreEqual(If(key = "swpvalue", 2, 0), table.PvalueCells.Count)
    End Sub

    <DataTestMethod>
    <DataRow(1)> <DataRow(2)> <DataRow(4)> <DataRow(8)> <DataRow(15)>
    Public Sub HomogeneityCoreMethodsAndOrdering(bits As Integer)
        Dim inputData = Input()
        Dim result = AssumptionReportPolicy.Build(inputData, New AssumptionReportOptions(AssumptionReportKind.Homogeneity, homogeneity:=CType(bits, HomogeneityMethods)))
        Assert.IsTrue(result.Success)
        Dim table = result.Tables(0).ToLegacyTable().ToOutputModel()
        Dim row = 1, index = 0
        For Each flag In {1, 2, 4, 8}
            If (bits And flag) = 0 Then Continue For
            Dim expected As Global.BESHStatNG.Core.TestResult
            Dim label As String
            Select Case flag
                Case 1 : expected = Global.BESHStatNG.Core.assumptions.FlignerKilleenTEST(inputData.Groups) : label = "Fligner-Killeen"
                Case 2 : expected = Global.BESHStatNG.Core.assumptions.LeveneTEST(inputData.Groups, True) : label = "Levene"
                Case 4 : expected = Global.BESHStatNG.Core.assumptions.SquaredRanksTestVARIANCE(inputData.Groups) : label = "Squared Ranks"
                Case Else : expected = Global.BESHStatNG.Core.assumptions.BartlettTEST(inputData.Groups) : label = "Bartlett"
            End Select
            Assert.AreEqual(label, table.Values(row, 0))
            Assert.AreEqual(If(flag = 8, "K-squared", "Test statistics"), table.Values(row + 1, 0))
            Assert.AreEqual(expected.TestStatistics1, CDbl(table.Values(row + 1, 1)), 1.0E-12)
            row += 2
            If flag = 8 Then
                Assert.AreEqual("df", table.Values(row, 0))
                Assert.AreEqual(1.0R, table.Values(row, 1))
                row += 1
            End If
            Assert.AreEqual("P-value", table.Values(row, 0))
            Assert.AreEqual(expected.Pvalue, CDbl(table.Values(row, 1)), 1.0E-12)
            Assert.AreEqual(row, table.PvalueCells(index).BodyRow)
            Assert.AreEqual(2, table.PvalueCells(index).BodyColumn)
            row += 1
            index += 1
        Next
        Assert.AreEqual(row, table.RowCount)
        Assert.AreEqual(index, table.PvalueCells.Count)
    End Sub

    <DataTestMethod> <DataRow(AssumptionOutlierMethod.Grubbs, 30)> <DataRow(AssumptionOutlierMethod.Rosner, 30)>
    <DataRow(AssumptionOutlierMethod.Rosner, 14)> <DataRow(AssumptionOutlierMethod.Rosner, 20)>
    Public Sub OutlierValuesAndFixedPadding(method As AssumptionOutlierMethod, n As Integer)
        Dim values = Sample(n)
        values(0) = 1000
        Dim inputData As New AssumptionReportInput({values}, {"outlier"})
        Dim result = AssumptionReportPolicy.Build(inputData, New AssumptionReportOptions(AssumptionReportKind.Outliers, outlierMethod:=method))
        Assert.IsTrue(result.Success)
        Dim model = result.Tables(0).ToLegacyTable().ToOutputModel()
        Assert.AreEqual(0.05D, model.Values(1, 1))
        If method = AssumptionOutlierMethod.Grubbs Then
            Dim core = Global.BESHStatNG.Core.assumptions.Grubbs(DirectCast(values.Clone(), Double()), 0.05)
            Assert.AreEqual(core.TestStatistics1, model.Values(2, 1))
            Assert.AreEqual(core.TestStatistics2, model.Values(3, 1))
            Assert.AreEqual(core.strSpecialInformation, model.Values(4, 1))
        Else
            Assert.AreEqual(14, model.RowCount)
            Dim core = Global.BESHStatNG.Core.assumptions.Rosner(DirectCast(values.Clone(), Double()), 0.05)
            Assert.AreEqual(If(core Is Nothing, 0, core.Length), model.Values(2, 1))
            Assert.AreEqual("List of Outliers:", model.Values(3, 1))
            If core IsNot Nothing Then Assert.AreEqual(core(0), model.Values(4, 1))
            If n < 15 Then Assert.IsTrue(result.Validation.HasWarnings)
        End If
        CollectionAssert.AreEqual(values, inputData.Groups(0))
    End Sub

    <DataTestMethod> <DataRow(AssumptionSymmetryMethod.MiaoGelGastwirth)> <DataRow(AssumptionSymmetryMethod.CabilioMasaro)>
    Public Sub SymmetryCoreAndConstantZeroAreNumeric(method As AssumptionSymmetryMethod)
        Dim result = AssumptionReportPolicy.Build(New AssumptionReportInput({New Double() {3, 3, 3, 3}}, {"constant"}),
            New AssumptionReportOptions(AssumptionReportKind.Symmetry, symmetry:=method))
        Assert.IsTrue(result.Success)
        Dim model = result.Tables(0).ToLegacyTable().ToOutputModel()
        Assert.AreEqual(0.0, CDbl(model.Values(2, 1)))
        Assert.AreEqual(1.0, CDbl(model.Values(3, 1)))
    End Sub

    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(5)>
    Public Sub InvalidInputsAreAtomicAndStructured(which As Integer)
        Dim inputData = Input()
        Dim options As New AssumptionReportOptions(AssumptionReportKind.Normality)
        Dim code As String
        Select Case which
            Case 0 : inputData = Nothing : code = "ASSUMPTION_SHAPE"
            Case 1 : inputData = New AssumptionReportInput({Array.Empty(Of Double)()}, {"x"}) : code = "ASSUMPTION_EMPTY_GROUP"
            Case 2 : inputData = New AssumptionReportInput({New Double() {1, Double.NaN}}, {"x"}) : code = "ASSUMPTION_NONFINITE"
            Case 3 : options = New AssumptionReportOptions(CType(99, AssumptionReportKind)) : code = "ASSUMPTION_OPTIONS"
            Case 4 : options = New AssumptionReportOptions(AssumptionReportKind.Outliers, alpha:=0D) : code = "ASSUMPTION_ALPHA"
            Case Else : inputData = New AssumptionReportInput({New Double() {1}}, {"x", "y"}) : code = "ASSUMPTION_SHAPE"
        End Select
        Dim result = AssumptionReportPolicy.Build(inputData, options)
        Assert.IsFalse(result.Success)
        Assert.AreEqual(0, result.Tables.Count)
        Assert.IsTrue(result.Validation.Issues.Any(Function(i) i.Code = code))
    End Sub

    <TestMethod>
    Public Sub SourceCoordinatesStayWithOriginalValuesAndFailureDoesNotWrite()
        Dim sources = {New UnivariateObservationSource(0, 0, 2, 1, 103, 5, "book", "sheet", "S", "E101:E107"),
            New UnivariateObservationSource(0, 1, 4, 1, 107, 5, "book", "sheet", "S", "E101:E107")}
        Dim inputData As New AssumptionReportInput({New Double() {2, Double.PositiveInfinity}}, {"x"}, sources)
        Dim result = AssumptionReportPolicy.Build(inputData, New AssumptionReportOptions(AssumptionReportKind.Normality))
        Assert.IsFalse(result.Success)
        Dim issue = result.Validation.Issues.Single()
        Assert.AreEqual("ASSUMPTION_NONFINITE", issue.Code)
        Assert.AreEqual(107, issue.WorksheetRow)
        Assert.AreEqual(4, issue.SelectedRow)
        Assert.AreEqual(103, inputData.Sources(0).WorksheetRow)
        Assert.AreEqual(0, result.Tables.Count) 'only successful tables can reach a writer
    End Sub

    <TestMethod>
    Public Sub CoreNullFailureCancellationAndNoOutputAreDistinct()
        Dim constantData As New AssumptionReportInput({New Double() {4, 4, 4, 4}}, {"x"})
        Dim failed = AssumptionReportPolicy.Build(constantData, New AssumptionReportOptions(AssumptionReportKind.Normality))
        Assert.IsTrue(failed.Success)
        Assert.IsTrue(failed.Validation.Issues.Any(Function(i) i.Code = "NORMALITY_SW_UNAVAILABLE"))
        Assert.AreEqual(1, failed.Tables.Count)
        Assert.IsInstanceOfType(failed.Tables(0).ToArtifact(0).Model.Values(3, 1), GetType(String))
        failed.ThrowIfFailed()
        Dim cancelled = AssumptionReportPolicy.Build(Input(), New AssumptionReportOptions(AssumptionReportKind.Normality), New CancellationToken(True))
        Assert.AreEqual("ASSUMPTION_CANCELLED", cancelled.Validation.Issues.Last().Code)
        Assert.AreEqual(0, cancelled.Tables.Count)
        Dim empty = AssumptionReportPolicy.Build(Input(), New AssumptionReportOptions(AssumptionReportKind.Homogeneity))
        Assert.IsTrue(empty.Success)
        Assert.AreEqual("ASSUMPTION_NO_OUTPUT", empty.Validation.Issues.Single().Code)
    End Sub

    <DataTestMethod> <DataRow(1)> <DataRow(2)> <DataRow(4)> <DataRow(8)>
    Public Sub ConstantHomogeneityAndSingleGroupExposeRawCoreOutcome(bits As Integer)
        Dim groups = New Double()() {New Double() {2, 2, 2, 2}, New Double() {3, 3, 3, 3, 3}}
        Dim result = AssumptionReportPolicy.Build(New AssumptionReportInput(groups, {"same", "same"}),
            New AssumptionReportOptions(AssumptionReportKind.Homogeneity, homogeneity:=CType(bits, HomogeneityMethods)))
        'Core may fail or return undefined numeric cells; neither becomes a valid zero/NA.
        If result.Success Then
            Dim values = result.Tables(0).ToArtifact(0).Model.Values
            Dim probabilityRow = If(bits = 8, 4, 3)
            If Double.IsNaN(CDbl(values(2, 1))) OrElse Double.IsNaN(CDbl(values(probabilityRow, 1))) OrElse Double.IsInfinity(CDbl(values(2, 1))) Then
                Assert.IsTrue(result.Validation.Issues.Any(Function(i) i.Code = "ASSUMPTION_UNDEFINED_RESULT"))
            End If
        Else
            Assert.AreEqual(0, result.Tables.Count)
            Assert.AreEqual("ASSUMPTION_CORE_FAILURE", result.Validation.Issues.Last().Code)
        End If
        Dim singleGroup = AssumptionReportPolicy.Build(New AssumptionReportInput({Sample()}, {"single"}),
            New AssumptionReportOptions(AssumptionReportKind.Homogeneity, homogeneity:=CType(bits, HomogeneityMethods)))
        Assert.IsTrue(singleGroup.Success OrElse singleGroup.Tables.Count = 0)
    End Sub

    <TestMethod>
    Public Sub SingleObservationHasExplicitAdDomainAndFreshGroupDiagnosticsStayIsolated()
        Dim one = AssumptionReportPolicy.Build(New AssumptionReportInput({New Double() {5}}, {"one"}), New AssumptionReportOptions(AssumptionReportKind.Normality))
        Assert.IsTrue(one.Success)
        Assert.AreEqual(5, one.Validation.Issues.Count)
        For Each row In {7, 8, 9}
            Assert.AreEqual("Unavailable: fitted-normal AD requires 8 <= n <= 8192.", one.Tables(0).ToArtifact(0).Model.Values(row, 1))
        Next
        Assert.IsTrue(one.Validation.Issues.Any(Function(issue) issue.Code = "NORMALITY_AD_NOT_APPLICABLE"))
        Dim failed = AssumptionReportPolicy.Build(New AssumptionReportInput({New Double() {2, 2, 2, 2}, Sample()}, {"bad", "good"}), New AssumptionReportOptions(AssumptionReportKind.Normality))
        Assert.IsTrue(failed.Success)
        Assert.IsTrue(failed.Validation.Issues.Any(Function(i) i.Code = "NORMALITY_SW_UNAVAILABLE" AndAlso i.FieldPath = "groups[0].shapiro"))
        Assert.IsInstanceOfType(failed.Tables(0).ToArtifact(0).Model.Values(3, 2), GetType(Double))
        Dim fresh = AssumptionReportPolicy.Build(Input(), New AssumptionReportOptions(AssumptionReportKind.Normality))
        Assert.IsTrue(fresh.Success)
        Assert.IsFalse(fresh.Validation.HasErrors)
    End Sub

    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)>
    Public Sub InvalidSourceMapsFailWithoutFabricatingCoordinates(which As Integer)
        Dim src = New UnivariateObservationSource(If(which = 0, 1, 0), 0, If(which = 1, -2, 1), 1, 101, 4, "book", "sheet", "S", "D101:D107")
        Dim sources = If(which = 2, New UnivariateObservationSource() {src, src}, {src})
        Dim result = AssumptionReportPolicy.Build(New AssumptionReportInput({New Double() {1, 2, 3}}, {"x"}, sources), New AssumptionReportOptions(AssumptionReportKind.Normality))
        Assert.IsFalse(result.Success)
        Assert.IsTrue(result.Validation.Issues.Any(Function(i) i.Code = "ASSUMPTION_SOURCE_MAP"))
    End Sub

    <TestMethod>
    Public Sub NoncontiguousSourcesStayOriginalAfterScratchSortAndNamesNeverReorder()
        Dim values = New Double() {10, 2, 8, 3, 4}
        Dim rows = New Integer() {101, 103, 107, 109, 111}
        Dim sources = rows.Select(Function(row, index) New UnivariateObservationSource(0, index, index + 1, 1, row, 4, "book", "sheet", "S", "D101:D111")).ToArray()
        Dim inputData As New AssumptionReportInput({values, Sample()}, {"same", "same"}, sources)
        Dim result = AssumptionReportPolicy.Build(inputData, New AssumptionReportOptions(AssumptionReportKind.Normality))
        Assert.IsTrue(result.Success)
        CollectionAssert.AreEqual(rows, inputData.Sources.Select(Function(s) s.WorksheetRow).ToArray())
        CollectionAssert.AreEqual(values, inputData.Groups(0))
        CollectionAssert.AreEqual(values.OrderBy(Function(v) v).ToArray(), result.LegacyWorkingGroups(0))
        Dim model = result.Tables(0).ToArtifact(0).Model
        Assert.AreEqual("same", model.Values(0, 1))
        Assert.AreEqual("same", model.Values(0, 2))
    End Sub

    <DataTestMethod> <DataRow(-0.05)> <DataRow(0.0)> <DataRow(1.0)> <DataRow(2.0)>
    Public Sub AlphaIsExplicitAndNotLocalized(value As Double)
        Dim result = AssumptionReportPolicy.Build(Input(), New AssumptionReportOptions(AssumptionReportKind.Outliers, outlierMethod:=AssumptionOutlierMethod.Grubbs, alpha:=CDec(value)))
        Assert.IsFalse(result.Success)
        Assert.AreEqual("ASSUMPTION_ALPHA", result.Validation.Issues.Single().Code)
    End Sub

    <DataTestMethod> <DataRow("")> <DataRow("sk-SK")>
    Public Sub CulturesAndFreshConcurrentInstances(culture As String)
        Dim saved = Thread.CurrentThread.CurrentCulture
        Try
            Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim requests = Enumerable.Range(1, 6).Select(Function(i) Task.Run(Function() AssumptionReportPolicy.Build(Input(), New AssumptionReportOptions(AssumptionReportKind.Normality, descriptive:=True)))).ToArray()
            Task.WaitAll(requests)
            Dim model = requests(0).Result.Tables(0).ToLegacyTable().ToOutputModel()
            For Each request In requests
                Assert.IsTrue(request.Result.Success)
                Assert.AreEqual(model.Values(2, 1), request.Result.Tables(0).ToLegacyTable().ToOutputModel().Values(2, 1))
                Assert.IsInstanceOfType(model.Values(2, 1), GetType(Double))
            Next
        Finally
            Thread.CurrentThread.CurrentCulture = saved
        End Try
    End Sub

    Private Shared Sub AssertCurrentNormalityLayout(model As ResultTableOutputModel)
        'The report retains the original labels and adds two three-row blocks.
        Assert.AreEqual(16, model.RowCount)
        Assert.AreEqual(2, model.ColumnCount)
        Dim labels = {"Normality Tests", "Shapiro-Wilk test", "Test statistics", "Two-sided P-value",
            "D'Agostino-Pearson K2 test", "Test statistics", "Two-sided P-value", "Anderson Darling test",
            "Adjusted AD statistic", "Approximate upper-tail p-value",
            "Shapiro–Francia test", "W′ statistic", "Approximate lower-tail p-value",
            "Cramér–von Mises test", "W² statistic", "Approximate upper-tail p-value"}
        For row = 0 To labels.Length - 1
            Assert.AreEqual(labels(row), model.Values(row, 0), "label " & row.ToString(CultureInfo.InvariantCulture))
        Next
        Assert.AreEqual("Name", model.Values(0, 1))
        CollectionAssert.AreEqual(New Integer() {3, 6, 9, 12, 15}, model.PvalueCells.Select(Function(cell) cell.BodyRow).ToArray())
        Assert.IsTrue(model.PvalueCells.All(Function(cell) cell.BodyColumn = 2))
    End Sub

    <DataTestMethod><DataRow(2)><DataRow(3)><DataRow(4)>
    Public Sub ShortNormalitySamplesKeepMethodSpecificGatesAndExplicitAdUnavailability(n As Integer)
        Dim original = Sample(n), before = DirectCast(original.Clone(), Double())
        Dim result = AssumptionReportPolicy.Build(New AssumptionReportInput({original}, {"Name"}), New AssumptionReportOptions(AssumptionReportKind.Normality))
        Assert.IsTrue(result.Success)
        Assert.AreEqual(1, result.Tables.Count)
        Dim model = result.Tables(0).ToLegacyTable().ToOutputModel()
        AssertCurrentNormalityLayout(model)
        Dim eligible As New NormalityReportEligibility(n)
        Assert.AreEqual(n = 4, eligible.Shapiro)
        Assert.IsFalse(eligible.DAgostino)
        Assert.IsFalse(eligible.AndersonDarling)
        If n = 4 Then
            'Independent base R4.5.1 AS R94 result for the exact compiled Sample(4) bytes.
            Assert.AreEqual(0.93376028679276979R, CDbl(model.Values(2, 1)), 1.0E-12R)
            Assert.AreEqual(0.61667181470112487R, CDbl(model.Values(3, 1)), 1.0E-12R)
            Dim errorText As String = Nothing
            Dim core = Global.BESHStatNG.Core.assumptions.ShapiroWilk(DirectCast(original.Clone(), Double()), errorText)
            Assert.AreEqual(core.TestStatistics1, CDbl(model.Values(2, 1)), 1.0E-12R)
            Assert.AreEqual(core.Pvalue, CDbl(model.Values(3, 1)), 1.0E-12R)
        Else
            For Each row In {1, 2, 3}
                Assert.AreEqual("Unavailable: Shapiro–Wilk requires 4 to 4,999 observations.", model.Values(row, 1))
            Next
            Assert.IsTrue(result.Validation.Issues.Any(Function(issue) issue.Code = "NORMALITY_SW_NOT_APPLICABLE"))
        End If
        For Each row In {4, 5, 6}
            Assert.AreEqual("NA n<9", model.Values(row, 1))
        Next
        For Each row In {7, 8, 9}
            Assert.AreEqual("Unavailable: fitted-normal AD requires 8 <= n <= 8192.", model.Values(row, 1))
        Next
        Assert.IsTrue(result.Validation.Issues.Any(Function(issue) issue.Code = "NORMALITY_DA_NOT_APPLICABLE"))
        Assert.IsTrue(result.Validation.Issues.Any(Function(issue) issue.Code = "NORMALITY_AD_NOT_APPLICABLE"))
        CollectionAssert.AreEqual(before, original)
    End Sub

    'Independent Decimal80/120 central-moment transforms and base R4.5.1 references
    'use the actual compiled Sample(n) IEEE bytes, not a current-result snapshot.
    'The accepted DA six-policy correction supplies finite K2/direct chi-square2 SF.
    'These exact tails are below half the smallest positive binary64 number.
    <DataTestMethod>
    <DataRow(5000, 4257.490055442392R, 55.56297604016830R)>
    <DataRow(5001, 4258.249043508704R, 55.57347779392791R)>
    Public Sub LargeNormalityReportsKeepCorrectedDaAndCertifiedAdWithoutInventingTailP(n As Integer, expectedDa As Double, expectedAd As Double)
        Dim original = Sample(n), before = DirectCast(original.Clone(), Double())
        Dim eligible As New NormalityReportEligibility(n)
        Assert.IsFalse(eligible.Shapiro)
        Assert.IsTrue(eligible.DAgostino)
        Assert.IsTrue(eligible.AndersonDarling)
        Dim daInput = DirectCast(original.Clone(), Double())
        Dim da = Global.BESHStatNG.Core.assumptions.DAgostino(daInput, "")
        Assert.IsNotNull(da)
        Assert.AreEqual(expectedDa, da.TestStatistics1, 1.0E-8R)
        Assert.AreEqual(0L, BitConverter.DoubleToInt64Bits(da.Pvalue))
        CollectionAssert.AreEqual(before, daInput)
        Dim result = AssumptionReportPolicy.Build(New AssumptionReportInput({original}, {"Name"}), New AssumptionReportOptions(AssumptionReportKind.Normality))
        Assert.IsTrue(result.Success)
        result.ThrowIfFailed()
        Assert.AreEqual(1, result.Tables.Count)
        Assert.IsFalse(result.Validation.Issues.Any(Function(issue) issue.Code = "ASSUMPTION_CORE_FAILURE" OrElse issue.Code = "NORMALITY_DA_NUMERICAL_UNAVAILABLE"))
        Dim model = result.Tables(0).ToLegacyTable().ToOutputModel()
        AssertCurrentNormalityLayout(model)
        For Each row In {1, 2, 3}
            Assert.AreEqual("Unavailable: Shapiro–Wilk requires 4 to 4,999 observations.", model.Values(row, 1))
        Next
        Assert.IsTrue(result.Validation.Issues.Any(Function(issue) issue.Code = "NORMALITY_SW_NOT_APPLICABLE"))
        Assert.IsInstanceOfType(model.Values(5, 1), GetType(Double))
        Assert.IsInstanceOfType(model.Values(6, 1), GetType(Double))
        Assert.AreEqual(expectedDa, CDbl(model.Values(5, 1)), 1.0E-8R)
        Assert.AreEqual(0L, BitConverter.DoubleToInt64Bits(CDbl(model.Values(6, 1))))
        Assert.IsInstanceOfType(model.Values(8, 1), GetType(Double))
        Assert.AreEqual(expectedAd, CDbl(model.Values(8, 1)), (1.0R + expectedAd) / 1.0E10R)
        For Each row In {7, 9}
            Assert.IsInstanceOfType(model.Values(row, 1), GetType(String))
            StringAssert.StartsWith(CStr(model.Values(row, 1)), "Beyond the approximate 0.005 critical value")
            StringAssert.Contains(CStr(model.Values(row, 1)), "no p-value or decision is inferred")
        Next
        Assert.IsTrue(result.Validation.Issues.Any(Function(issue) issue.Code = "NORMALITY_AD_CALIBRATION_UNAVAILABLE"))
        CollectionAssert.AreEqual(before, original)
    End Sub
End Class
