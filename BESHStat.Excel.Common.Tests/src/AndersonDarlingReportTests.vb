Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class AndersonDarlingReportTests
    'Independent base R4.5.1 and Decimal120 fixtures are authenticated in the
    'batch reference dossier. These expected values are not computed by Core.
    Public Shared Function Ordinary() As Double()
        Return New Double() {-1.2, -0.7, -0.3, 0, 0.15, 0.32, 0.5, 0.9, 1.1, 1.3, -0.1, 0.22, 0.45, -0.55, 0.78, 1.05, -0.95, 0.6, -0.4, 0.12}
    End Function

    Public Shared Function Tied() As Double()
        Return New Double() {1, 1, 2, 2, 3, 3, 4, 4}
    End Function

    Public Shared Function OutsideCalibration() As Double()
        Return New Double() {0, 0, 0, 0, 0, 0, 0, 100}
    End Function

    Private Shared Function Options(ks As Boolean, Optional descriptive As Boolean = False, Optional box As Boolean = False) As AssumptionReportOptions
        If ks Then Return New AssumptionReportOptions(AssumptionReportKind.Normality,
            New KolmogorovSmirnovNormalityOptions(KolmogorovSmirnovNormalityMode.FixedNormal, 0, 1), descriptive, box, 0.05)
        Return New AssumptionReportOptions(AssumptionReportKind.Normality, descriptive:=descriptive, boxSummary:=box)
    End Function

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualReportRestoresIndependentApproximationAndRetainsNonAdBits(ks As Boolean)
        Dim original = Ordinary(), bits = original.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray()
        Dim result = AssumptionReportPolicy.Build(New AssumptionReportInput({original}, {"sample"}), Options(ks))
        Assert.IsTrue(result.Success)
        Dim model = result.Tables(0).ToLegacyTable().ToOutputModel()
        Assert.AreEqual(10, model.RowCount) : Assert.AreEqual(2, model.ColumnCount)
        Assert.AreEqual("Adjusted AD statistic", model.Values(8, 0))
        Assert.AreEqual("Approximate upper-tail p-value", model.Values(9, 0))
        Assert.IsInstanceOfType(model.Values(8, 1), GetType(Double))
        Assert.IsInstanceOfType(model.Values(9, 1), GetType(Double))
        Assert.AreEqual(4593941669734681404L, BitConverter.DoubleToInt64Bits(CDbl(model.Values(8, 1))), "Ordinary certified statistic bits must remain unchanged.")
        Assert.AreEqual(0.9809940431783810R, CDbl(model.Values(9, 1)), 5.0E-15R)
        'Actual pre-edit shipping capture: no Shapiro or D'Agostino cell change.
        Dim rows As Integer() = {2, 3, 5, 6}
        Dim expected As Long() = {4606997631293782416L, 4606527333402799333L, 4604235547658404340L, 4604609296467749405L}
        For i = 0 To rows.Length - 1
            Assert.AreEqual(expected(i), BitConverter.DoubleToInt64Bits(CDbl(model.Values(rows(i), 1))))
        Next
        CollectionAssert.AreEqual(New Integer() {3, 6, 9}, model.PvalueCells.Select(Function(cell) cell.BodyRow).ToArray())
        Assert.IsTrue(model.PvalueCells.All(Function(cell) cell.BodyColumn = 2))
        Assert.IsFalse(result.Validation.Issues.Any(Function(issue) issue.Code.StartsWith("NORMALITY_AD_", StringComparison.Ordinal)))
        CollectionAssert.AreEqual(bits, original.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray())
        If ks Then Assert.AreEqual(1, result.KolmogorovSmirnov.Count)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub MixedGroupsKeepQualifiedNumericPAndSeparateCalibrationFailure(ks As Boolean)
        Dim originals As Double()() = {Ordinary(), Tied(), OutsideCalibration()}
        Dim sources = Enumerable.Range(0, originals.Length).SelectMany(Function(group)
            Return Enumerable.Range(0, originals(group).Length).Select(Function(row)
                Return New UnivariateObservationSource(group, row, row + 2, group + 1, 101 + 2 * row, group + 4, "selected-book", "selected-sheet", "Data", "D101:F139")
            End Function)
        End Function).ToArray()
        Dim input As New AssumptionReportInput(originals, {"same", "same", "tail"}, sources)
        Dim result = AssumptionReportPolicy.Build(input, Options(ks))
        Assert.IsTrue(result.Success)
        Dim model = result.Tables(0).ToLegacyTable().ToOutputModel()
        Assert.AreEqual(10, model.RowCount) : Assert.AreEqual(4, model.ColumnCount)
        Assert.AreEqual(String.Empty, model.Values(7, 1))
        Assert.IsInstanceOfType(model.Values(9, 2), GetType(Double))
        Assert.AreEqual(0.3777598505628037R, CDbl(model.Values(9, 2)), 2.0E-12R)
        Assert.IsFalse(String.IsNullOrWhiteSpace(CStr(model.Values(7, 2))), "Tie warning must be a visible cell, not only an internal issue.")
        Assert.IsTrue(result.Validation.Issues.Any(Function(issue) issue.Code = "NORMALITY_AD_TIES" AndAlso issue.FieldPath.Contains("groups[1]")))
        Assert.IsInstanceOfType(model.Values(8, 3), GetType(Double))
        Assert.AreEqual(2.71219767015809R, CDbl(model.Values(8, 3)), 1.0E-12R)
        Assert.IsInstanceOfType(model.Values(9, 3), GetType(String))
        Assert.IsFalse(String.IsNullOrWhiteSpace(CStr(model.Values(7, 3))))
        Assert.IsTrue(result.Validation.Issues.Any(Function(issue) issue.Code = "NORMALITY_AD_CALIBRATION_UNAVAILABLE" AndAlso issue.FieldPath.Contains("groups[2]")))
        CollectionAssert.AreEqual(sources.Select(Function(source) source.WorksheetRow).ToArray(), input.Sources.Select(Function(source) source.WorksheetRow).ToArray())
        For group = 0 To originals.Length - 1
            CollectionAssert.AreEqual(originals(group).Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray(), input.Groups(group).Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray())
        Next
        CollectionAssert.AreEqual(New Integer() {3, 6, 9, 3, 6, 9, 3, 6, 9}, model.PvalueCells.Select(Function(cell) cell.BodyRow).ToArray())
        If ks Then
            Assert.AreEqual(3, result.KolmogorovSmirnov.Count)
            For group = 0 To 2
                CollectionAssert.AreEqual(originals(group), result.KolmogorovSmirnov(group).Statistic.OriginalValues)
            Next
        End If
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub UnsupportedSampleAndExistingGroupFailureDoNotBecomeFalseAdDecisions(ks As Boolean)
        Dim input As New AssumptionReportInput({Ordinary(), New Double() {1, 2, 3, 4, 5, 6, 7}}, {"valid", "short"})
        Dim result = AssumptionReportPolicy.Build(input, Options(ks))
        Assert.IsTrue(result.Success)
        Dim table = result.Tables(0).ToArtifact(0).Model
        Assert.IsInstanceOfType(table.Values(9, 1), GetType(Double))
        Assert.IsInstanceOfType(table.Values(8, 2), GetType(String))
        Assert.IsInstanceOfType(table.Values(9, 2), GetType(String))
        Assert.IsTrue(result.Validation.Issues.Any(Function(issue) issue.Code = "NORMALITY_AD_NOT_APPLICABLE"))
        If ks Then
            Dim mixed = AssumptionReportPolicy.Build(New AssumptionReportInput({New Double() {4, 4, 4, 4, 4, 4, 4, 4}, Ordinary()}, {"constant", "valid"}), Options(True))
            Assert.IsTrue(mixed.Success)
            Assert.IsTrue(mixed.Validation.Issues.Any(Function(issue) issue.Code = "NORMALITY_SW_UNAVAILABLE"))
            Assert.IsTrue(mixed.Validation.Issues.Any(Function(issue) issue.Code = "NORMALITY_AD_STATISTIC_UNAVAILABLE"))
            Assert.IsInstanceOfType(mixed.Tables(0).ToArtifact(0).Model.Values(9, 2), GetType(Double))
        End If
        Dim cancelled = AssumptionReportPolicy.Build(input, Options(ks), New CancellationToken(True))
        Assert.AreEqual(0, cancelled.Tables.Count)
        Assert.IsTrue(cancelled.Validation.Issues.Any(Function(issue) issue.Code = "ASSUMPTION_CANCELLED"))
    End Sub

    <DataTestMethod><DataRow(False, False)><DataRow(True, False)><DataRow(False, True)><DataRow(True, True)>
    Public Sub SupplementsAndStageOrderUseExistingPipeline(descriptive As Boolean, box As Boolean)
        Dim result = AssumptionReportPolicy.Build(New AssumptionReportInput({Ordinary(), Tied()}, {"ordinary", "tied"}), Options(False, descriptive, box))
        Assert.IsTrue(result.Success)
        Assert.AreEqual(1 + If(descriptive, 1, 0), result.Tables.Count)
        Assert.AreEqual(1 + If(descriptive, 1, 0) + If(box, 1, 0), result.Stages.Count)
        If box Then Assert.AreEqual(AssumptionOutputStage.WindowsBoxSummaryAndChart, result.Stages.Last())
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub UdfProjectionKeepsNumericScalarAndVisibleQualificationInSameSpill(tied As Boolean)
        Dim values = If(tied, AndersonDarlingReportTests.Tied(), Ordinary()), projection = AssumptionsUDFsReports.PrepareAndersonDarling(values)
        Assert.AreEqual(UdfReportFault.None, projection.Fault)
        Assert.AreEqual(UdfReportPreparation.Raw, projection.Preparation)
        Dim model = projection.ToOutputModel()
        Assert.AreEqual(3, model.RowCount) : Assert.AreEqual(2, model.ColumnCount)
        Assert.AreEqual("Adjusted AD statistic", model.Values(1, 0))
        StringAssert.StartsWith(CStr(model.Values(2, 0)), "Approximate upper-tail p-value")
        Assert.AreEqual(tied, CStr(model.Values(2, 0)).Length > "Approximate upper-tail p-value".Length)
        Assert.IsInstanceOfType(model.Values(2, 1), GetType(Double))
        Assert.AreEqual(If(tied, 0.3777598505628037R, 0.9809940431783810R), CDbl(model.Values(2, 1)), 2.0E-12R)
        Assert.AreEqual(1, model.PvalueCells.Count)
        Assert.AreEqual(2, model.PvalueCells(0).BodyRow) : Assert.AreEqual(2, model.PvalueCells(0).BodyColumn)
    End Sub

    <TestMethod>
    Public Sub UdfPartialCalibrationFailureAndInvalidStatisticStayDistinct()
        Dim partialProjection = AssumptionsUDFsReports.PrepareAndersonDarling(OutsideCalibration())
        Assert.AreEqual(UdfReportFault.None, partialProjection.Fault)
        Assert.IsInstanceOfType(partialProjection.ToOutputModel().Values(1, 1), GetType(Double))
        Assert.IsInstanceOfType(partialProjection.ToOutputModel().Values(2, 1), GetType(String))
        For Each values In {New Double() {4, 4, 4, 4, 4, 4, 4, 4}, New Double() {1, 2, 3, 4, 5, 6, 7}, New Double() {1, 2, 3, 4, 5, 6, 7, Double.PositiveInfinity}}
            Assert.AreEqual(UdfReportFault.InvalidNumber, AssumptionsUDFsReports.PrepareAndersonDarling(values).Fault)
        Next
    End Sub

    'Literal binary64 observations from the existing frozen heavy_cauchy20 reference.
    Public Shared Function DistinctBeyondCalibration() As Double()
        Return New Double() {-12.706204736174696R, -4.1652997700904164R, -2.4142135623730949R, -1.6318516871287894R,
            -1.1708495661125393R, -0.85408068546346638R, -0.612800788139932R, -0.41421356237309503R,
            -0.24007875908011606R, -0.078701706824618509R, 0.078701706824618509R, 0.24007875908011589R,
            0.41421356237309503R, 0.61280078813993211R, 0.85408068546346638R, 1.1708495661125393R,
            1.6318516871287887R, 2.4142135623730949R, 4.16529977009042R, 12.706204736174696R}
    End Function

    <DataTestMethod>
    <DataRow(-1, 0)><DataRow(1, 0)><DataRow(0, 1999)><DataRow(0, 9999)>
    Public Sub MixedGroupsShowCriticalValueStatusAndTieWarningsInEveryNormalityMode(mode As Integer, replicates As Integer)
        Dim groups As Double()() = {Ordinary(), Tied(), OutsideCalibration(), DistinctBeyondCalibration(), New Double() {1, 2, 3, 4, 5, 6, 7}}
        Dim before = groups.Select(Function(values) values.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray()).ToArray()
        Dim sources = groups.SelectMany(Function(values, group)
            Return Enumerable.Range(0, values.Length).Select(Function(row)
                Return New UnivariateObservationSource(group, row, row + 2, group + 1, 101 + 3 * row, group + 4, "chosen-book", "chosen-sheet", "Data", "D101:H158")
            End Function)
        End Function).ToArray()
        Dim input As New AssumptionReportInput(groups, {"ordinary", "tied", "tail ties", "tail distinct", "short"}, sources)
        Dim ksOptions As KolmogorovSmirnovNormalityOptions = Nothing
        If mode >= 0 Then ksOptions = New KolmogorovSmirnovNormalityOptions(CType(mode, KolmogorovSmirnovNormalityMode), 0, 1, If(replicates = 0, 9999, replicates))
        Dim result = AssumptionReportPolicy.Build(input, New AssumptionReportOptions(AssumptionReportKind.Normality, ksOptions, False, False, 0.05))
        Assert.IsTrue(result.Success)
        Dim model = result.Tables(0).ToLegacyTable().ToOutputModel()
        Assert.AreEqual(10, model.RowCount) : Assert.AreEqual(6, model.ColumnCount)
        Assert.AreEqual(4593941669734681404L, BitConverter.DoubleToInt64Bits(CDbl(model.Values(8, 1))))
        Assert.AreEqual(0.980994043178381R, CDbl(model.Values(9, 1)), 5.0E-15R)
        Assert.AreEqual(0.3777598505628037R, CDbl(model.Values(9, 2)), 5.0E-15R)
        Dim unaffectedRows = New Integer() {2, 3, 5, 6}, unaffectedBits = New Long() {4606997631293782416L, 4606527333402799333L, 4604235547658404340L, 4604609296467749405L}
        For i = 0 To unaffectedRows.Length - 1
            Assert.AreEqual(unaffectedBits(i), BitConverter.DoubleToInt64Bits(CDbl(model.Values(unaffectedRows(i), 1))))
        Next
        For Each column In {3, 4}
            Assert.IsInstanceOfType(model.Values(8, column), GetType(Double))
            Assert.IsInstanceOfType(model.Values(9, column), GetType(String))
            StringAssert.StartsWith(CStr(model.Values(7, column)), "Beyond the approximate 0.005 critical value")
            Assert.AreEqual(model.Values(7, column), model.Values(9, column), "The existing heading and unavailable-p cell carry the Core information.")
        Next
        Assert.AreEqual(4613289745008356959L, BitConverter.DoubleToInt64Bits(CDbl(model.Values(8, 3))))
        Assert.AreEqual(4610595180572905008L, BitConverter.DoubleToInt64Bits(CDbl(model.Values(8, 4))))
        StringAssert.Contains(CStr(model.Values(9, 3)), "continuous fitted-normal reference")
        StringAssert.Contains(CStr(model.Values(9, 3)), "rounding or discreteness")
        Assert.IsFalse(CStr(model.Values(9, 4)).Contains("Ties retained"))
        Assert.IsFalse(CStr(model.Values(9, 5)).Contains("Beyond the approximate"))
        Dim tieIssues = result.Validation.Issues.Where(Function(issue) issue.Code = "NORMALITY_AD_TIES").ToArray()
        Assert.AreEqual(2, tieIssues.Length)
        Assert.IsTrue(tieIssues.Any(Function(issue) issue.FieldPath.Contains("groups[1]")))
        Assert.IsTrue(tieIssues.Any(Function(issue) issue.FieldPath.Contains("groups[2]")))
        Assert.AreEqual(2, result.Validation.Issues.Where(Function(issue) issue.Code = "NORMALITY_AD_CALIBRATION_UNAVAILABLE").Count())
        Assert.AreEqual(15, model.PvalueCells.Count)
        CollectionAssert.AreEqual(sources.Select(Function(source) source.WorksheetRow).ToArray(), input.Sources.Select(Function(source) source.WorksheetRow).ToArray())
        For group = 0 To groups.Length - 1
            CollectionAssert.AreEqual(before(group), groups(group).Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray())
            CollectionAssert.AreEqual(before(group), input.Groups(group).Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray())
        Next
        Assert.AreEqual(If(mode < 0, 0, groups.Length), result.KolmogorovSmirnov.Count)
        If mode >= 0 Then
            For group = 0 To groups.Length - 1
                Dim ks = result.KolmogorovSmirnov(group)
                Assert.AreEqual(CType(mode, KolmogorovSmirnovNormalityMode), ks.Mode)
                CollectionAssert.AreEqual(groups(group), ks.Statistic.OriginalValues)
                If mode = 0 Then Assert.AreEqual(replicates, ks.Fitted.B)
            Next
        End If
    End Sub

    <DataTestMethod><DataRow(True)><DataRow(False)>
    Public Sub OutOfDomainUdfProjectionCarriesCoreInformationInExistingSpill(tied As Boolean)
        Dim sample = If(tied, OutsideCalibration(), DistinctBeyondCalibration()), projection = AssumptionsUDFsReports.PrepareAndersonDarling(sample)
        Assert.AreEqual(UdfReportFault.None, projection.Fault) : Assert.AreEqual(UdfReportPreparation.Raw, projection.Preparation)
        Dim model = projection.ToOutputModel()
        Assert.AreEqual(3, model.RowCount) : Assert.AreEqual(2, model.ColumnCount)
        Assert.AreEqual(If(tied, 4613289745008356959L, 4610595180572905008L), BitConverter.DoubleToInt64Bits(CDbl(model.Values(1, 1))))
        Assert.IsInstanceOfType(model.Values(2, 1), GetType(String))
        StringAssert.StartsWith(CStr(model.Values(2, 1)), "Beyond the approximate 0.005 critical value")
        StringAssert.Contains(CStr(model.Values(2, 1)), "no p-value or decision is inferred")
        Assert.AreEqual(tied, CStr(model.Values(2, 1)).Contains("Ties retained"))
        Assert.AreEqual(1, model.PvalueCells.Count)
        Assert.AreEqual(2, model.PvalueCells(0).BodyRow) : Assert.AreEqual(2, model.PvalueCells(0).BodyColumn)
    End Sub
End Class
