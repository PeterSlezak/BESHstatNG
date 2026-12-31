Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ConstantAssumptionReportTests
    <DataTestMethod>
    <DataRow(0, False)> <DataRow(0, True)>
    <DataRow(1, False)> <DataRow(1, True)>
    <DataRow(2, False)> <DataRow(2, True)>
    Public Sub ConstantGroupsRetainOtherGroupsAndIndependentKs(mode As Integer, descriptive As Boolean)
        For Each n In {1, 2, 3, 4, 9, 12}
            For Each constant In {0.0R, 7.0R, -7.0R}
                For position = 0 To 2
                    Dim groups As Double()() = {Ordinary(), Ordinary(), Ordinary()}
                    groups(position) = Enumerable.Repeat(constant, n).ToArray()
                    Dim names = {"first", "middle", "last"}, input As New AssumptionReportInput(groups, names)
                    Dim options = If(mode = 0, New AssumptionReportOptions(AssumptionReportKind.Normality, descriptive:=descriptive),
                        New AssumptionReportOptions(AssumptionReportKind.Normality,
                            New KolmogorovSmirnovNormalityOptions(If(mode = 1, KolmogorovSmirnovNormalityMode.FixedNormal, KolmogorovSmirnovNormalityMode.FittedNormalMonteCarlo), 2, 2, 1999, 2731263UI), descriptive, False, 0.05R))
                    Dim result = AssumptionReportPolicy.Build(input, options)
                    Assert.IsTrue(result.Success, String.Join(";", result.Validation.Issues.Select(Function(i) i.Code)))
                    Dim table = result.Tables(0).ToLegacyTable().ToOutputModel()
                    Assert.AreEqual(16, table.RowCount) : Assert.AreEqual(4, table.ColumnCount)
                    For g = 0 To 2
                        Assert.AreEqual(names(g), CStr(table.Values(0, g + 1)))
                        If g = position Then
                            Assert.IsInstanceOfType(table.Values(3, g + 1), GetType(String))
                            Assert.IsInstanceOfType(table.Values(6, g + 1), GetType(String))
                            Assert.IsInstanceOfType(table.Values(9, g + 1), GetType(String))
                            Dim sf = If(n < 5, "Unavailable: requires 5 ≤ n ≤ 5000.", "Unavailable: all admitted observations are equal.")
                            Dim cvm = If(n < 8, "Unavailable: requires n ≥ 8.", "Unavailable: all admitted observations are equal.")
                            Assert.AreEqual(sf, table.Values(12, g + 1))
                            Assert.AreEqual(cvm, table.Values(15, g + 1))
                        Else
                            Assert.IsInstanceOfType(table.Values(3, g + 1), GetType(Double))
                            Assert.IsInstanceOfType(table.Values(6, g + 1), GetType(Double))
                            Assert.IsInstanceOfType(table.Values(12, g + 1), GetType(Double))
                            Assert.IsInstanceOfType(table.Values(15, g + 1), GetType(Double))
                        End If
                        CollectionAssert.AreEqual(groups(g), input.Groups(g))
                    Next
                    If n >= 4 Then Assert.IsTrue(result.Validation.Issues.Any(Function(i) i.Code = "NORMALITY_SW_UNAVAILABLE"))
                    Assert.IsFalse(result.Validation.HasErrors)
                    If mode > 0 Then
                        Assert.AreEqual(3, result.KolmogorovSmirnov.Count)
                        Assert.AreEqual(mode = 1, result.KolmogorovSmirnov(position).PValue.HasValue)
                        Assert.IsTrue(result.KolmogorovSmirnov((position + 1) Mod 3).PValue.HasValue)
                    End If
                    If descriptive Then
                        Dim summary = result.Tables.Last().ToLegacyTable().ToOutputModel()
                        Assert.AreEqual(constant, CDbl(summary.Values(3, position + 1)))
                    End If
                Next
            Next
        Next
    End Sub

    Public Shared Function Ordinary() As Double()
        Return New Double() {-1.2, -0.7, -0.3, 0, 0.15, 0.32, 0.5, 0.9, 1.1, 1.3, -0.1, 0.22}
    End Function

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub OutlierSupplementRetainsConstantDescriptivesWithoutGrubbsInference(descriptive As Boolean)
        Dim result = AssumptionReportPolicy.Build(New AssumptionReportInput({New Double() {7, 7, 7, 7}, Ordinary()}, {"constant", "ordinary"}),
            New AssumptionReportOptions(AssumptionReportKind.Outliers, outlierMethod:=AssumptionOutlierMethod.Grubbs, descriptive:=descriptive))
        Assert.IsTrue(result.Success)
        Assert.IsFalse(result.GrubbsResults(0).Result.StatisticAvailable)
        Assert.AreEqual(If(descriptive, 2, 1), result.Tables.Count)
    End Sub

    <TestMethod>
    Public Sub ConstantUdfFaultsRetainExistingContract()
        Dim x = Enumerable.Repeat(7.0R, 12).ToArray()
        Assert.AreEqual(UdfReportFault.InvalidNumber, AssumptionsUDFsReports.PrepareShapiroWilk(x).Fault)
        Assert.AreEqual(UdfReportFault.InvalidNumber, AssumptionsUDFsReports.PrepareDAgostino(x).Fault)
        Assert.AreEqual(UdfReportFault.InvalidNumber, AssumptionsUDFsReports.PrepareAndersonDarling(x).Fault)
    End Sub
End Class
