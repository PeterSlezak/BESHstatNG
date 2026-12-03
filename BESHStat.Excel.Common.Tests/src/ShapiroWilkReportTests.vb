Option Explicit On
Option Strict On
Imports System
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ShapiroWilkReportTests
    Public Shared Function RetainedSample() As Double()
        Return File.ReadAllLines(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "ShapiroWilk", "retained-4999.csv")).Skip(1).
            Select(Function(line)
                       Dim fields = line.Split(","c), value = Double.Parse(fields(1), CultureInfo.InvariantCulture)
                       Dim bytes = Enumerable.Range(0, 8).Select(Function(i) Convert.ToByte(fields(2).Substring(2 * i, 2), 16)).ToArray()
                       Assert.AreEqual(BitConverter.DoubleToInt64Bits(BitConverter.ToDouble(bytes, 0)), BitConverter.DoubleToInt64Bits(value))
                       Return value
                   End Function).ToArray()
    End Function

    Public Shared Sub PositiveReference(p As Double)
        Assert.IsTrue(p > 0.0R)
        Assert.AreEqual(Math.Log(9.6406770638211072E-37R), Math.Log(p), 0.0000000002R)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub NormalityAndDescriptiveStoreTinyNumericP(ks As Boolean)
        Dim input As New AssumptionReportInput({RetainedSample()}, {"retained"})
        Dim options = If(ks, New AssumptionReportOptions(AssumptionReportKind.Normality,
            New KolmogorovSmirnovNormalityOptions(KolmogorovSmirnovNormalityMode.FixedNormal, 275, 160), True, False, 0.05R),
            New AssumptionReportOptions(AssumptionReportKind.Normality, descriptive:=True))
        Dim result = AssumptionReportPolicy.Build(input, options)
        Assert.IsTrue(result.Success)
        Dim model = result.Tables(0).ToLegacyTable().ToOutputModel()
        Assert.IsInstanceOfType(model.Values(3, 1), GetType(Double))
        PositiveReference(CDbl(model.Values(3, 1)))
        AssertDescriptiveTail(result.Tables.Last().ToLegacyTable().ToOutputModel())
        Dim ds As New DescriptiveStat(RetainedSample())
        ds.compute()
        PositiveReference(CDbl(ds.wrapSelf(True)(16, 1)))
        Assert.IsTrue(model.PvalueCells.Any(Function(cell) cell.BodyRow = 3 AndAlso cell.BodyColumn = 2))
    End Sub

    Public Shared Sub AssertDescriptiveTail(model As ResultTableOutputModel)
        Dim row = Enumerable.Range(0, model.RowCount).Single(Function(i) String.Equals(TryCast(model.Values(i, 0), String), "Two-sided p-value", StringComparison.Ordinal))
        Assert.IsInstanceOfType(model.Values(row, 1), GetType(Double))
        PositiveReference(CDbl(model.Values(row, 1)))
    End Sub

    <TestMethod>
    Public Sub TypedUdfProjectionRetainsUnroundedTinyNumericProbability()
        Dim model = AssumptionsUDFsReports.PrepareShapiroWilk(RetainedSample()).ToOutputModel()
        Assert.AreEqual(3, model.RowCount) : Assert.AreEqual(2, model.ColumnCount)
        Assert.IsInstanceOfType(model.Values(2, 1), GetType(Double))
        PositiveReference(CDbl(model.Values(2, 1)))
    End Sub
End Class
