Option Explicit On
Option Strict On
Imports System
Imports System.Globalization
Imports System.Linq
Imports System.Reflection
Imports System.Security.Cryptography
Imports System.Text
Imports System.Xml.Linq
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.WorksheetFunctions
Imports ExcelDna.Integration
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class HistogramUdfOptionTests
    Private Shared Function Sample() As Object(,)
        Dim values As Double() = {0, 1, 2, 3, 4, 5, 6, 7, 12, 15, 20, 28}
        Dim data(values.Length - 1, 0) As Object
        For row = 0 To values.Length - 1 : data(row, 0) = values(row) : Next
        Return data
    End Function
    Private Shared Function CellIdentity(value As Object) As String
        If value Is Nothing Then Return "null"
        If TypeOf value Is Double Then Return "Double:" & BitConverter.DoubleToInt64Bits(CDbl(value)).ToString(CultureInfo.InvariantCulture)
        Return value.GetType().FullName & ":" & Convert.ToString(value, CultureInfo.InvariantCulture)
    End Function
    Private Shared Function TableHash(table As Object(,)) As String
        Dim serialized = String.Join(vbLf, table.Cast(Of Object)().Select(AddressOf CellIdentity))
        Using hash = SHA256.Create()
            Return String.Concat(hash.ComputeHash(Encoding.UTF8.GetBytes(serialized)).Select(Function(value) value.ToString("x2", CultureInfo.InvariantCulture)))
        End Using
    End Function

    'Frozen from authenticated main capture before histogram source changes.
    <DataTestMethod>
    <DataRow("Sturges", 4, "a841e54d7a068f405530ab3e7b7f3c1591f12a31a96dbb3656884101db10f1a8", "539be109469cd2be6d03c8a571b32e6a8906dbd6942bc33e9ac2713fd70510a4")>
    <DataRow("Doane", 7, "22e6e4936c4c01cbe547665625076d69b53f928f3c83eac6e49d6ad2954ce823", "63cae3677f4448b84e860a50fbd65ac2f8566f36d9831e3c7b1c6051c98cf588")>
    <DataRow("Scott", 3, "b08401b1f1e2fc5956038c7354a7c2a9c450382ec17c1a8650f14a9a5e711d5d", "22e94bef10b00a153d3a2829e12215567489c24a5b702ebcec09250a6a1ca4c5")>
    <DataRow("Freedman-Diaconis", 4, "a841e54d7a068f405530ab3e7b7f3c1591f12a31a96dbb3656884101db10f1a8", "539be109469cd2be6d03c8a571b32e6a8906dbd6942bc33e9ac2713fd70510a4")>
    Public Sub OmittedAndTruePreserveFrozenMainCellBitsTypesAndShape(rule As String, binRows As Integer, binsHash As String, curveHash As String)
        Dim oldBins As Func(Of Object, Object, Object) = AddressOf PlotDataUDFs.HIST_BINS
        Dim oldNormal As Func(Of Object, Object, Object) = AddressOf PlotDataUDFs.HIST_NORMAL
        For Each missing In New Object() {Nothing, ExcelMissing.Value, ExcelEmpty.Value, True}
            Dim bins = DirectCast(PlotDataUDFs.HIST_BINS(Sample(), rule, missing), Object(,))
            Dim normal = DirectCast(PlotDataUDFs.HIST_NORMAL(Sample(), rule, missing), Object(,))
            Assert.AreEqual(binRows, bins.GetLength(0)) : Assert.AreEqual(3, bins.GetLength(1))
            Assert.AreEqual(101, normal.GetLength(0)) : Assert.AreEqual(3, normal.GetLength(1))
            Assert.AreEqual(binsHash, TableHash(bins)) : Assert.AreEqual(curveHash, TableHash(normal))
        Next
        Assert.AreEqual(binsHash, TableHash(DirectCast(oldBins(Sample(), rule), Object(,))))
        Assert.AreEqual(curveHash, TableHash(DirectCast(oldNormal(Sample(), rule), Object(,))))
        If rule = "Sturges" Then
            Assert.AreEqual(binsHash, TableHash(DirectCast(PlotDataUDFs.HIST_BINS(Sample()), Object(,))))
            Assert.AreEqual(curveHash, TableHash(DirectCast(PlotDataUDFs.HIST_NORMAL(Sample()), Object(,))))
        End If
    End Sub

    <TestMethod>
    Public Sub BooleanLikeOptionsValidateExistingTokenFormsWithoutChangingSharedParser()
        Dim trueBins = DirectCast(PlotDataUDFs.HIST_BINS(Sample(), "Sturges", True), Object(,))
        Dim falseBins = DirectCast(PlotDataUDFs.HIST_BINS(Sample(), "Sturges", False), Object(,))
        For Each token In New Object() {True, 1, 1.0R, "TRUE", " t ", "YeS", "y", "1"}
            CollectionAssert.AreEqual(trueBins, DirectCast(PlotDataUDFs.HIST_BINS(Sample(), "Sturges", token), Object(,)))
        Next
        For Each token In New Object() {False, 0, 0.0R, "FALSE", " f ", "No", "n", "0"}
            CollectionAssert.AreEqual(falseBins, DirectCast(PlotDataUDFs.HIST_BINS(Sample(), "Sturges", token), Object(,)))
        Next
        For Each token In New Object() {"", " ", "banana", "off", "0.0", 2, -1, Double.NaN, Double.PositiveInfinity, ExcelError.ExcelErrorNA, New Object(), New Object(,) {{False}}}
            Assert.AreEqual(ExcelError.ExcelErrorValue, PlotDataUDFs.HIST_BINS(Sample(), "Sturges", token))
            Assert.AreEqual(ExcelError.ExcelErrorValue, PlotDataUDFs.HIST_NORMAL(Sample(), "Sturges", token))
        Next
    End Sub

    <DataTestMethod> <DataRow("Sturges")> <DataRow("Doane")> <DataRow("Scott")> <DataRow("Freedman-Diaconis")>
    Public Sub RawActualUdfsConsumeAuthoritativePartitionsForEachAdmittedColumn(rule As String)
        Dim input As Object(,) = {{"A", "B"}, {7.0R, 17.0R}, {0.0R, 10.0R}, {6.0R, 16.0R}, {1.0R, 11.0R}, {5.0R, 15.0R}, {2.0R, 12.0R}, {4.0R, 14.0R}, {3.0R, 13.0R}, {Nothing, 18.0R}}
        Dim before = DirectCast(input.Clone(), Object(,)), groups As Double()() = Nothing, names As String() = Nothing
        Assert.IsTrue(UdfDataImport.TryGetGroupedNumericColumns(input, groups, names))
        Dim normalized = UdfDataImport.GetHistogramBinRule(rule)
        Dim bins = DirectCast(PlotDataUDFs.HIST_BINS(input, rule, False), Object(,))
        Dim normal = DirectCast(PlotDataUDFs.HIST_NORMAL(input, rule, False), Object(,))
        CollectionAssert.AreEqual(PlotDataUDFsReports38.StackHomogeneousTablesPrepared(PlotDataUDFsReports38.BuildHistogramPartsPrepared(groups, names, normalized, False)), bins)
        CollectionAssert.AreEqual(PlotDataUDFsReports38.StackHomogeneousTablesPrepared(PlotDataUDFsReports38.BuildHistogramNormalPartsPrepared(groups, names, normalized, False)), normal)
        Assert.AreEqual(201, normal.GetLength(0))
        For Each name In names
            Assert.AreEqual(100, Enumerable.Range(1, normal.GetLength(0) - 1).Count(Function(row) CStr(normal(row, 0)) = name))
        Next
        CollectionAssert.AreEqual(before, input)
        DunnettInputFollowupTests.Capture("histogram-udf-" & rule.Replace("-", ""),
            New XElement("histogram-udf", New XAttribute("rule", rule), New XAttribute("pretty", False),
                New XElement("bins", New XAttribute("rows", bins.GetLength(0)), bins.Cast(Of Object)().Select(Function(value) New XElement("cell", CellIdentity(value)))),
                New XElement("normal", New XAttribute("rows", normal.GetLength(0)), normal.Cast(Of Object)().Select(Function(value) New XElement("cell", CellIdentity(value))))))
    End Sub

    <TestMethod>
    Public Sub RawOneBinAndUndefinedCurveKeepIndependentUdfErrorSemantics()
        Dim two As Object(,) = {{2.0R}, {5.0R}}
        Dim bins = DirectCast(PlotDataUDFs.HIST_BINS(two, "Scott", False), Object(,))
        Assert.AreEqual(2, bins.GetLength(0)) : Assert.AreEqual(2, bins(1, 2))
        Dim curve = DirectCast(PlotDataUDFs.HIST_NORMAL(two, "Scott", False), Object(,))
        Assert.AreEqual(101, curve.GetLength(0))
        Dim constant As Object(,) = {{4.0R}, {4.0R}, {4.0R}}
        Assert.IsInstanceOfType(PlotDataUDFs.HIST_BINS(constant, "Freedman-Diaconis", False), GetType(Object(,)))
        Assert.AreEqual(ExcelError.ExcelErrorValue, PlotDataUDFs.HIST_NORMAL(constant, "Freedman-Diaconis", False))
        Assert.AreEqual(ExcelError.ExcelErrorNum, PlotDataUDFs.HIST_NORMAL(New Object(,) {{4.0R}}, "Sturges", False))
        For Each usePretty In {True, False}
            CollectionAssert.AreEqual(DirectCast(PlotDataUDFs.HIST_BINS(Sample(), "Sturges", usePretty), Object(,)), DirectCast(PlotDataUDFs.HIST_BINS(Sample(), "unknown legacy rule", usePretty), Object(,)))
        Next
    End Sub

    <DataTestMethod> <DataRow("en-US")> <DataRow("sk-SK")>
    Public Sub RawAndDefaultUdfCellsRemainNumericAcrossCultures(culture As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            For Each rule In {"Sturges", "Doane", "Scott", "Freedman-Diaconis"}
                CollectionAssert.AreEqual(DirectCast(PlotDataUDFs.HIST_BINS(Sample(), rule), Object(,)), DirectCast(PlotDataUDFs.HIST_BINS(Sample(), rule, True), Object(,)))
                CollectionAssert.AreEqual(DirectCast(PlotDataUDFs.HIST_NORMAL(Sample(), rule), Object(,)), DirectCast(PlotDataUDFs.HIST_NORMAL(Sample(), rule, True), Object(,)))
                Dim bins = DirectCast(PlotDataUDFs.HIST_BINS(Sample(), rule, " n "), Object(,))
                Dim normal = DirectCast(PlotDataUDFs.HIST_NORMAL(Sample(), rule, 0.0R), Object(,))
                For row = 1 To bins.GetLength(0) - 1
                    Assert.AreEqual(GetType(Double), bins(row, 1).GetType())
                    Assert.AreEqual(GetType(Integer), bins(row, 2).GetType())
                Next
                For row = 1 To normal.GetLength(0) - 1
                    Assert.AreEqual(GetType(Double), normal(row, 1).GetType())
                    Assert.AreEqual(GetType(Double), normal(row, 2).GetType())
                Next
            Next
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <TestMethod>
    Public Sub CompiledExportsHaveOneExcelNameAndRetainTwoArgumentClrDelegates()
        Dim exported = GetType(PlotDataUDFs).Assembly.GetTypes().SelectMany(Function(owner) owner.GetMethods(BindingFlags.Public Or BindingFlags.Static Or BindingFlags.DeclaredOnly)).
            Where(Function(method) method.IsDefined(GetType(ExcelFunctionAttribute), False)).ToArray()
        Assert.AreEqual(274, exported.Length)
        For Each name In {"HIST_BINS", "HIST_NORMAL"}
            Dim candidates = GetType(PlotDataUDFs).GetMethods(BindingFlags.Public Or BindingFlags.Static).Where(Function(method) method.Name = name).ToArray()
            Assert.AreEqual(2, candidates.Length)
            Dim published = candidates.Single(Function(method) method.IsDefined(GetType(ExcelFunctionAttribute), False))
            Dim attribute = DirectCast(published.GetCustomAttributes(GetType(ExcelFunctionAttribute), False)(0), ExcelFunctionAttribute)
            Assert.AreEqual("BESH.PLOT." & name, attribute.Name)
            Assert.AreEqual(1, exported.Count(Function(method) DirectCast(method.GetCustomAttributes(GetType(ExcelFunctionAttribute), False)(0), ExcelFunctionAttribute).Name = attribute.Name))
            Dim arguments = published.GetParameters()
            Assert.AreEqual(3, arguments.Length) : Assert.AreEqual("data", arguments(0).Name) : Assert.AreEqual("binRule", arguments(1).Name)
            Assert.AreEqual("prettyBreaks", arguments(2).Name) : Assert.IsTrue(arguments(1).IsOptional) : Assert.IsTrue(arguments(2).IsOptional)
            Assert.IsNull(arguments(2).DefaultValue)
            Dim old = candidates.Single(Function(method) method.GetParameters().Length = 2)
            Assert.IsFalse(old.IsDefined(GetType(ExcelFunctionAttribute), False))
            CollectionAssert.AreEqual(New Type() {GetType(Object), GetType(Object)}, old.GetParameters().Select(Function(argument) argument.ParameterType).ToArray())
        Next
    End Sub
End Class
