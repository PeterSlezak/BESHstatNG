Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.CausalInference
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Core.distributions
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Core.regression

Imports System
Imports System.Collections.Concurrent
Imports System.Collections.Generic
Imports System.Linq
Imports System.Reflection
Imports System.Reflection.Emit
Imports System.Globalization
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.WorksheetFunctions
Imports ExcelDna.Integration
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class UdfPreparationAdapterTests
    Private Shared ReadOnly Opcodes As Dictionary(Of Short, OpCode) = GetType(OpCodes).GetFields(BindingFlags.Public Or BindingFlags.Static).
        Where(Function(field) field.FieldType Is GetType(OpCode)).Select(Function(field) DirectCast(field.GetValue(Nothing), OpCode)).ToDictionary(Function(code) code.Value)

    <TestMethod>
    Public Sub BartlettSpillUsesRetainedGroupsForDegreesOfFreedom()
        Dim raw As Object(,) = {{"A", "B", "Ignored", "C"}, {1.0R, 1.0R, Nothing, 3.0R},
                                {2.0R, 2.0R, Nothing, 5.0R}, {4.0R, 5.0R, Nothing, 8.0R}}
        Dim spill = DirectCast(AssumptionsUDFs.BARTLETT(raw), Object(,))
        Assert.AreEqual(4, spill.GetLength(0))
        Assert.AreEqual("K-squared", spill(1, 0))
        Assert.AreEqual("df", spill(2, 0))
        Assert.AreEqual(2.0R, spill(2, 1))
        Assert.AreEqual("P-value", spill(3, 0))
        Dim shortGroup As Object(,) = {{1.0R, 2.0R}, {Nothing, 3.0R}}
        Assert.AreEqual(ExcelError.ExcelErrorNum, AssumptionsUDFs.BARTLETT(shortGroup))
    End Sub

    <DataTestMethod>
    <DataRow("BESHStatNG.WorksheetFunctions.ExcelArgNumeric", "GetOptionalBool", "BESHStatNG.Excel.Common.UdfScalarChoice")>
    <DataRow("BESHStatNG.WorksheetFunctions.ExcelArgNumeric", "TryGetBinary01", "BESHStatNG.Excel.Common.UdfScalarChoice")>
    <DataRow("BESHStatNG.UdfDataImport", "HasNumericColumnHeader", "BESHStatNG.Excel.Common.UdfRangePreparation")>
    <DataRow("BESHStatNG.UdfDataImport", "TryExtractNumericGroupsFromMatrix", "BESHStatNG.Excel.Common.UdfNumericImportPreparation")>
    <DataRow("BESHStatNG.UdfLinearAlgebra", "TryInvertMatrix", "BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.AssumptionsUDFs", "BuildTwoValueTable", "BESHStatNG.Excel.Common.UdfSpillPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.PropensityScoreUDFs", "BuildFitOptions", "BESHStatNG.Excel.Common.UdfPsmPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.GEEUDFs", "AverageGeeFittedDesignRowForLsmProfile", "BESHStatNG.Core.WorksheetCompatibility.UdfProfilePreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.MixedModelUDFs", "AverageFittedDesignRowForLsmProfile", "BESHStatNG.Core.WorksheetCompatibility.UdfProfilePreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.RegressionFormulaUDFs", "FORMULA_VALIDATE", "BESHStatNG.Excel.Common.UdfExtendedModelPreparation")>
    <DataRow("BESHStatNG.UdfOutputTables", "PrepareWrappedResultTableForUdf", "BESHStatNG.Excel.Common.UdfSpillLayout")>
    <DataRow("BESHStatNG.UdfDataImport", "TryGetGroupedCompleteMatrix", "BESHStatNG.Excel.Common.UdfNumericImportPreparation")>
    <DataRow("BESHStatNG.UdfDataImport", "TryGetNestedThreeColumnData", "BESHStatNG.Excel.Common.UdfNumericImportPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.GEEUDFs", "ApplyGeeLsmEstimateAtProfile", "BESHStatNG.Excel.Common.UdfModelProfilePreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.MixedModelUDFs", "ApplyMmrmLsmEstimateAtProfile", "BESHStatNG.Excel.Common.UdfModelProfilePreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.PlotDataUDFs", "BuildCalibrationPointsTable", "BESHStatNG.Excel.Common.PlotDataUDFsReports")>
    <DataRow("BESHStatNG.WorksheetFunctions.PlotDataUDFs", "BuildRocPointsTable", "BESHStatNG.Excel.Common.PlotDataUDFsReports")>
    <DataRow("BESHStatNG.WorksheetFunctions.PlotDataUDFs", "BuildRocStatsTable", "BESHStatNG.Excel.Common.PlotDataUDFsReports")>
    <DataRow("BESHStatNG.WorksheetFunctions.AssumptionsUDFs", "TryParseLeveneCenter", "BESHStatNG.Excel.Common.AssumptionsUDFsOptions")>
    <DataRow("BESHStatNG.WorksheetFunctions.AssumptionsUDFs", "TryParseSymmetryMethod", "BESHStatNG.Excel.Common.AssumptionsUDFsOptions")>
    <DataRow("BESHStatNG.WorksheetFunctions.DistributionUDFs", "PRTRNG", "BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.DistributionUDFs", "PRTRNG_TAIL", "BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.DistributionUDFs", "F_PDF", "BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.ParametricUDFs", "ANOVA2_NESTED", "BESHStatNG.Excel.Common.UdfSpillPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.ParametricUDFs", "ResolveNames", "BESHStatNG.Excel.Common.UdfNamePreparation")>
    <DataRow("BESHStatNG.UdfDataImport", "GetVariableNames", "BESHStatNG.Excel.Common.UdfNamePreparation")>
    Public Sub CompiledShippingAdapterCallsItsPortablePreparation(owner As String, member As String, portableOwner As String)
        Dim assembly As Assembly = GetType(UdfLinearAlgebra).Assembly
        Dim type As Type = assembly.GetType(owner, True)
        Dim method As MethodInfo = type.GetMethod(member, BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Static)
        Assert.IsNotNull(method)
        Assert.IsTrue(Calls(method).Any(Function(target) target.DeclaringType.FullName = portableOwner), owner & "." & member)
    End Sub

    Private Shared Iterator Function Calls(method As MethodBase) As IEnumerable(Of MethodBase)
        Dim bytes As Byte() = method.GetMethodBody().GetILAsByteArray()
        Dim i As Integer = 0
        While i < bytes.Length
            Dim key As Short = CShort(bytes(i))
            i += 1
            If key = &HFE Then
                key = CShort(-512 Or CInt(bytes(i)))
                i += 1
            End If
            Dim code As OpCode = Opcodes(key)
            Dim size As Integer
            Select Case code.OperandType
                Case OperandType.InlineNone : size = 0
                Case OperandType.ShortInlineBrTarget, OperandType.ShortInlineI, OperandType.ShortInlineVar : size = 1
                Case OperandType.InlineVar : size = 2
                Case OperandType.InlineI8, OperandType.InlineR : size = 8
                Case OperandType.InlineSwitch : size = 4 + 4 * BitConverter.ToInt32(bytes, i)
                Case Else : size = 4
            End Select
            If code.OperandType = OperandType.InlineMethod Then
                Yield method.Module.ResolveMethod(BitConverter.ToInt32(bytes, i), method.DeclaringType.GetGenericArguments(), If(method.IsGenericMethod, method.GetGenericArguments(), Nothing))
            End If
            i += size
        End While
    End Function

    <TestMethod>
    Public Sub ShippingSentinelAdapterPreservesNumericAndBooleanDistinctions()
        Assert.IsTrue(ExcelArgNumeric.GetOptionalBool(ExcelMissing.Value, True))
        Assert.IsFalse(ExcelArgNumeric.GetOptionalBool(ExcelEmpty.Value, False))
        Assert.IsFalse(ExcelArgNumeric.TryGetDouble(True).HasValue)
        Assert.IsFalse(ExcelArgNumeric.TryGetDouble("1").HasValue)
        Dim result As Integer
        For Each rejected As Object In New Object() {0.75R, -1.0R, 2.0R, Double.MaxValue, Double.NaN, Double.PositiveInfinity, Double.NegativeInfinity,
                                                     Nothing, ExcelMissing.Value, ExcelEmpty.Value, ExcelError.ExcelErrorNA, "1"}
            Assert.IsFalse(ExcelArgNumeric.TryGetBinary01(rejected, result))
            Assert.AreEqual(-1, result)
        Next
        Assert.IsTrue(ExcelArgNumeric.TryGetBinary01(0.0R, result))
        Assert.AreEqual(0, result)
        Assert.IsTrue(ExcelArgNumeric.TryGetBinary01(1.0R, result))
        Assert.AreEqual(1, result)
        Assert.IsTrue(ExcelArgNumeric.TryGetBinary01(True, result))
        Assert.AreEqual(1, result)
        Assert.IsTrue(ExcelArgNumeric.TryGetBinary01(False, result))
        Assert.AreEqual(0, result)
    End Sub

    Private Delegate Function LeveneParser(argument As Object, ByRef useMedian As Boolean, ByRef title As String) As Boolean
    Private Delegate Function SymmetryParser(argument As Object, ByRef method As String, ByRef title As String) As Boolean

    Private NotInheritable Class ParserState
        Public UseMedian As Boolean = True
        Public Title As String = "before title"
        Public Method As String = "before method"
    End Class

    Private NotInheritable Class ConversionProbe
        Private ReadOnly _read As Func(Of String)
        Public Sub New(read As Func(Of String))
            _read = read
        End Sub
        Public Overrides Function ToString() As String
            Return _read()
        End Function
    End Class

    Private Shared Function ShippingParser(Of T As Class)(name As String) As T
        Dim owner = GetType(UdfLinearAlgebra).Assembly.GetType("BESHStatNG.WorksheetFunctions.AssumptionsUDFs", True)
        Dim method = owner.GetMethod(name, BindingFlags.NonPublic Or BindingFlags.Static)
        Return DirectCast(DirectCast([Delegate].CreateDelegate(GetType(T), method), Object), T)
    End Function

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub ShippingLeveneOrdinaryAliasesAndSentinelsKeepOriginalOutputs(cultureName As String)
        Dim prior = CultureInfo.CurrentCulture, priorUi = CultureInfo.CurrentUICulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(cultureName)
            CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo(cultureName)
            Dim parse = ShippingParser(Of LeveneParser)("TryParseLeveneCenter")
            For Each value As Object In New Object() {Nothing, " ", "MEAN", "LEVENE", "CLASSICAL", "mean", ExcelMissing.Value, ExcelEmpty.Value}
                Dim state As New ParserState
                Assert.IsTrue(parse(value, state.UseMedian, state.Title), Convert.ToString(value))
                Assert.IsFalse(state.UseMedian)
                Assert.AreEqual("Levene Test", state.Title)
            Next
            For Each value As String In {"MEDIAN", "BF", "Brown-Forsythe", "BROWNFORSYTHE"}
                Dim state As New ParserState
                Assert.IsTrue(parse(value, state.UseMedian, state.Title), value)
                Assert.IsTrue(state.UseMedian)
                Assert.AreEqual("Brown-Forsythe Test", state.Title)
            Next
            For Each value As Object In New Object() {"unknown", ExcelError.ExcelErrorNA}
                Dim state As New ParserState
                Assert.IsFalse(parse(value, state.UseMedian, state.Title))
                Assert.IsFalse(state.UseMedian)
                Assert.AreEqual("Levene Test", state.Title)
            Next
        Finally
            CultureInfo.CurrentCulture = prior : CultureInfo.CurrentUICulture = priorUi
        End Try
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub ShippingLeveneResetsBeforeThrowingConversionAndKeepsItsMutations(cultureName As String)
        CheckLeveneConversion(cultureName, True, False)
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub ShippingLeveneInvalidConversionKeepsCallbackByRefMutations(cultureName As String)
        CheckLeveneConversion(cultureName, False, False)
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub ShippingLeveneAcceptedConversionOverwritesCallbackValuesInOriginalOrder(cultureName As String)
        CheckLeveneConversion(cultureName, False, True)
    End Sub

    Private Shared Sub CheckLeveneConversion(cultureName As String, throws As Boolean, accepted As Boolean)
        Dim prior = CultureInfo.CurrentCulture, priorUi = CultureInfo.CurrentUICulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(cultureName)
            CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo(cultureName)
            Dim parse = ShippingParser(Of LeveneParser)("TryParseLeveneCenter")
            Dim state As New ParserState
            Dim seenMedian As Boolean = True, seenTitle As String = Nothing, calls As Integer = 0
            Dim input As New ConversionProbe(Function()
                                                 calls += 1
                                                 seenMedian = state.UseMedian : seenTitle = state.Title
                                                 state.UseMedian = True : state.Title = "callback title"
                                                 If throws Then Throw New InvalidOperationException("conversion stopped")
                                                 Return If(accepted, "MEDIAN", "unknown")
                                             End Function)
            If throws Then
                Dim ex = Assert.ThrowsException(Of InvalidOperationException)(Sub() parse(input, state.UseMedian, state.Title))
                Assert.AreEqual("conversion stopped", ex.Message)
            Else
                Assert.AreEqual(accepted, parse(input, state.UseMedian, state.Title))
            End If
            Assert.AreEqual(1, calls)
            Assert.IsFalse(seenMedian, "useMedian must be reset before ToString")
            Assert.AreEqual("Levene Test", seenTitle, "title must be reset before ToString")
            Assert.IsTrue(state.UseMedian)
            Assert.AreEqual(If(accepted, "Brown-Forsythe Test", "callback title"), state.Title)
        Finally
            CultureInfo.CurrentCulture = prior : CultureInfo.CurrentUICulture = priorUi
        End Try
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub ShippingSymmetryAliasesAndInvalidInputKeepOriginalByRefRules(cultureName As String)
        Dim prior = CultureInfo.CurrentCulture, priorUi = CultureInfo.CurrentUICulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(cultureName)
            CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo(cultureName)
            Dim parse = ShippingParser(Of SymmetryParser)("TryParseSymmetryMethod")
            For Each value As Object In New Object() {Nothing, " ", "MGG", "MIAO", ExcelMissing.Value}
                Dim state As New ParserState
                Assert.IsTrue(parse(value, state.Method, state.Title))
                Assert.AreEqual("Miao-Gel-Gastwirth", state.Method)
                Assert.AreEqual("Miao-Gel-Gastwirth Symmetry Test", state.Title)
            Next
            For Each value As String In {"CM", "CABILIO", "MASARO"}
                Dim state As New ParserState
                Assert.IsTrue(parse(value, state.Method, state.Title))
                Assert.AreEqual("Cabilio-Masaro", state.Method)
                Assert.AreEqual("Cabilio-Masaro Symmetry Test", state.Title)
            Next
            For Each value As Object In New Object() {"unknown", "MIAO-GEL-GASTWIRTH", "CABILIO-MASARO", ExcelError.ExcelErrorNA}
                Dim state As New ParserState
                Assert.IsFalse(parse(value, state.Method, state.Title))
                Assert.AreEqual("before method", state.Method) : Assert.AreEqual("before title", state.Title)
            Next
        Finally
            CultureInfo.CurrentCulture = prior : CultureInfo.CurrentUICulture = priorUi
        End Try
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub ShippingSymmetryThrowingConversionDoesNotInitializeOutputs(cultureName As String)
        CheckSymmetryConversion(cultureName, True)
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub ShippingSymmetryInvalidConversionKeepsItsMutatedOutputs(cultureName As String)
        CheckSymmetryConversion(cultureName, False)
    End Sub

    Private Shared Sub CheckSymmetryConversion(cultureName As String, throws As Boolean)
        Dim prior = CultureInfo.CurrentCulture, priorUi = CultureInfo.CurrentUICulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(cultureName)
            CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo(cultureName)
            Dim parse = ShippingParser(Of SymmetryParser)("TryParseSymmetryMethod")
            Dim state As New ParserState
            Dim seenMethod As String = Nothing, seenTitle As String = Nothing, calls As Integer = 0
            Dim input As New ConversionProbe(Function()
                                                 calls += 1 : seenMethod = state.Method : seenTitle = state.Title
                                                 state.Method = "callback method" : state.Title = "callback title"
                                                 If throws Then Throw New InvalidOperationException("conversion stopped")
                                                 Return "unknown"
                                             End Function)
            If throws Then
                Dim ex = Assert.ThrowsException(Of InvalidOperationException)(Sub() parse(input, state.Method, state.Title))
                Assert.AreEqual("conversion stopped", ex.Message)
            Else
                Assert.IsFalse(parse(input, state.Method, state.Title))
            End If
            Assert.AreEqual(1, calls)
            Assert.AreEqual("before method", seenMethod) : Assert.AreEqual("before title", seenTitle)
            Assert.AreEqual("callback method", state.Method) : Assert.AreEqual("callback title", state.Title)
        Finally
            CultureInfo.CurrentCulture = prior : CultureInfo.CurrentUICulture = priorUi
        End Try
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub ShippingGroupedAndNestedImportsUseNativePoliciesWithPortablePreparation(cultureName As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(cultureName)
            Dim owner = GetType(UdfLinearAlgebra).Assembly.GetType("BESHStatNG.UdfDataImport", True)
            Dim grouped = owner.GetMethod("TryGetGroupedCompleteMatrix", BindingFlags.NonPublic Or BindingFlags.Static)
            Dim args As Object() = {New Object(,) {{"X"}, {1.0R}, {Double.NaN}, {2.0R}}, New Object(,) {{"G"}, {" a "}, {"bad"}, {"A"}}, Nothing, Nothing}
            Assert.IsTrue(DirectCast(grouped.Invoke(Nothing, args), Boolean))
            Dim matrices = DirectCast(args(2), List(Of Double(,)))
            CollectionAssert.AreEqual(New String() {"a"}, DirectCast(args(3), List(Of String)).ToArray())
            Assert.AreEqual(2, matrices(0).GetLength(0))
            Dim nested = owner.GetMethod("TryGetNestedThreeColumnData", BindingFlags.NonPublic Or BindingFlags.Static)
            args = {New Object(,) {{"G", "S", "Y"}, {"A", "a", 2.0R}, {"B", "b", ExcelError.ExcelErrorNA}, {"C", "c", Double.NaN}}, Nothing, Nothing}
            Assert.IsTrue(DirectCast(nested.Invoke(Nothing, args), Boolean))
            Dim data = DirectCast(args(1), Object(,))
            Assert.AreEqual(1, data.GetLength(0))
            Assert.AreEqual(2.0R, DirectCast(data(0, 2), Double))
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub ShippingCalibrationReportKeepsRawNonfiniteAndLegacyNumericErrorCoercion(cultureName As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(cultureName)
            Dim owner = GetType(UdfLinearAlgebra).Assembly.GetType("BESHStatNG.WorksheetFunctions.PlotDataUDFs", True)
            Dim method = owner.GetMethod("BuildCalibrationPointsTable", BindingFlags.NonPublic Or BindingFlags.Static)
            Dim rows As New List(Of Global.BESHStatNG.Core.regression.CalibrationBinSummary) From {New Global.BESHStatNG.Core.regression.CalibrationBinSummary With {.BinIndex = 1, .N = 2.0R, .LowerCI = Double.NaN, .UpperCI = Double.PositiveInfinity}}
            Dim cells = DirectCast(method.Invoke(Nothing, New Object() {rows}), Object(,))
            Assert.IsTrue(Double.IsNaN(DirectCast(cells(1, 4), Double)))
            Assert.IsTrue(Double.IsPositiveInfinity(DirectCast(cells(1, 5), Double)))
            Assert.AreEqual(CDbl(ExcelError.ExcelErrorNA), DirectCast(cells(1, 6), Double))
            Assert.IsTrue(Double.IsPositiveInfinity(DirectCast(cells(1, 7), Double)))
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <TestMethod>
    Public Sub ShippingReportMaterializerRetainsNativeSourceCellsAndErrorCategory()
        Dim native As ExcelError = ExcelError.ExcelErrorNA
        Dim projection As New UdfReportProjection(New ResultTableOutputModel(New Object(,) {{New UdfSourceCellReference(0), UdfReportProjection.SafeNumber(Double.NaN)}}))
        Dim result As Object(,) = DirectCast(UdfOutputTables.MaterializePortableReport(projection, {native}), Object(,))
        Assert.AreEqual(native, DirectCast(result(0, 0), ExcelError))
        Assert.AreEqual(ExcelError.ExcelErrorNum, DirectCast(result(0, 1), ExcelError))
        Assert.AreEqual(1, result.GetLength(0))
        Assert.AreEqual(2, result.GetLength(1))
    End Sub

    <TestMethod>
    Public Sub ExistingCacheHelperRetainsDictionaryComparerAndMissingLookupBehavior()
        Dim cache As New ConcurrentDictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
        cache.TryAdd("pca:sample", "model")
        Dim result As String = "previous"
        Assert.IsTrue(UdfCacheHelpers.TryGetCachedHandle(" PCA:SAMPLE ", cache, result))
        Assert.AreEqual("model", result)
        Assert.IsFalse(UdfCacheHelpers.TryGetCachedHandle(ExcelMissing.Value, cache, result))
        Assert.IsNull(result)
        Assert.AreEqual(1, cache.Count)
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub ShippingMmrmDescriptionDelegatesToPortablePolicyWithNativeDto(cultureName As String)
        Dim original = CultureInfo.CurrentCulture
        Dim originalUi = CultureInfo.CurrentUICulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(cultureName)
            CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo(cultureName)
            Dim assembly = GetType(UdfLinearAlgebra).Assembly
            Dim owner = assembly.GetType("BESHStatNG.WorksheetFunctions.MixedModelUDFs", True)
            Dim method = owner.GetMethod("FormatMmrmAtProfileDescription", BindingFlags.NonPublic Or BindingFlags.Static)
            Dim nativeType = assembly.GetType("BESHStatNG.WorksheetFunctions.MixedModelUDFs+MmrmLsmEstimateAtProfile", True)
            Dim profile = Activator.CreateInstance(nativeType)
            nativeType.GetProperty("VisitSpecified").SetValue(profile, True)
            nativeType.GetProperty("VisitValue").SetValue(profile, 1.23456789R)
            Assert.AreEqual("visit=1.23457", method.Invoke(Nothing, New Object() {profile}))
            Assert.IsTrue(Calls(method).Any(Function(target) target.DeclaringType.FullName = "BESHStatNG.Excel.Common.UdfModelProfilePreparation" AndAlso target.Name = "FormatMmrmAtProfileDescription"))
        Finally
            CultureInfo.CurrentCulture = original
            CultureInfo.CurrentUICulture = originalUi
        End Try
    End Sub

    <TestMethod>
    Public Sub RegistrationMetadataMatchesAuthorizedWindowsWorksheetContracts()
        AuthorizedWindowsWorksheetContracts.AssertRegistration(GetType(UdfLinearAlgebra).Assembly)
    End Sub

    <DataTestMethod>
    <DataRow("BESHStatNG.WorksheetFunctions.GLMUDFs", "GLM_REPORT_V1", "BESHStatNG.Excel.Common.PriorWeightReportTablesV1", "Build")>
    <DataRow("BESHStatNG.WorksheetFunctions.GLMUDFs", "GLM_INFERENCE_V1", "BESHStatNG.Excel.Common.PriorWeightReportTablesV1", "BuildInference")>
    <DataRow("BESHStatNG.WorksheetFunctions.GLMNbUDFs", "GLMNB_REPORT_V1", "BESHStatNG.Excel.Common.PriorWeightReportTablesV1", "Build")>
    <DataRow("BESHStatNG.WorksheetFunctions.GLMNbUDFs", "GLMNB_INFERENCE_V1", "BESHStatNG.Excel.Common.PriorWeightReportTablesV1", "BuildInference")>
    <DataRow("BESHStatNG.WorksheetFunctions.CompoundSymmetryUdfs", "MMRM_CS_INFERENCE_V1", "BESHStatNG.Excel.Common.CompoundSymmetryInputReport", "Build")>
    <DataRow("BESHStatNG.WorksheetFunctions.CoxUDFs", "COX_PRED_STRATA", "BESHStatNG.Excel.Common.CoxStratifiedPredictionReport", "Create")>
    Public Sub AddedWorksheetExportsReachApprovedPortableReports(owner As String, member As String, portableOwner As String, portableMember As String)
        Dim method = GetType(UdfLinearAlgebra).Assembly.GetType(owner, True).GetMethod(member, BindingFlags.Public Or BindingFlags.Static)
        Assert.IsNotNull(method)
        Assert.IsTrue(Calls(method).Any(Function(target) target.DeclaringType.FullName = portableOwner AndAlso target.Name = portableMember))
    End Sub

    Private Delegate Function BlankProjector(table As Object) As Object(,)
    Private Delegate Function StackProjector(a As Object(,), b As Object(,)) As Object(,)

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub ShippingDistributionRoutePreservesBoxedErrorsAndZeroPolicy(cultureName As String)
        Dim prior = CultureInfo.CurrentCulture, priorUi = CultureInfo.CurrentUICulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(cultureName)
            CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo(cultureName)
            For Each result As Object In {DistributionUDFs.PRTRNG(Double.NaN, 20, 5), DistributionUDFs.PRTRNG(1, 0.25, 5), DistributionUDFs.PRTRNG_TAIL(-1, 20, 5), DistributionUDFs.F_PDF(0, 1, 10), DistributionUDFs.F_PDF(0, 2, Double.NaN)}
                Assert.IsInstanceOfType(result, GetType(ExcelError))
                Assert.AreEqual(ExcelError.ExcelErrorNum, DirectCast(result, ExcelError))
            Next
            Assert.AreEqual(1.0, DirectCast(DistributionUDFs.F_PDF(-0.0, 2, Double.PositiveInfinity), Double))
            Assert.AreEqual(0.0, DirectCast(DistributionUDFs.F_PDF(0, Double.PositiveInfinity, 10), Double))
            Dim cdf = DirectCast(DistributionUDFs.PRTRNG(3.5, 20, 5), Double)
            Dim preparedTail = Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.PrepareStudentizedRangeTail(3.5, 20, 5)
            Assert.IsTrue(preparedTail.HasValue)
            Dim tailResult As Object = DistributionUDFs.PRTRNG_TAIL(3.5, 20, 5)
            Assert.IsInstanceOfType(tailResult, GetType(Double))
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(preparedTail.Value), BitConverter.DoubleToInt64Bits(DirectCast(tailResult, Double)))
            ' Independent CDF/tail computations retain the method budget; the
            ' prepared result's boxed projection above remains bit-exact.
            Assert.AreEqual(1.0R, cdf + DirectCast(tailResult, Double), 0.00000000001R)
            Assert.AreEqual(0.136502351570404009R, DirectCast(tailResult, Double), 0.136502351570404009R * 0.00000000001R)
            Dim density = Global.BESHStatNG.Core.distributions.Distributions.F_PDF(1.25, 5, 10)
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(density), BitConverter.DoubleToInt64Bits(DirectCast(DistributionUDFs.F_PDF(1.25, 5, 10), Double)))
        Finally
            CultureInfo.CurrentCulture = prior : CultureInfo.CurrentUICulture = priorUi
        End Try
    End Sub

    <TestMethod>
    Public Sub ShippingSpillRoutesRetainCellIdentityBoundsAndExcelErrors()
        Dim host = GetType(DistributionUDFs).Assembly
        Dim method = GetType(Global.BESHStatNG.Excel.Common.UdfSpillPreparation).GetMethod("NormalizeBlanks", BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Static, Nothing, {GetType(Object)}, Nothing)
        Assert.IsTrue(Calls(host.GetType("BESHStatNG.UdfOutputTables", True).GetMethod("PrepareExistingObjectTableForUdf", BindingFlags.NonPublic Or BindingFlags.Static)).Any(Function(target) target.DeclaringType Is GetType(UdfSpillPreparation) AndAlso target.Name = "NormalizeBlanks"))
        Dim project = DirectCast([Delegate].CreateDelegate(GetType(BlankProjector), method), BlankProjector)
        Dim stackMethod = GetType(Global.BESHStatNG.Excel.Common.UdfSpillPreparation).GetMethod("StackWithBlankRow", BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Static)
        Dim stack = DirectCast([Delegate].CreateDelegate(GetType(StackProjector), stackMethod), StackProjector)
        Dim errorCell As Object = ExcelError.ExcelErrorNA, marker As New Object()
        Dim a As Object(,) = {{Nothing, errorCell, marker}}, b As Object(,) = {{DBNull.Value}}
        Dim combined = stack(a, b), prepared = project(combined)
        Assert.AreSame(a, stack(a, Nothing))
        Assert.AreSame(errorCell, prepared(0, 1)) : Assert.AreSame(marker, prepared(0, 2))
        Assert.AreEqual(String.Empty, prepared(0, 0)) : Assert.AreEqual(String.Empty, prepared(1, 2))
        Assert.AreEqual(String.Empty, prepared(2, 0))
        Assert.IsNull(combined(1, 2)) : Assert.AreSame(DBNull.Value, combined(2, 0))
        Dim shifted = DirectCast(Array.CreateInstance(GetType(Object), {1, 1}, {1, 1}), Object(,))
        Assert.ThrowsException(Of IndexOutOfRangeException)(Sub() project(shifted))
        Assert.ThrowsException(Of IndexOutOfRangeException)(Sub() stack(shifted, b))
    End Sub

    Private Delegate Function NamesParser(argument As Object, expectedCount As Integer) As String()
    Private Delegate Function NameResolver(explicitNames As Object, detected As String(), expectedCount As Integer, prefix As String) As String()
    Private Shared Function ShippingNameParser() As NamesParser
        Dim method = GetType(ParametricUDFs).Assembly.GetType("BESHStatNG.UdfDataImport").GetMethod("GetVariableNames", BindingFlags.NonPublic Or BindingFlags.Static)
        Return DirectCast([Delegate].CreateDelegate(GetType(NamesParser), method), NamesParser)
    End Function
    Private Shared Function ShippingNameResolver() As NameResolver
        Dim method = GetType(ParametricUDFs).GetMethod("ResolveNames", BindingFlags.NonPublic Or BindingFlags.Static)
        Return DirectCast([Delegate].CreateDelegate(GetType(NameResolver), method), NameResolver)
    End Function

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub ShippingNamesKeepScalarCommaMissingAndEmptyPrecedence(cultureName As String)
        Dim prior = CultureInfo.CurrentCulture, priorUi = CultureInfo.CurrentUICulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(cultureName)
            CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo(cultureName)
            Dim parse = ShippingNameParser(), resolve = ShippingNameResolver()
            CollectionAssert.AreEqual(New String() {"a", "b"}, parse(" a,, b ", 2))
            CollectionAssert.AreEqual(New String() {"a", "X2"}, parse("a, ", 2))
            CollectionAssert.AreEqual(New String() {"X1"}, parse("a,b", 1))
            CollectionAssert.AreEqual(New String() {"X1", "X2", "X3"}, parse("a,b", 3))
            CollectionAssert.AreEqual(New String() {"X1"}, parse(String.Empty, 1))
            For Each missing As Object In New Object() {Nothing, ExcelEmpty.Value, ExcelMissing.Value}
                CollectionAssert.AreEqual(New String() {"X1", "X2"}, parse(missing, 2))
                CollectionAssert.AreEqual(New String() {"detected"}, resolve(missing, {"detected"}, 1, "Group"))
            Next
            CollectionAssert.AreEqual(New String() {"X1"}, resolve(String.Empty, {"detected"}, 1, "Group"))
            Dim detected As String() = {Nothing, " padded "}
            Dim result = resolve(Nothing, detected, 2, "Group")
            CollectionAssert.AreEqual(New String() {"Group 1", " padded "}, result)
            Assert.AreNotSame(detected, result) : Assert.IsNull(detected(0))
            CollectionAssert.AreEqual(New String() {" 1", " 2"}, resolve(Nothing, {"wrong count"}, 2, Nothing))
        Finally
            CultureInfo.CurrentCulture = prior : CultureInfo.CurrentUICulture = priorUi
        End Try
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub ShippingNamesKeepRangeBlankErrorAndConversionPolicy(cultureName As String)
        Dim prior = CultureInfo.CurrentCulture, priorUi = CultureInfo.CurrentUICulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(cultureName)
            CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo(cultureName)
            Dim parse = ShippingNameParser()
            Dim row As Object(,) = {{Nothing, "  ", DBNull.Value, ExcelError.ExcelErrorNA, " padded "}}
            CollectionAssert.AreEqual(New String() {"X1", "X2", "X3", Convert.ToString(CObj(ExcelError.ExcelErrorNA)).Trim(), "padded"}, parse(row, 5))
            Assert.IsNull(row(0, 0)) : Assert.AreEqual(" padded ", row(0, 4))
            CollectionAssert.AreEqual(New String() {"first", "X2"}, parse(New Object(,) {{" first "}, {ExcelEmpty.Value}}, 2))
            CollectionAssert.AreEqual(New String() {"X1"}, parse(New Object(,) {{1, 2}, {3, 4}}, 1))
            Dim shifted = DirectCast(Array.CreateInstance(GetType(Object), {1, 2}, {1, 1}), Object(,))
            shifted(1, 1) = " left " : shifted(1, 2) = "right"
            CollectionAssert.AreEqual(New String() {"left", "right"}, parse(shifted, 2))
            Assert.AreEqual(1, shifted.GetLowerBound(0)) : Assert.AreEqual(" left ", shifted(1, 1))
            Dim shiftedNegative = DirectCast(Array.CreateInstance(GetType(Object), {1, 2}, {-1, -1}), Object(,))
            shiftedNegative(-1, -1) = "n1" : shiftedNegative(-1, 0) = "n2"
            CollectionAssert.AreEqual(New String() {"n1", "n2"}, parse(shiftedNegative, 2))
            Dim stamp As New DateTime(2020, 1, 2, 3, 4, 5)
            CollectionAssert.AreEqual(New String() {If(cultureName = "sk-SK", "1,25", "1.25"), Convert.ToString(CObj(stamp)).Trim()}, parse(New Object(,) {{1.25, stamp}}, 2))
        Finally
            CultureInfo.CurrentCulture = prior : CultureInfo.CurrentUICulture = priorUi
        End Try
    End Sub

    <TestMethod>
    Public Sub ShippingNamesConvertLazilyInSourceOrderEvenBeforeMismatch()
        Dim parse = ShippingNameParser(), events As New List(Of String)()
        Dim input As Object(,) = {{Nothing, "before", Nothing}}
        input(0, 0) = New ConversionProbe(Function()
                                            events.Add("first") : input(0, 1) = "changed"
                                            Return " first "
                                        End Function)
        input(0, 2) = New ConversionProbe(Function()
                                            events.Add("third") : Return "third"
                                        End Function)
        CollectionAssert.AreEqual(New String() {"first", "before", "third"}, parse(input, 3))
        Assert.AreEqual("changed", input(0, 1), "Conversion mutates original outer array, while acquired snapshot is detached")
        CollectionAssert.AreEqual(New String() {"first", "third"}, events.ToArray())
        input(0, 2) = New ConversionProbe(Function()
                                            Throw New InvalidOperationException("third conversion stopped")
                                            Return "unreachable"
                                        End Function)
        Dim ex = Assert.ThrowsException(Of InvalidOperationException)(Sub() parse(input, 2))
        Assert.AreEqual("third conversion stopped", ex.Message)
        input(0, 0) = New ConversionProbe(Function() CType(Nothing, String))
        Assert.ThrowsException(Of NullReferenceException)(Sub() parse(input, 3))
    End Sub

    <TestMethod>
    Public Sub ShippingNameCountGuardsPreserveExplicitVersusMissingBehavior()
        Dim parse = ShippingNameParser(), resolve = ShippingNameResolver()
        Dim unreadable As New ConversionProbe(Function() ThrowUnexpectedNameRead())
        For Each count As Integer In {0, -1, Integer.MinValue}
            Assert.AreEqual(0, parse(unreadable, count).Length)
            Assert.AreEqual(0, resolve(unreadable, Nothing, count, "Group").Length)
        Next
        Assert.AreEqual(0, resolve(Nothing, Nothing, 0, "Group").Length)
        Assert.ThrowsException(Of OverflowException)(Sub() resolve(Nothing, Nothing, -1, "Group"))
        Assert.ThrowsException(Of OverflowException)(Sub() resolve(Nothing, Nothing, Integer.MinValue, "Group"))
    End Sub

    Private Shared Function ThrowUnexpectedNameRead() As String
        Throw New InvalidOperationException("must not read for nonpositive expected count")
    End Function

    <TestMethod>
    Public Sub InversionHostCatchRetainsFrameworkErrAndByRefContract()
        Dim regular As Double(,) = {{4.0, 1.0}, {1.0, 3.0}}
        For Each a As Double(,) In New List(Of Double(,)) From {Nothing, New Double(-1, -1) {}, New Double(1, 2) {}, regular}
            Microsoft.VisualBasic.Err.Clear()
            Microsoft.VisualBasic.Err.Number = 5
            Microsoft.VisualBasic.Err.Description = "current-seed"
            Dim inverse As Double(,) = {{42.0}}
            Dim ok As Boolean = UdfLinearAlgebra.TryInvertMatrix(a, inverse)
            Assert.AreEqual(5, Microsoft.VisualBasic.Err.Number)
            Assert.AreEqual("current-seed", Microsoft.VisualBasic.Err.Description)
            If a Is regular Then
                Assert.IsTrue(ok)
                Assert.AreEqual(3.0 / 11.0, inverse(0, 0), 0.0000000001)
                Assert.AreNotSame(a, inverse)
            Else
                Assert.IsFalse(ok)
                Assert.IsNull(inverse)
            End If
        Next
        For Each a As Double(,) In New List(Of Double(,)) From {New Double(,) {{1.0, 2.0}, {2.0, 4.0}}, New Double(,) {{1.0, 0.0}, {0.0, 0.00000000000000000001}}, DirectCast(Array.CreateInstance(GetType(Double), {2, 2}, {1, 1}), Double(,))}
            Microsoft.VisualBasic.Err.Clear()
            Microsoft.VisualBasic.Err.Number = 5
            Dim inverse As Double(,) = {{42.0}}
            Assert.IsFalse(UdfLinearAlgebra.TryInvertMatrix(a, inverse))
            Assert.IsNull(inverse)
            Assert.AreEqual(0, Microsoft.VisualBasic.Err.Number)
            Assert.AreEqual(String.Empty, Microsoft.VisualBasic.Err.Description)
            Assert.IsNull(Microsoft.VisualBasic.Err.GetException())
        Next
        Dim aliasInput As Double(,) = DirectCast(regular.Clone(), Double(,))
        Assert.IsTrue(UdfLinearAlgebra.TryInvertMatrix(aliasInput, aliasInput))
        Assert.AreEqual(3.0 / 11.0, aliasInput(0, 0), 0.0000000001)
        Assert.AreEqual(4.0, regular(0, 0))
        Try
            Throw New InvalidOperationException("current-only outer catch")
        Catch
            Dim inverse As Double(,) = Nothing
            Assert.IsNotNull(Microsoft.VisualBasic.Err.GetException())
            Assert.IsTrue(UdfLinearAlgebra.TryInvertMatrix(regular, inverse))
            Assert.IsNotNull(Microsoft.VisualBasic.Err.GetException())
            Assert.IsFalse(UdfLinearAlgebra.TryInvertMatrix(New Double(,) {{0.0}}, inverse))
            Assert.IsNull(Microsoft.VisualBasic.Err.GetException())
        End Try
        Microsoft.VisualBasic.Err.Clear()
    End Sub

    Private Delegate Function EqualVarianceParser(arg As Object, defaultEqual As Boolean) As Boolean
    Private NotInheritable Class VarianceText
        Public ReadOnly Effect As Func(Of String)
        Public Sub New(effect As Func(Of String))
            Me.Effect = effect
        End Sub
        Public Overrides Function ToString() As String
            Return Effect()
        End Function
    End Class

    <DataTestMethod> <DataRow("")> <DataRow("sk-SK")>
    Public Sub VarianceAliasesAndExceptionalConversionUseShippingBoundary(cultureName As String)
        Dim old = CultureInfo.CurrentCulture
        Dim oldUi = CultureInfo.CurrentUICulture
        Try
            CultureInfo.CurrentCulture = If(cultureName = "", CultureInfo.InvariantCulture, New CultureInfo(cultureName))
            CultureInfo.CurrentUICulture = CultureInfo.CurrentCulture
            Dim method = GetType(ParametricUDFs).GetMethod("ParseEqualVarianceMode", BindingFlags.NonPublic Or BindingFlags.Static)
            Dim parse = DirectCast([Delegate].CreateDelegate(GetType(EqualVarianceParser), method), EqualVarianceParser)
            For Each blank As Object In New Object() {Nothing, ExcelMissing.Value, ExcelEmpty.Value, DBNull.Value, "", "  "}
                Assert.IsTrue(parse(blank, True))
                Assert.IsFalse(parse(blank, False))
            Next
            For Each text As String In {"welch", "UNEQUAL", "assume unequal", "assume-unequal"}
                Assert.IsFalse(parse(text, True))
            Next
            For Each text As String In {"EQUAL", "pooled", "Student", "assume equal", "assume-equal"}
                Assert.IsTrue(parse(text, False))
            Next
            For Each value As Object In New Object() {"assume_equal", "bad", ExcelError.ExcelErrorNA}
                Assert.ThrowsException(Of ArgumentException)(Sub() parse(value, True))
            Next
            Dim calls As Integer = 0
            Assert.IsTrue(parse(New VarianceText(Function()
                                                     calls += 1
                                                     Return " pooled "
                                                 End Function), False))
            Assert.AreEqual(1, calls)
            Assert.ThrowsException(Of InvalidOperationException)(Sub() parse(New VarianceText(Function() ThrowVarianceConversion()), True))
            Assert.ThrowsException(Of NullReferenceException)(Sub() parse(New VarianceText(Function() Nothing), True))
            For Each value As String In {ChrW(0), ChrW(&HAD)}
                Dim expected = ParametricUDFsOptions.ParseEqualVarianceMode(value, False)
                Assert.AreEqual(expected, parse(value, False))
            Next
        Finally
            CultureInfo.CurrentCulture = old
            CultureInfo.CurrentUICulture = oldUi
        End Try
    End Sub

    Private Shared Function ThrowVarianceConversion() As String
        Throw New InvalidOperationException("current conversion")
    End Function

    <DataTestMethod> <DataRow("")> <DataRow("sk-SK")>
    Public Sub AnovaShippingReportsPreserveGroupedLayoutAndFaultOrdering(cultureName As String)
        Dim old = CultureInfo.CurrentCulture
        Dim oldUi = CultureInfo.CurrentUICulture
        Try
            CultureInfo.CurrentCulture = If(cultureName = "", CultureInfo.InvariantCulture, New CultureInfo(cultureName))
            CultureInfo.CurrentUICulture = CultureInfo.CurrentCulture
            Dim input As Object(,) = {{"A", "B", "C"}, {1.0, 3.0, 5.0}, {2.0, 4.0, 8.0}, {4.0, 6.0, 9.0}, {5.0, 7.0, 12.0}}
            Dim groups As Double()() = Nothing
            Dim names As String() = Nothing
            Assert.IsTrue(Global.BESHStatNG.UdfDataImport.TryGetGroupedNumericColumns(input, groups, names))
            CollectionAssert.AreEqual(New String() {"A", "B", "C"}, names)
            Dim mdl As New Global.BESHStatNG.Core.parametric.OneWayANOVA(groups, names)
            mdl.compute()
            AssertReport(UdfOutputTables.PrepareResultTableForUdf(mdl.wrapResults()(0)), DirectCast(ParametricUDFs.ANOVA1(input), Object(,)))
            Dim welch = DirectCast(ParametricUDFs.ANOVA1_WELCH(input), Object(,))
            Assert.AreEqual(2, welch.GetLength(0))
            Assert.AreEqual(5, welch.GetLength(1))
            Assert.AreEqual("Welch ANOVA", welch(1, 0))
            Assert.AreEqual(2, welch(1, 1))
            Assert.AreEqual(GetType(Integer), welch(1, 1).GetType())
            Assert.AreEqual(GetType(Double), welch(1, 2).GetType())
            Assert.AreEqual(GetType(String), welch(1, 4).GetType())
            For Each selector As String In {"", "tukey", "tukey-kramer", "TK", "gh", "games-howell", "games", "lsd", "fisher", "fisher-lsd", "bonf", "bonferroni", "all", "both"}
                Dim result = ParametricUDFs.ANOVA1_MCP(input, Nothing, selector, Nothing)
                Assert.IsInstanceOfType(result, GetType(Object(,)))
                Assert.IsTrue(DirectCast(result, Object(,)).GetLength(0) > 1)
            Next
            Assert.AreEqual(ExcelError.ExcelErrorValue, ParametricUDFs.ANOVA1_MCP(input, Nothing, "invalid"))
            Dim conversion As Integer = 0
            Dim throwing As New VarianceText(Function()
                                                 conversion += 1
                                                 Return ThrowVarianceConversion()
                                             End Function)
            Assert.AreEqual(ExcelError.ExcelErrorNum, ParametricUDFs.ANOVA1_MCP(input, Nothing, throwing, 2.0))
            Assert.AreEqual(0, conversion)
            Assert.AreEqual(ExcelError.ExcelErrorNum, ParametricUDFs.ANOVA1(New Object(,) {{1.0}, {2.0}}))
            Assert.AreEqual(ExcelError.ExcelErrorValue, ParametricUDFs.ANOVA1(Nothing))
            Dim sparse As Object(,) = {{"A", "none", "C"}, {1.0, Nothing, 3.0}, {2.0, ExcelError.ExcelErrorNA, 6.0}, {4.0, "ignored", 8.0}}
            Assert.IsTrue(Global.BESHStatNG.UdfDataImport.TryGetGroupedNumericColumns(sparse, groups, names))
            Assert.AreEqual(2, groups.Length)
            CollectionAssert.AreEqual(New Double() {1, 2, 4}, groups(0))
            CollectionAssert.AreEqual(New Double() {3, 6, 8}, groups(1))
            Dim bounded = DirectCast(Array.CreateInstance(GetType(Object), {5, 3}, {2, 4}), Object(,))
            For r As Integer = 0 To 4
                For c As Integer = 0 To 2
                    bounded(r + 2, c + 4) = input(r, c)
                Next
            Next
            AssertReport(DirectCast(ParametricUDFs.ANOVA1(input), Object(,)), DirectCast(ParametricUDFs.ANOVA1(bounded), Object(,)))
        Finally
            CultureInfo.CurrentCulture = old
            CultureInfo.CurrentUICulture = oldUi
        End Try
    End Sub

    Private Shared Sub AssertReport(expected As Object(,), actual As Object(,))
        Assert.AreEqual(expected.GetLength(0), actual.GetLength(0))
        Assert.AreEqual(expected.GetLength(1), actual.GetLength(1))
        For r As Integer = 0 To expected.GetLength(0) - 1
            For c As Integer = 0 To expected.GetLength(1) - 1
                Assert.AreEqual(expected(r, c), actual(r, c))
                If expected(r, c) IsNot Nothing Then Assert.AreEqual(expected(r, c).GetType(), actual(r, c).GetType())
            Next
        Next
    End Sub

    <DataTestMethod>
    <DataRow("")>
    <DataRow("sk-SK")>
    Public Sub NativeCellConversionKeepsSentinelsAndRealCatch(culture As String)
        Dim old As CultureInfo = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            For Each value As Object In New Object() {Nothing, ExcelEmpty.Value, ExcelMissing.Value}
                Assert.AreEqual("", ExcelArgReaders.CellToTrimmedText(value))
                Assert.IsFalse(ExcelArgNumeric.TryGetDouble(value).HasValue)
            Next
            For Each value As Object In New Object() {ExcelError.ExcelErrorNA, True, "1.5", "", DBNull.Value, New Object(,) {{1.0R}}}
                Assert.IsFalse(ExcelArgNumeric.TryGetDouble(value).HasValue)
            Next
            Assert.AreEqual("ExcelErrorNA", ExcelArgReaders.CellToTrimmedText(ExcelError.ExcelErrorNA))
            Assert.AreEqual("1.5", ExcelArgReaders.CellToTrimmedText(1.5R))
            Assert.AreEqual(1.5R, ExcelArgNumeric.TryGetDouble(1.5D).Value)
            Assert.ThrowsException(Of OverflowException)(Sub() ExcelArgReaders.CellToTrimmedText(Long.MaxValue))
            Microsoft.VisualBasic.Err().Raise(5)
        Catch ex As Exception
            Assert.AreEqual(5, Microsoft.VisualBasic.Err().Number)
            Assert.IsFalse(ExcelArgNumeric.TryGetDouble(DBNull.Value).HasValue)
            Assert.AreEqual(0, Microsoft.VisualBasic.Err().Number)
        Finally
            Microsoft.VisualBasic.Err().Clear()
            CultureInfo.CurrentCulture = old
        End Try
    End Sub

    <DataTestMethod>
    <DataRow("")>
    <DataRow("sk-SK")>
    Public Sub GroupedImportRetainsBoundsNamesAndCallerArrays(culture As String)
        Dim old As CultureInfo = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim source As Object(,) = {{" A ", "empty", " C "}, {1.0R, Nothing, 3.0R}, {2.0R, ExcelError.ExcelErrorNA, "4"}}
            Dim groups()() As Double = Nothing
            Dim names() As String = Nothing
            Assert.IsTrue(UdfDataImport.TryGetGroupedNumericColumns(source, groups, names))
            ' An empty source column prevents automatic header detection in the original policy.
            CollectionAssert.AreEqual(New String() {"Group 1", "Group 2"}, names)
            Assert.IsTrue(UdfDataImport.TryExtractNumericGroupsFromMatrix(source, 1, True, "", groups, names))
            CollectionAssert.AreEqual(New String() {"A", "C"}, names)
            CollectionAssert.AreEqual(New Double() {1.0R, 2.0R}, groups(0))
            CollectionAssert.AreEqual(New Double() {3.0R}, groups(1))
            Assert.AreEqual(" A ", source(0, 0))
            Assert.AreEqual("4", source(2, 2))
            groups(0)(0) = 99
            names(0) = "changed"
            Assert.AreEqual(1.0R, source(1, 0))
            Assert.AreEqual(" A ", source(0, 0))
            Dim bounded As Object(,) = DirectCast(Array.CreateInstance(GetType(Object), {3, 3}, {1, -1}), Object(,))
            For row As Integer = 0 To 2
                For column As Integer = 0 To 2
                    bounded(row + 1, column - 1) = source(row, column)
                Next
            Next
            Assert.IsTrue(UdfDataImport.TryGetGroupedNumericColumns(bounded, groups, names))
            Assert.AreEqual(1.0R, groups(0)(0))
            Assert.AreEqual(1, bounded.GetLowerBound(0))
            Assert.AreEqual(-1, bounded.GetLowerBound(1))
            Assert.ThrowsException(Of IndexOutOfRangeException)(Sub() UdfDataImport.TryExtractNumericGroupsFromMatrix(bounded, 1, True, "", groups, names))
            Assert.IsNull(groups)
            Assert.IsNull(names)
            Assert.IsFalse(UdfDataImport.TryGetGroupedNumericColumns(1.0R, groups, names))
            Assert.IsNull(groups)
            Assert.IsNull(names)
        Finally
            CultureInfo.CurrentCulture = old
        End Try
    End Sub

    <DataTestMethod>
    <DataRow("")>
    <DataRow("sk-SK")>
    Public Sub NativeAlphaRetainsDefaultParsePrecedenceAndByRef(culture As String)
        Dim old As CultureInfo = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim alpha As Double = 99
            Assert.IsTrue(UdfDataImport.TryParseAlpha(ExcelMissing.Value, alpha))
            Assert.AreEqual(0.05R, alpha)
            Assert.IsTrue(UdfDataImport.TryParseAlpha(" 0.1 ", alpha))
            Assert.AreEqual(0.1R, alpha)
            Assert.IsFalse(UdfDataImport.TryParseAlpha("0,1", alpha))
            Assert.AreEqual(1.0R, alpha)
            Assert.IsFalse(UdfDataImport.TryParseAlpha("bad", alpha))
            Assert.AreEqual(0.0R, alpha)
            Assert.IsFalse(UdfDataImport.TryParseAlpha(DBNull.Value, alpha))
            Assert.AreEqual(0.05R, alpha)
            Assert.IsFalse(UdfDataImport.TryParseAlpha(True, alpha))
            Assert.AreEqual(1.0R, alpha)
            Assert.IsFalse(UdfDataImport.TryParseAlpha(Double.NaN, alpha))
            Assert.IsTrue(Double.IsNaN(alpha))
        Finally
            CultureInfo.CurrentCulture = old
        End Try
    End Sub

    Private NotInheritable Class AliasBox
        Public Value As Integer = 42
    End Class

    Private NotInheritable Class AliasNumber
        Implements IConvertible
        Private ReadOnly output As AliasBox
        Private ReadOnly number As Double
        Public Sub New(target As AliasBox, input As Double)
            output = target
            number = input
        End Sub
        Public Function ToDouble(provider As IFormatProvider) As Double Implements IConvertible.ToDouble
            output.Value = 17
            Return number
        End Function
        Public Function GetTypeCode() As TypeCode Implements IConvertible.GetTypeCode
            Return TypeCode.Double
        End Function
        Public Function ToBoolean(provider As IFormatProvider) As Boolean Implements IConvertible.ToBoolean
            Throw New NotSupportedException()
        End Function
        Public Function ToByte(provider As IFormatProvider) As Byte Implements IConvertible.ToByte
            Throw New NotSupportedException()
        End Function
        Public Function ToChar(provider As IFormatProvider) As Char Implements IConvertible.ToChar
            Throw New NotSupportedException()
        End Function
        Public Function ToDateTime(provider As IFormatProvider) As DateTime Implements IConvertible.ToDateTime
            Throw New NotSupportedException()
        End Function
        Public Function ToDecimal(provider As IFormatProvider) As Decimal Implements IConvertible.ToDecimal
            Throw New NotSupportedException()
        End Function
        Public Function ToInt16(provider As IFormatProvider) As Short Implements IConvertible.ToInt16
            Throw New NotSupportedException()
        End Function
        Public Function ToInt32(provider As IFormatProvider) As Integer Implements IConvertible.ToInt32
            Throw New NotSupportedException()
        End Function
        Public Function ToInt64(provider As IFormatProvider) As Long Implements IConvertible.ToInt64
            Throw New NotSupportedException()
        End Function
        Public Function ToSByte(provider As IFormatProvider) As SByte Implements IConvertible.ToSByte
            Throw New NotSupportedException()
        End Function
        Public Function ToSingle(provider As IFormatProvider) As Single Implements IConvertible.ToSingle
            Throw New NotSupportedException()
        End Function
        Public Overloads Function ToString(provider As IFormatProvider) As String Implements IConvertible.ToString
            Throw New NotSupportedException()
        End Function
        Public Function ToUInt16(provider As IFormatProvider) As UShort Implements IConvertible.ToUInt16
            Throw New NotSupportedException()
        End Function
        Public Function ToUInt32(provider As IFormatProvider) As UInteger Implements IConvertible.ToUInt32
            Throw New NotSupportedException()
        End Function
        Public Function ToUInt64(provider As IFormatProvider) As ULong Implements IConvertible.ToUInt64
            Throw New NotSupportedException()
        End Function
        Public Function ToType(conversionType As Type, provider As IFormatProvider) As Object Implements IConvertible.ToType
            Throw New NotSupportedException()
        End Function
    End Class

    <DataTestMethod>
    <DataRow("")>
    <DataRow("sk-SK")>
    Public Sub NativeScalarPreservesAliasedConverterOutputOnFailedValidation(culture As String)
        Dim old = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim box As New AliasBox()
            Assert.IsFalse(ExcelArgNumeric.TryGetBinary01(New AliasNumber(box, 2.25R), box.Value))
            Assert.AreEqual(17, box.Value)
            box.Value = 42
            Assert.IsFalse(ExcelArgNumeric.TryGetWholeNumber(New AliasNumber(box, 2.25R), box.Value))
            Assert.AreEqual(17, box.Value)
            box.Value = 42
            Assert.IsFalse(ExcelArgNumeric.TryGetWholeNumber(New AliasNumber(box, Double.NaN), box.Value))
            Assert.AreEqual(17, box.Value)
            box.Value = 42
            Assert.IsFalse(ExcelArgNumeric.TryGetOptionalPositiveInteger(New AliasNumber(box, 2.25R), box.Value))
            Assert.AreEqual(17, box.Value)
            box.Value = 42
            Assert.IsFalse(ExcelArgNumeric.TryGetBinary01(New AliasNumber(box, Double.MaxValue), box.Value))
            Assert.AreEqual(17, box.Value)
        Finally
            CultureInfo.CurrentCulture = old
        End Try
    End Sub


    <DataTestMethod>
    <DataRow("")>
    <DataRow("sk-SK")>
    Public Sub IndependentAndPairedKeepLowerBoundsSourceRowsAndOwnership(culture As String)
        Dim old = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim x = Array.CreateInstance(GetType(Object), {4, 1}, {4, 7})
            Dim y = Array.CreateInstance(GetType(Object), {4, 1}, {9, 2})
            For row As Integer = 0 To 3
                x.SetValue(New Object() {"x", 1.0R, Nothing, 3.0R}(row), 4 + row, 7)
                y.SetValue(New Object() {"y", 10.0R, 20.0R, 30.0R}(row), 9 + row, 2)
            Next
            Dim groups()() As Double = Nothing, names() As String = Nothing
            Assert.IsTrue(UdfDataImport.TryGetIndependentNumericColumns(x, y, groups, names))
            CollectionAssert.AreEqual(New String() {"x", "y"}, names)
            CollectionAssert.AreEqual(New Double() {1.0R, 3.0R}, groups(0))
            CollectionAssert.AreEqual(New Double() {10.0R, 20.0R, 30.0R}, groups(1))
            Dim pairs As Double(,) = Nothing
            Assert.IsTrue(UdfDataImport.TryGetPairedNumericColumns(x, y, pairs, names))
            Assert.AreEqual(2, pairs.GetLength(0))
            Assert.AreEqual(1.0R, pairs(0, 0))
            Assert.AreEqual(10.0R, pairs(0, 1))
            Assert.AreEqual(3.0R, pairs(1, 0))
            Assert.AreEqual(30.0R, pairs(1, 1))
            groups(0)(0) = 99.0R
            Assert.AreEqual(1.0R, x.GetValue(5, 7))
            Assert.IsNull(x.GetValue(6, 7))
            Dim thresholds() As Double = {99.0R}
            Assert.IsFalse(ExcelArgNumeric.TryGetOptionalThresholdVector(New Object(,) {{0.1R, ExcelError.ExcelErrorNA}}, thresholds))
            Assert.IsNull(thresholds)
            Assert.IsTrue(ExcelArgNumeric.TryGetOptionalThresholdVector(New Object(,) {{Nothing, 0.2R, 0.2R, 0.1R}}, thresholds))
            CollectionAssert.AreEqual(New Double() {0.1R, 0.2R}, thresholds)
        Finally
            CultureInfo.CurrentCulture = old
        End Try
    End Sub


    <DataTestMethod>
    <DataRow("")>
    <DataRow("sk-SK")>
    Public Sub InferenceShippingFamiliesRetainErrorsShapesAndPairedRows(culture As String)
        Dim old = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim data As Object(,) = {{"A", "B", "C"}, {1.0R, 4.0R, 3.0R}, {2.0R, 3.0R, 5.0R}, {4.0R, 8.0R, 6.0R}, {3.0R, 6.0R, 9.0R}}
            Assert.IsInstanceOfType(ParametricUDFs.RMANOVA1(data, correction:="both"), GetType(Object(,)))
            Assert.AreEqual(ExcelError.ExcelErrorValue, ParametricUDFs.RMANOVA1(data, correction:="unknown"))
            Assert.IsInstanceOfType(ParametricUDFs.RMANOVA1_MCP(data, method:="all"), GetType(Object(,)))
            Assert.IsInstanceOfType(NonparametricUDFs.KW_MCP(data), GetType(Object(,)))
            Assert.IsInstanceOfType(NonparametricUDFs.FRIEDMAN_MCP(data, method:="all"), GetType(Object(,)))
            Dim x As Object(,) = {{"X"}, {1.0R}, {2.0R}, {4.0R}, {8.0R}}
            Dim y As Object(,) = {{"Y"}, {2.0R}, {4.0R}, {7.0R}, {11.0R}}
            Assert.IsInstanceOfType(ParametricUDFs.TTEST_PAIRED(x, y), GetType(Object(,)))
            Assert.IsInstanceOfType(ParametricUDFs.TTEST_UNPAIRED(x, y, outputType:="welch"), GetType(Object(,)))
            Dim ni = DirectCast(ParametricUDFs.TTEST_UNPAIRED_NI(x, y, 1.0R), Object(,))
            Assert.AreEqual(ExcelError.ExcelErrorValue, ParametricUDFs.TTEST_UNPAIRED_EQUIV(x, y, 2.0R))
            Dim eq = DirectCast(ParametricUDFs.TTEST_UNPAIRED_EQUIV(x, y, 4.0R), Object(,))
            Assert.AreEqual(23, ni.GetLength(0))
            Assert.AreEqual(26, eq.GetLength(0))
            Assert.AreEqual("One-sided p-value", ni(15, 0))
            Assert.IsInstanceOfType(NonparametricUDFs.SPEARMAN_RHO(x, y), GetType(Double))
            Assert.IsInstanceOfType(NonparametricUDFs.KENDALL_P(x, y), GetType(Double))
            Assert.AreEqual(ExcelError.ExcelErrorNum, NonparametricUDFs.KENDALL_P(New Object(,) {{1.0R}, {2.0R}, {3.0R}}, New Object(,) {{2.0R}, {4.0R}, {3.0R}}))
        Finally
            CultureInfo.CurrentCulture = old
        End Try
    End Sub

    <DataTestMethod>
    <DataRow("")>
    <DataRow("sk-SK")>
    Public Sub TrimmedShippingReadersRetainShapesNaNsOffsetsAndResets(culture As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim column As Object(,) = Nothing, name As String = Nothing
            Dim raw As Object(,) = {{" Label "}, {1.0R}, {ExcelError.ExcelErrorNA}, {Double.NaN}, {Double.PositiveInfinity}, {""}}
            Assert.IsTrue(UdfDataImport.TryGetTrimmedColumnObject(raw, column, name))
            Assert.AreEqual("Label", name)
            Assert.AreEqual(4, column.GetLength(0))
            Assert.AreEqual(ExcelError.ExcelErrorNA, column(1, 0))
            Dim values As System.Collections.Generic.List(Of Double) = Nothing
            Assert.IsTrue(UdfDataImport.TryReadNumericColumn(raw, values))
            Assert.AreEqual(4, values.Count)
            Assert.AreEqual(1.0R, values(0))
            Assert.IsTrue(Double.IsNaN(values(1)))
            Assert.IsTrue(Double.IsNaN(values(2)))
            Assert.IsTrue(Double.IsNaN(values(3)))
            Dim offsets() As Double = {99.0R}, rows As Integer = 99
            Assert.IsFalse(UdfDataImport.TryGetRequiredOffsetPredictionInputs(raw, offsets, rows))
            Assert.AreEqual(4, offsets.Length)
            Assert.AreEqual(0, rows)
            Assert.IsTrue(UdfDataImport.TryGetRequiredOffsetPredictionInputs(New Object(,) {{-2.0R}, {0.0R}}, offsets, rows))
            CollectionAssert.AreEqual(New Double() {-2.0R, 0.0R}, offsets)
            Assert.AreEqual(2, rows)
            Assert.IsFalse(UdfDataImport.TryGetRequiredOffsetPredictionInputs(ExcelMissing.Value, offsets, rows))
            Assert.IsNull(offsets)
            Assert.AreEqual(0, rows)
            Assert.IsFalse(UdfDataImport.TryGetTrimmedColumnObject(New Object(,) {{1.0R, 2.0R}}, column, name))
            Assert.IsNull(column)
            Assert.IsNull(name)
            Dim lower = DirectCast(Array.CreateInstance(GetType(Object), {3, 1}, {4, 7}), Object(,))
            lower(4, 7) = "Header" : lower(5, 7) = 2.0R : lower(6, 7) = 3.0R
            Assert.IsTrue(UdfDataImport.TryGetTrimmedColumnObject(lower, column, name))
            Assert.AreEqual("Header", name)
            Assert.AreEqual(2.0R, column(0, 0))
            Dim matrix(,) As Double = Nothing, columns As Integer = 99
            Assert.IsTrue(UdfDataImport.TryReadNumericMatrix(New Object(,) {{"A", "B"}, {1.0R, 2.0R}, {3.0R, 4.0R}, {Nothing, Nothing}}, matrix, rows, columns))
            Assert.AreEqual(2, rows) : Assert.AreEqual(2, columns)
            Assert.AreEqual(4.0R, matrix(1, 1))
            Assert.IsFalse(UdfDataImport.TryReadNumericMatrix(New Object(,) {{Nothing}}, matrix, rows, columns))
            Assert.IsNull(matrix) : Assert.AreEqual(0, rows) : Assert.AreEqual(0, columns)
            Assert.IsFalse(UdfDataImport.TryGetTrimmedColumnObject(New Object(-1, 0) {}, column, name))
            Assert.IsNull(column)
            Assert.ThrowsException(Of NullReferenceException)(Sub() UdfDataImport.TryGetTrimmedColumnObject(New Object(,) {{1.0R}}, column, name, Nothing))
            Assert.IsNull(column)
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <TestMethod>
    Public Sub AssumptionsShippingBoundariesAndSizingStayDistinct()
        Assert.AreEqual(ExcelError.ExcelErrorNum, AssumptionsUDFs.SHAPIRO_WILK(New Object(,) {{1.0R}, {2.0R}}))
        Assert.AreEqual(ExcelError.ExcelErrorNum, AssumptionsUDFs.DAGOSTINO_PEARSON(New Object(,) {{1.0R}, {2.0R}, {3.0R}}))
        Assert.AreEqual(ExcelError.ExcelErrorNum, AssumptionsUDFs.GRUBBS(New Object(,) {{1.0R}, {2.0R}}))
        Assert.AreEqual(ExcelError.ExcelErrorNum, AssumptionsUDFs.ROSNER(New Object(,) {{1.0R}, {2.0R}, {3.0R}}))
        Assert.AreEqual(ExcelError.ExcelErrorNum, AssumptionsUDFs.BOX_M(New Object(,) {{1.0R, 2.0R}, {3.0R, 4.0R}}, New Object(,) {{"a"}, {"b"}}))
        Assert.AreEqual(ExcelError.ExcelErrorValue, AssumptionsUDFs.LEVENE(New Object(,) {{1.0R, 2.0R}, {3.0R, 4.0R}}, "unknown"))
        Assert.AreEqual(ExcelError.ExcelErrorNum, SampleSizeUDFs.SSIZE_TTEST_PAIRED(0.0R, 2.0R, 0.05R, 0.2R))
        Assert.AreEqual(ExcelError.ExcelErrorValue, SampleSizeUDFs.SSIZE_TTEST_PAIRED(ExcelError.ExcelErrorNA, 2.0R, 0.05R, 0.2R))
        Assert.IsInstanceOfType(SampleSizeUDFs.SSIZE_TTEST_PAIRED(2.0R, 5.0R, 0.05R, 0.2R), GetType(Object(,)))
    End Sub


    Private NotInheritable Class PlanningTextProbe
        Public Reads As Integer
        Public Overrides Function ToString() As String
            Reads += 1
            Return "NI"
        End Function
    End Class

    <DataTestMethod>
    <DataRow("")>
    <DataRow("sk-SK")>
    Public Sub PlanningAdaptersKeepErrorPrecedenceAndReportShapes(culture As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim probe As New PlanningTextProbe()
            Assert.AreEqual(ExcelError.ExcelErrorNum, SampleSizeUDFs.SSIZE_TTEST_UNPAIRED(1.0R, 0.0R, 1.0R, 0.05R, 0.2R, probe, 0.0R))
            Assert.AreEqual(0, probe.Reads)
            Assert.AreEqual(ExcelError.ExcelErrorNum, SampleSizeUDFs.SSIZE_TTEST_UNPAIRED(1.0R, 2.0R, 1.0R, 0.05R, 0.2R, probe, 0.0R))
            Assert.AreEqual(1, probe.Reads)
            Assert.AreEqual(ExcelError.ExcelErrorValue, SampleSizeUDFs.SSIZE_TTEST_UNPAIRED(1.0R, 2.0R, 1.0R, 0.05R, 0.2R, "unknown", 0.0R))
            Dim unpaired = DirectCast(SampleSizeUDFs.SSIZE_TTEST_UNPAIRED(0.2R, 1.0R, 1.0R, 0.05R, 0.2R, "eq", 1.0R), Object(,))
            Assert.AreEqual(4, unpaired.GetLength(0)) : Assert.AreEqual(4, unpaired.GetLength(1))
            Dim proportions = DirectCast(SampleSizeUDFs.SSIZE_PROP_INDEP(0.4R, 0.45R, 1.0R, 0.05R, 0.2R, "NI", 0.2R), Object(,))
            Assert.AreEqual(3, proportions.GetLength(0)) : Assert.AreEqual(3, proportions.GetLength(1))
            Assert.AreEqual(ExcelError.ExcelErrorValue, SampleSizeUDFs.SSIZE_PROP_SINGLE(Double.NaN, 0.5R, 0.05R, 0.2R))
            Assert.AreEqual(ExcelError.ExcelErrorValue, SampleSizeUDFs.SSIZE_PROP_SINGLE(Double.PositiveInfinity, 0.5R, 0.05R, 0.2R))
            Assert.AreEqual(ExcelError.ExcelErrorValue, SampleSizeUDFs.SSIZE_PROP_SINGLE(True, 0.5R, 0.05R, 0.2R))
            Assert.AreEqual(ExcelError.ExcelErrorValue, SampleSizeUDFs.SSIZE_PROP_SINGLE("0.6", 0.5R, 0.05R, 0.2R))
            Assert.AreEqual(ExcelError.ExcelErrorValue, SampleSizeUDFs.SSIZE_LOGRANK(ExcelError.ExcelErrorNA, 0.3R, 0.2R, 1.0R, 0.05R, 0.2R))
            Assert.AreEqual(ExcelError.ExcelErrorNum, SampleSizeUDFs.SSIZE_LOGRANK(0.7R, 0.0R, 0.2R, 1.0R, 0.05R, 0.2R))
            Dim binary = DirectCast(SampleSizeUDFs.SSIZE_COX_BINARY(0.7R, 1.0R, 0.05R, 0.2R, ExcelMissing.Value, ExcelEmpty.Value, False), Object(,))
            Assert.AreEqual("Binary covariate", binary(1, 1)) : Assert.AreEqual("Not supplied", binary(4, 1))
            Dim continuous = DirectCast(SampleSizeUDFs.SSIZE_COX_CONTINUOUS(0.8R, 1.0R, 0.05R, 0.2R, 0.0R, 0.3R), Object(,))
            Assert.AreEqual("Continuous covariate", continuous(1, 1))
            Assert.AreEqual(ExcelError.ExcelErrorNum, SampleSizeUDFs.SSIZE_COX_BINARY(0.7R, 1.0R, 0.05R, 0.2R, 1.0R, ExcelError.ExcelErrorNA))
            Assert.AreEqual(ExcelError.ExcelErrorNum, SampleSizeUDFs.SSIZE_ICC(0.5R, 0.75R, 2.5R, 0.05R, 0.2R))
            Dim icc = DirectCast(SampleSizeUDFs.SSIZE_ICC(0.5R, 0.75R, 3.0R, 0.05R, 0.2R), Object(,))
            Assert.AreEqual(6, icc.GetLength(0))
            Dim bland = DirectCast(SampleSizeUDFs.SSIZE_BLANDALTMAN(2.0R, 1.0R, 0.05R, ExcelMissing.Value), Object(,))
            Assert.AreEqual(7, bland.GetLength(0)) : Assert.AreEqual(1.96R, bland(6, 1))
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <TestMethod>
    Public Sub ImportParentsKeepAlignmentFlagsAndFailureResets()
        Dim y As Object(,) = {{"Y"}, {1.0R}, {2.0R}, {3.0R}, {4.0R}}
        Dim x As Object(,) = {{"X"}, {2.0R}, {4.0R}, {6.0R}, {8.0R}}
        Dim offset As Object(,) = {{"Offset"}, {-1.0R}, {0.0R}, {1.0R}, {2.0R}}
        Dim weights As Object(,) = {{"Weight"}, {1.0R}, {1.0R}, {2.0R}, {2.0R}}
        Dim groups As Object(,) = {{"ID"}, {"a"}, {"b"}, {"a"}, {"b"}}
        Dim time As Object(,) = {{"Time"}, {1.0R}, {2.0R}, {3.0R}, {4.0R}}
        Dim glm As Global.BESHStatNG.Core.glmData = Nothing
        Assert.IsTrue(UdfDataImport.TryBuildGlmDataFromUdfArgs(y, x, Nothing, offset, weights, glm))
        Assert.AreEqual(4, glm.nRows) : Assert.IsTrue(glm.bOffset) : Assert.IsTrue(glm.bWeights)
        CollectionAssert.AreEqual(New Double() {-1.0R, 0.0R, 1.0R, 2.0R}, glm.OffsetData)
        Assert.AreEqual("Offset", glm.OffsetVarName) : Assert.AreEqual("Weight", glm.WeightVarName)
        Assert.IsFalse(UdfDataImport.TryBuildGlmDataFromUdfArgs(y, New Object(,) {{1.0R}, {2.0R}}, Nothing, Nothing, Nothing, glm))
        Assert.IsNull(glm)
        Assert.IsTrue(UdfDataImport.TryBuildPredictorDataFromUdfArgs(x, {"X"}, offset, True, glm))
        Assert.IsTrue(glm.bOffset) : Assert.IsFalse(glm.bWeights)
        Assert.IsFalse(UdfDataImport.TryBuildPredictorDataFromUdfArgs(x, {"X"}, ExcelMissing.Value, True, glm))
        Assert.IsNull(glm)
        Dim gee As Global.BESHStatNG.Core.geeData = Nothing
        Assert.IsTrue(UdfDataImport.TryBuildGeeDataFromUdfArgs(y, x, groups, time, Nothing, offset, weights, gee))
        Assert.AreEqual(4, gee.nRows) : Assert.IsTrue(gee.bTime) : Assert.IsTrue(gee.bOffset) : Assert.IsTrue(gee.bWeights)
        Assert.AreEqual(1.0R, Convert.ToDouble(gee.ClusterIdData(0)))
        CollectionAssert.AreEqual(New Double() {1.0R, 1.0R, 2.0R, 2.0R}, gee.ClusterIdData.Select(Function(value) Convert.ToDouble(value)).ToArray())
        CollectionAssert.AreEqual(New Integer() {1, 3, 2, 4}, gee.RowIds)
        CollectionAssert.AreEqual(New Double() {-1.0R, 1.0R, 0.0R, 2.0R}, gee.OffsetData)
        CollectionAssert.AreEqual(New Double() {1.0R, 3.0R, 2.0R, 4.0R}, gee.TimeData)
        Dim cox As Global.BESHStatNG.Core.CoxPHData = Nothing
        Assert.IsFalse(UdfDataImport.TryBuildCoxDataFromUdfArgs(time, New Object(,) {{"Event"}, {0.0R}, {1.0R}, {0.0R}, {1.0R}}, x, Nothing, groups, cox))
        Assert.IsNull(cox)
        Assert.IsTrue(UdfDataImport.TryBuildCoxDataFromUdfArgs(time, New Object(,) {{"Event"}, {0.0R}, {1.0R}, {0.0R}, {1.0R}}, x, Nothing, New Object(,) {{"a"}, {"b"}, {"a"}, {"b"}}, cox))
        Assert.IsTrue(cox.bStrata) : Assert.AreEqual(4, cox.nRows)
        Assert.AreEqual("a", cox.StrataData(0)) : Assert.AreEqual(1, cox.CensorData(1))
        Dim column(,) As Object = Nothing, name As String = Nothing
        Assert.IsTrue(UdfDataImport.TryGetAlignedClusterIdColumnObject(New Object(,) {{"ID"}, {"a"}, {"b"}}, 2, column, name))
        Assert.AreEqual("ID", name) : Assert.AreEqual("b", column(1, 0))
        Assert.IsFalse(UdfDataImport.TryGetAlignedClusterIdColumnObject(New Object(,) {{"a"}, {"b"}}, 3, column, name))
        Assert.IsNull(column) : Assert.IsNull(name)
        Assert.IsTrue(UdfDataImport.TryGetAlignedClusterIdColumnObject(New Object(,) {{"ID"}}, 0, column, name))
        Assert.AreEqual(0, column.GetLength(0))
        Dim inferred As String() = {"duplicate", "duplicate"}
        Assert.AreSame(inferred, UdfDataImport.ResolveImportedPredictorNames(ExcelMissing.Value, inferred))
    End Sub

    <TestMethod>
    Public Sub CompiledShippingConsumersReachTheirPreparedApis()
        For Each member In New String() {"SSIZE_TTEST_UNPAIRED", "SSIZE_PROP_SINGLE", "SSIZE_PROP_INDEP", "SSIZE_LOGRANK", "SSIZE_COX_BINARY", "SSIZE_COX_CONTINUOUS", "SSIZE_ICC", "SSIZE_BLANDALTMAN"}
            Dim method = GetType(SampleSizeUDFs).GetMethod(member, BindingFlags.Public Or BindingFlags.Static)
            Assert.IsTrue(Calls(method).Any(Function(target) target.DeclaringType Is GetType(UdfSampleSizePreparation)), member)
        Next
        For Each member In New String() {"TryBuildGeeDataFromUdfArgs", "TryBuildGlmDataFromUdfArgs", "TryBuildPredictorDataFromUdfArgs", "TryBuildCoxDataFromUdfArgs"}
            Dim method = GetType(UdfDataImport).GetMethod(member, BindingFlags.NonPublic Or BindingFlags.Static)
            Assert.IsTrue(Calls(method).Any(Function(target) target.DeclaringType Is GetType(UdfModelImportPreparation)), member)
        Next
    End Sub

    <TestMethod>
    Public Sub CoefficientAdaptersKeepRowsAndTypedEstimates()
        Dim x As Object(,) = {{1.0R}, {2.0R}, {4.0R}, {5.0R}, {7.0R}, {8.0R}}
        Dim y As Object(,) = {{2.0R}, {3.0R}, {3.5R}, {5.6R}, {6.0R}, {8.0R}}
        For Each result In New Object() {AgreementMethodUDFs.PASSINGBABLOK_COEF(x, y), AgreementMethodUDFs.DEMING_COEF(x, y, ciMethod:="analytical")}
            Assert.IsInstanceOfType(result, GetType(Object(,)))
            Dim table = DirectCast(result, Object(,)), found As Boolean = False
            For row = 0 To table.GetLength(0) - 2
                If Object.Equals(table(row, 0), "Slope") Then
                    Assert.AreEqual("Intercept", CStr(table(row + 1, 0)))
                    Assert.IsInstanceOfType(table(row, 1), GetType(Double))
                    found = True
                End If
            Next
            Assert.IsTrue(found)
        Next
    End Sub

    <TestMethod>
    Public Sub BlandAltmanAndRepeatabilityKeepNativeMaterialization()
        Dim x As Object(,) = {{1.0R}, {2.0R}, {4.0R}, {5.0R}, {7.0R}, {8.0R}}
        Dim y As Object(,) = {{2.0R}, {3.0R}, {3.5R}, {5.6R}, {6.0R}, {8.0R}}
        Dim stats = DirectCast(AgreementMethodUDFs.BLANDALTMAN_STATS(x, y), Object(,))
        Assert.IsTrue(stats.Cast(Of Object)().Any(Function(value) Object.Equals(value, "Repeatability coefficient")))
        Dim rc = DirectCast(AgreementMethodUDFs.ICC_RC(New Object(,) {{1.0R, 2.0R}, {2.0R, 3.2R}, {4.0R, 4.4R}, {5.0R, 5.7R}}), Object(,))
        Assert.AreEqual("SEM (standard error of measurement)", CStr(rc(rc.GetLength(0) - 1, 0)))
        Assert.IsInstanceOfType(rc(rc.GetLength(0) - 1, 1), GetType(Double))
    End Sub

    <TestMethod>
    Public Sub PassingBablokWorksheetKeepsSmallFitAndItsUnboundedAndCorrectedEndpoints()
        Dim tiny = DirectCast(AgreementMethodUDFs.PASSINGBABLOK_COEF(New Object(,) {{1R}, {2R}}, New Object(,) {{5R}, {7R}}), Object(,))
        Assert.AreEqual(4, tiny.GetLength(0))
        Assert.AreEqual(5, tiny.GetLength(1))
        Assert.AreEqual(2R, CDbl(tiny(2, 1)), 1.0E-12)
        Assert.AreEqual(3R, CDbl(tiny(3, 1)), 1.0E-12)
        Assert.AreEqual(String.Empty, tiny(2, 3))
        Assert.AreEqual(String.Empty, tiny(2, 4))
        StringAssert.Contains(CStr(tiny(2, 2)), "unavailable")

        Dim y As Object(,) = {{2R}, {5R}, {5R}, {8R}, {7R}, {10R}, {9R}, {13R}}
        Dim negative = DirectCast(AgreementMethodUDFs.PASSINGBABLOK_COEF(
            New Object(,) {{-19R}, {-18R}, {-17R}, {-16R}, {-15R}, {-14R}, {-13R}, {-12R}}, y), Object(,))
        Assert.AreEqual(707R / 24R, CDbl(negative(3, 1)), 1.0E-12)
        Assert.AreEqual(22.5R, CDbl(negative(3, 3)), 1.0E-12)
        Assert.AreEqual(38.5R, CDbl(negative(3, 4)), 1.0E-12)

        Dim vertical = DirectCast(AgreementMethodUDFs.PASSINGBABLOK_COEF(
            New Object(,) {{1R}, {1R}, {1R}, {1R}, {2R}, {3R}, {4R}, {5R}},
            New Object(,) {{3R}, {4R}, {5R}, {6R}, {6R}, {8R}, {10R}, {12R}}), Object(,))
        Assert.AreEqual(1.5R, CDbl(vertical(2, 3)), 1.0E-12)
        Assert.AreEqual(String.Empty, vertical(2, 4))
        StringAssert.Contains(CStr(vertical(2, 2)), "upper confidence limit is unbounded")
        Assert.AreEqual(String.Empty, vertical(3, 3))
        Assert.AreEqual(3.5R, CDbl(vertical(3, 4)), 1.0E-12)
        StringAssert.Contains(CStr(vertical(3, 2)), "lower confidence limit is unbounded")
    End Sub

    <TestMethod>
    Public Sub IccWorksheetPreservesSpillSizesAndIndependentEstimateAndSupplementStates()
        Dim pole As Object(,) = {{0R, 0R}, {1R, -1R}, {0R, 2R}, {0R, 0R}}
        Assert.AreEqual(-5R, CDbl(AgreementMethodUDFs.ICC_VALUE(pole, "ICC2K")), 1.0E-12)
        Dim fit = DirectCast(AgreementMethodUDFs.ICC_FIT(pole, "ICC2K", includeRepeatability:=True), Object(,))
        Assert.AreEqual(6, fit.GetLength(0))
        Assert.AreEqual(2, fit.GetLength(1))
        Assert.AreEqual(-5R, CDbl(fit(1, 1)), 1.0E-12)
        StringAssert.Contains(CStr(fit(2, 1)), "Unavailable")
        Assert.AreEqual(2.26317146815234R, CDbl(fit(3, 1)), 1.0E-10)
        Assert.IsInstanceOfType(fit(5, 1), GetType(Double))

        Dim inadmissible As Object(,) = {{0R, 1R}, {1R, 0R}}
        Assert.AreEqual(ExcelError.ExcelErrorNum, AgreementMethodUDFs.ICC_VALUE(inadmissible, "ICC2K"))
        Dim withSupplement = DirectCast(AgreementMethodUDFs.ICC_FIT(inadmissible, "ICC2K", includeRepeatability:=True), Object(,))
        Assert.AreEqual(6, withSupplement.GetLength(0))
        Assert.AreEqual(2, withSupplement.GetLength(1))
        StringAssert.Contains(CStr(withSupplement(1, 1)), "Unavailable")
        Assert.IsInstanceOfType(withSupplement(3, 1), GetType(Double))

        Dim additive As Object(,) = {{1R, 2R, 5R}, {2R, 3R, 6R}, {4R, 5R, 8R}, {8R, 9R, 12R}}
        Dim rc = DirectCast(AgreementMethodUDFs.ICC_RC(additive, "ICC31"), Object(,))
        Assert.AreEqual(4, rc.GetLength(0))
        Assert.AreEqual(2, rc.GetLength(1))
        Assert.AreEqual(0R, CDbl(rc(1, 1)), 0R)
        Assert.AreEqual(0R, CDbl(rc(3, 1)), 0R)
    End Sub

    <TestMethod>
    Public Sub IccWorksheetKeepsTinyPositiveRepeatabilityLimitsVisible()
        Dim balanced As Double(,) = {{2R, 5R, 4R}, {7R, 10R, 5R}, {4R, 3R, 7R}, {5R, 9R, 10R}, {2R, 7R, 9R}, {6R, 6R, 8R}}
        Dim scale = Math.Pow(2.0R, -300.0R)
        Dim tiny(5, 2) As Object
        For row = 0 To 5
            For column = 0 To 2
                tiny(row, column) = balanced(row, column) * scale
            Next
        Next
        Dim fit = DirectCast(AgreementMethodUDFs.ICC_FIT(tiny, "ICC31", includeRepeatability:=True), Object(,))
        Dim rc = DirectCast(AgreementMethodUDFs.ICC_RC(tiny, "ICC31"), Object(,))
        Assert.AreEqual(6, fit.GetLength(0))
        Assert.AreEqual(2, fit.GetLength(1))
        Assert.AreEqual(4, rc.GetLength(0))
        Assert.AreEqual(2, rc.GetLength(1))
        Assert.AreEqual(5.62767215043963R, CDbl(fit(3, 1)) / scale, 1.0E-10R)
        Assert.AreEqual(CDbl(fit(3, 1)), CDbl(rc(1, 1)), 0R)
        Assert.AreEqual(2.03032564437881R, CDbl(rc(3, 1)) / scale, 1.0E-10R)
        Assert.AreEqual(fit(4, 1), rc(2, 1))
        Dim limits = CStr(rc(2, 1)).Split(New String() {" to "}, StringSplitOptions.None)
        Assert.AreEqual(2, limits.Length)
        Assert.AreEqual(3.932150450476R, Double.Parse(limits(0), CultureInfo.CurrentCulture) / scale, 1.0E-6R)
        Assert.AreEqual(9.87619065065036R, Double.Parse(limits(1), CultureInfo.CurrentCulture) / scale, 1.0E-6R)
    End Sub

    <TestMethod>
    Public Sub ClassificationKeepsRowVectorsHeadersAndMissingErrors()
        Dim y As Object(,) = {{"Y", 0.0R, 1.0R, 1.0R, 0.0R}}
        Dim p As Object(,) = {{"P", 0.2R, 0.5R, 0.8R, 0.4R}}
        Dim table = DirectCast(ClassificationReportUDFs.CLASS_CONFUSION(y, p), Object(,))
        Assert.AreEqual(5, table.GetLength(0))
        Assert.AreEqual(4, table.GetLength(1))
        Assert.AreEqual(0, CInt(table(0, 1)))
        Assert.AreEqual(1, CInt(table(0, 2)))
        Dim missing = DirectCast(ClassificationReportUDFs.CLASS_CONFUSION(New Object(,) {{0.0R, 0.0R}}, New Object(,) {{0.1R, 0.2R}}), Object(,))
        Assert.AreEqual(ExcelError.ExcelErrorNA, missing(2, 3))
        Assert.IsInstanceOfType(ClassificationReportUDFs.CLASS_THRESH(y, p), GetType(Object(,)))
        Assert.IsInstanceOfType(ClassificationReportUDFs.CLASS_CALIB(y, p), GetType(Object(,)))
        Assert.IsInstanceOfType(ClassificationReportUDFs.CLASS_BRIER(y, p), GetType(Object(,)))
    End Sub

    <TestMethod>
    Public Sub BrierValidationPrecedesHeaderAndLowerBoundsStayNative()
        Dim probe As New PlanningTextProbe
        Dim result = ClassificationReportUDFs.CLASS_BRIER(New Object(,) {{0.0R, 1.0R}}, New Object(,) {{0.2R, 0.8R}}, New Object(,) {{-1.0R, 1.0R}}, probe)
        Assert.IsInstanceOfType(result, GetType(String))
        Assert.IsTrue(CStr(result).StartsWith("ArgumentException:", StringComparison.Ordinal))
        Assert.AreEqual(0, probe.Reads)
        Dim lower = DirectCast(Array.CreateInstance(GetType(Object), New Integer() {2, 1}, New Integer() {1, 1}), Object(,))
        lower(1, 1) = 0.0R : lower(2, 1) = 1.0R
        result = ClassificationReportUDFs.CLASS_BRIER(lower, New Object(,) {{0.2R}, {0.8R}})
        Assert.IsInstanceOfType(result, GetType(Object(,)))
        Dim expected = DirectCast(ClassificationReportUDFs.CLASS_BRIER(New Object(,) {{0.0R}, {1.0R}}, New Object(,) {{0.2R}, {0.8R}}), Object(,))
        CollectionAssert.AreEqual(expected.Cast(Of Object)().ToArray(), DirectCast(result, Object(,)).Cast(Of Object)().ToArray())
    End Sub

    <TestMethod>
    Public Sub ContingencyKeepsShapeFailuresAndPValueTypes()
        Dim oneRow As Object(,) = {{1.0R, 2.0R, 3.0R}}
        Assert.AreEqual(ExcelError.ExcelErrorNum, ContingencyTableUDFs.CT_CHI2(oneRow))
        Assert.AreEqual(ExcelError.ExcelErrorNum, ContingencyTableUDFs.CT_NOMINAL_ASSOC(oneRow))
        Assert.AreEqual(ExcelError.ExcelErrorValue, ContingencyTableUDFs.CT_FISHER_2X2(oneRow))
        Assert.AreEqual(ExcelError.ExcelErrorNum, ContingencyTableUDFs.CT_FFH_EXACT(oneRow))
        Dim tab As Object(,) = {{8.0R, 2.0R}, {3.0R, 7.0R}}
        For Each result In New Object() {ContingencyTableUDFs.CT_CHI2(tab), ContingencyTableUDFs.CT_NOMINAL_ASSOC(tab), ContingencyTableUDFs.CT_FISHER_2X2(tab), ContingencyTableUDFs.CT_FFH_EXACT(tab)}
            Assert.IsInstanceOfType(result, GetType(Object(,)))
        Next
        Assert.AreEqual(ExcelError.ExcelErrorValue, ContingencyTableUDFs.CT_CHI2(New Object(,) {{ExcelError.ExcelErrorNA, 1.0R}, {2.0R, 3.0R}}))
    End Sub

    <TestMethod>
    Public Sub RealCompiledConsumersCallEachPortableFamily()
        For Each name In New String() {"PASSINGBABLOK_COEF", "DEMING_COEF", "BLANDALTMAN_STATS", "ICC_RC"}
            Assert.IsTrue(Calls(GetType(AgreementMethodUDFs).GetMethod(name)).Any(Function(target) target.DeclaringType Is GetType(UdfAgreementReportPreparation)), name)
        Next
        For Each name In New String() {"CT_CHI2", "CT_NOMINAL_ASSOC", "CT_FISHER_2X2", "CT_FFH_EXACT"}
            Assert.IsTrue(Calls(GetType(ContingencyTableUDFs).GetMethod(name)).Any(Function(target) target.DeclaringType Is GetType(UdfContingencyPreparation)), name)
        Next
        For Each name In New String() {"BuildBinaryCrosstabUdfOutput", "BuildThresholdTableUdfOutput", "BuildCalibrationTableUdfOutput", "BuildBrierScoreUdfOutput"}
            Assert.IsTrue(Calls(GetType(BESHStatNG.regression.BinaryClassificationReporting).GetMethod(name)).Any(Function(target) target.DeclaringType Is GetType(UdfClassificationReportPreparation)), name)
        Next
    End Sub

    <TestMethod>
    Public Sub ContingencyImportAndAlphaPrecedenceRemainNative()
        Dim probe As New PlanningTextProbe
        Assert.AreEqual(ExcelError.ExcelErrorValue, ContingencyTableUDFs.CT_SINGLE_PROPORTION("invalid", 10, probe))
        Assert.AreEqual(0, probe.Reads)
        Assert.AreEqual(ExcelError.ExcelErrorValue, ContingencyTableUDFs.CT_MCNEMAR_EXACT(New Object(,) {{1.0R, 2.0R, 3.0R}}, probe))
        Assert.AreEqual(0, probe.Reads)
        Assert.AreEqual(ExcelError.ExcelErrorValue, ContingencyTableUDFs.CT_TWO_INDEPENDENT_PROPORTIONS_NI("invalid", 10, 2, 10, probe))
        Assert.AreEqual(0, probe.Reads)
        Assert.AreEqual(ExcelError.ExcelErrorNum, ContingencyTableUDFs.CT_SINGLE_PROPORTION(1, 10, 1.0R))
    End Sub

    <TestMethod>
    Public Sub ContingencyHeaderLowerBoundsAndErrorCellsRemainNative()
        Dim lower = DirectCast(Array.CreateInstance(GetType(Object), New Integer() {2, 2}, New Integer() {1, 1}), Object(,))
        lower(1, 1) = 8.0R : lower(1, 2) = 2.0R : lower(2, 1) = 3.0R : lower(2, 2) = 7.0R
        Dim expected = DirectCast(ContingencyTableUDFs.CT_ODDS_RATIO(New Object(,) {{8.0R, 2.0R}, {3.0R, 7.0R}}), Object(,))
        Dim actual = DirectCast(ContingencyTableUDFs.CT_ODDS_RATIO(lower), Object(,))
        CollectionAssert.AreEqual(expected.Cast(Of Object)().ToArray(), actual.Cast(Of Object)().ToArray())
        Assert.AreEqual(ExcelError.ExcelErrorValue, ContingencyTableUDFs.CT_RISK_RATIO(New Object(,) {{ExcelError.ExcelErrorNA, 1.0R}, {2.0R, 3.0R}}))
        Assert.AreEqual(ExcelError.ExcelErrorValue, ContingencyTableUDFs.CT_MANTEL_HAENSZEL(New Object(,) {{1.5R, 1.0R}, {2.0R, 3.0R}}))
    End Sub

    <TestMethod>
    Public Sub ProportionOverflowAndMarginBoundariesRemainNative()
        Assert.AreEqual(ExcelError.ExcelErrorValue, ContingencyTableUDFs.CT_PAIRED_PROPORTIONS(Integer.MaxValue, Integer.MaxValue, 0, 1))
        Assert.AreEqual(ExcelError.ExcelErrorNum, ContingencyTableUDFs.CT_TWO_INDEPENDENT_PROPORTIONS_NI(3, 10, 4, 10, 0.0R))
        Assert.AreEqual(ExcelError.ExcelErrorNum, ContingencyTableUDFs.CT_TWO_INDEPENDENT_PROPORTIONS_EQUIV(3, 10, 4, 10, 0.2R, -0.2R))
        Assert.IsInstanceOfType(ContingencyTableUDFs.CT_TWO_INDEPENDENT_PROPORTIONS_EQUIV(30, 100, 35, 100, 0.2R), GetType(Object(,)))
        Assert.IsInstanceOfType(ContingencyTableUDFs.CT_PAIRED_PROPORTIONS(10, 1, 2, 3), GetType(Object(,)))
    End Sub

    <TestMethod>
    Public Sub RealContingencyConsumersReachAllElevenPreparedPhases()
        For Each name In New String() {"CT_MCNEMAR_EXACT", "CT_ODDS_RATIO", "CT_RISK_RATIO", "CT_TREND", "CT_ORDINAL_ASSOC", "CT_MANTEL_HAENSZEL", "CT_SINGLE_PROPORTION", "CT_TWO_INDEPENDENT_PROPORTIONS", "CT_PAIRED_PROPORTIONS", "CT_TWO_INDEPENDENT_PROPORTIONS_NI", "CT_TWO_INDEPENDENT_PROPORTIONS_EQUIV"}
            Assert.IsTrue(Calls(GetType(ContingencyTableUDFs).GetMethod(name)).Any(Function(target) target.DeclaringType Is GetType(UdfContingencyPreparation)), name)
        Next
    End Sub

    Private Shared Function PcaFactorNativeData() As Double(,)
        Return New Double(,) {{1, 2, 5}, {2, 1, 7}, {3, 4, 6}, {4, 3, 8}, {5, 6, 9}, {6, 5, 10}, {7, 8, 11}, {8, 7, 12}}
    End Function

    Private Shared Sub WithPcaFactorHandle(family As String, model As Object, action As Action(Of String),
                                          Optional factorRotation As String = "None")
        Dim owner = GetType(MultivariateAnalysisUDFs), isPca = (family = "PCA")
        Dim handleType = owner.GetNestedType(If(isPca, "PcaHandle", "FactorAnalysisHandle"), BindingFlags.NonPublic)
        Dim info = Activator.CreateInstance(handleType, True), key = family & ":" & Guid.NewGuid().ToString("N")
        handleType.GetProperty("Handle").SetValue(info, key, Nothing)
        handleType.GetProperty("Model").SetValue(info, model, Nothing)
        handleType.GetProperty("VariableNames").SetValue(info, New String() {"duplicate", "duplicate", "Z"}, Nothing)
        handleType.GetProperty("MatrixType").SetValue(info, "Correlation", Nothing)
        If isPca Then
            handleType.GetProperty("RowIds").SetValue(info, New Integer() {17, 3, 9, 4, 5, 6, 7, 8}, Nothing)
            handleType.GetProperty("RetentionMethod").SetValue(info, "Fixed", Nothing)
            handleType.GetProperty("RetentionValue").SetValue(info, 2.0R, Nothing)
        Else
            handleType.GetProperty("ExtractionMethod").SetValue(info, "PrincipalComponents", Nothing)
            handleType.GetProperty("RotationMethod").SetValue(info, factorRotation, Nothing)
            handleType.GetProperty("ScoreMethod").SetValue(info, "Regression", Nothing)
        End If
        Dim cache = owner.GetField(If(isPca, "_pcaCache", "_faCache"), BindingFlags.NonPublic Or BindingFlags.Static).GetValue(Nothing)
        cache.GetType().GetProperty("Item").SetValue(cache, info, New Object() {key})
        Try
            action(key)
        Finally
            Dim remove = cache.GetType().GetMethods().Single(Function(m) m.Name = "TryRemove" AndAlso m.GetParameters().Length = 2)
            remove.Invoke(cache, New Object() {key, Nothing})
        End Try
    End Sub

    <TestMethod>
    Public Sub PcaCachedConsumersKeepNamesRowOrderAndShapes()
        Dim model As New Global.BESHStatNG.Core.Multivariate.PCA
        model.dataInputs(PcaFactorNativeData(), New Integer() {17, 3, 9, 4, 5, 6, 7, 8}, New String() {"duplicate", "duplicate", "Z"})
        model.settingsInputs(250, 0.000001R, "Correlation") : model.Calculate("Fixed", 2)
        WithPcaFactorHandle("PCA", model,
            Sub(key)
                Dim summary = DirectCast(MultivariateAnalysisUDFs.PCA_SUMMARY(" " & key.ToUpperInvariant() & " ", False), Object(,))
                Assert.AreEqual(6, summary.GetLength(0)) : Assert.AreEqual(8, CInt(summary(1, 1)))
                Dim eigen = DirectCast(MultivariateAnalysisUDFs.PCA_EIGEN(key, True), Object(,))
                Assert.AreEqual(4, eigen.GetLength(0)) : Assert.AreEqual("PC1", eigen(1, 0))
                Dim loadings = DirectCast(MultivariateAnalysisUDFs.PCA_LOADINGS(key, False), Object(,))
                Assert.AreEqual("duplicate", loadings(0, 0)) : Assert.AreEqual("duplicate", loadings(1, 0))
                Dim scores = DirectCast(MultivariateAnalysisUDFs.PCA_SCORES(key, False), Object(,))
                Assert.AreEqual(17, CInt(scores(0, 0))) : Assert.AreEqual(3, CInt(scores(1, 0)))
                Dim matrix = DirectCast(MultivariateAnalysisUDFs.PCA_MATRIX(key, False), Object(,))
                Assert.AreEqual(3, matrix.GetLength(0)) : Assert.AreEqual(4, matrix.GetLength(1))
            End Sub)
    End Sub

    <TestMethod>
    Public Sub FactorCachedConsumersKeepMatricesAndSummaryBounds()
        Dim model As New Global.BESHStatNG.Core.Multivariate.FactorAnalysis
        model.dataInputs(PcaFactorNativeData(), New Integer() {17, 3, 9, 4, 5, 6, 7, 8}, New String() {"duplicate", "duplicate", "Z"})
        model.settingsInputs(extractionMethod:=Global.BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod.PrincipalComponents,
                             retentionMethod:=Global.BESHStatNG.Core.Multivariate.FactorAnalysisRetentionMethod.Fixed, retentionValue:=2)
        model.Calculate()
        WithPcaFactorHandle("FA", model,
            Sub(key)
                Dim summary = DirectCast(MultivariateAnalysisUDFs.FA_SUMMARY(key, False), Object(,))
                Assert.AreEqual(13, summary.GetLength(0)) : Assert.AreEqual("RMSR", summary(12, 0))
                Dim eigen = DirectCast(MultivariateAnalysisUDFs.FA_EIGEN(key), Object(,))
                Assert.AreEqual(4, eigen.GetLength(0)) : Assert.AreEqual(10, eigen.GetLength(1))
                For Each value In New Object() {MultivariateAnalysisUDFs.FA_MATRIX(key, False), MultivariateAnalysisUDFs.FA_LOADINGS(key, False), MultivariateAnalysisUDFs.FA_STRUCTURE(key, False)}
                    Dim table = DirectCast(value, Object(,))
                    Assert.AreEqual(3, table.GetLength(0)) : Assert.AreEqual("duplicate", table(0, 0))
                Next
                Dim correlations = DirectCast(MultivariateAnalysisUDFs.FA_FACTORCORR(key, False), Object(,))
                Assert.AreEqual(2, correlations.GetLength(0)) : Assert.AreEqual(3, correlations.GetLength(1))
            End Sub)
    End Sub

    <TestMethod>
    Public Sub PcaAndFactorUnknownHandlesPrecedeHeaderReads()
        Dim probe As New PlanningTextProbe
        Assert.AreEqual(ExcelError.ExcelErrorNA, MultivariateAnalysisUDFs.PCA_SUMMARY("C10 missing handle", probe))
        Assert.AreEqual(ExcelError.ExcelErrorNA, MultivariateAnalysisUDFs.FA_EIGEN("C10 missing handle", probe))
        Assert.AreEqual(0, probe.Reads)
    End Sub

    <TestMethod>
    Public Sub FactorDerivedFailurePrecedesNativeHeaderConversion()
        Dim probe As New PlanningTextProbe
        WithPcaFactorHandle("FA", New Global.BESHStatNG.Core.Multivariate.FactorAnalysis(),
            Sub(key)
                Dim result = MultivariateAnalysisUDFs.FA_EIGEN(key, probe)
                Assert.IsInstanceOfType(result, GetType(String))
                Assert.AreEqual(0, probe.Reads)
            End Sub)
    End Sub

    <TestMethod>
    Public Sub PcaFactorCompiledConsumersKeepPortableAndHeaderTargets()
        For Each name In New String() {"PCA_SUMMARY", "PCA_EIGEN", "FA_SUMMARY", "FA_EIGEN"}
            Assert.IsTrue(Calls(GetType(MultivariateAnalysisUDFs).GetMethod(name)).Any(Function(target) target.DeclaringType Is GetType(UdfMultivariateReportPreparation)), name)
        Next
        Dim fa = GetType(MultivariateAnalysisUDFs).GetMethod("FA_EIGEN")
        Assert.IsTrue(Calls(fa).Any(Function(target) target.Name = "GetOptionalBool" AndAlso target.DeclaringType Is GetType(ExcelArgNumeric)))
        Dim api = GetType(UdfMultivariateReportPreparation).GetMethod("BuildFactorEigen")
        Assert.IsTrue(api.GetParameters()(1).ParameterType.IsByRef)
        Assert.AreEqual(1, Calls(fa).Count(Function(target) target.Name = "GetObjectValue"), "The original handle-argument copy stays native.")
        Dim portableCalls = Calls(api).ToList()
        Assert.AreEqual(1, portableCalls.Where(Function(target) target.Name = "GetObjectValue").Count(), "The original header copy occurs only at late delegate invocation.")
        Assert.IsTrue(portableCalls.FindIndex(Function(target) target.Name = "GetObjectValue") > portableCalls.FindLastIndex(Function(target) target.Name = "Cumulative"))
    End Sub

    Private Shared Sub WithCorrespondenceClusteringHandle(family As String, model As Object, action As Action(Of String))
        Dim owner = GetType(MultivariateAnalysisUDFs)
        Dim typeName = If(family = "KMEANS", "KMeansHandle", If(family = "HCLUST", "HierarchicalHandle", "CorrespondenceHandle"))
        Dim fieldName = If(family = "KMEANS", "_kmeansCache", If(family = "HCLUST", "_hclustCache", "_caCache"))
        Dim handleType = owner.GetNestedType(typeName, BindingFlags.NonPublic)
        Dim info = Activator.CreateInstance(handleType, True), key = family & ":" & Guid.NewGuid().ToString("N")
        handleType.GetProperty("Handle").SetValue(info, key, Nothing)
        handleType.GetProperty("Model").SetValue(info, model, Nothing)
        If family <> "CA" Then
            handleType.GetProperty("VariableNames").SetValue(info, New String() {"same", "same"}, Nothing)
        End If
        Dim cache = owner.GetField(fieldName, BindingFlags.NonPublic Or BindingFlags.Static).GetValue(Nothing)
        cache.GetType().GetProperty("Item").SetValue(cache, info, New Object() {key})
        Try
            action(key)
        Finally
            Dim remove = cache.GetType().GetMethods().Single(Function(method) method.Name = "TryRemove" AndAlso method.GetParameters().Length = 2)
            remove.Invoke(cache, New Object() {key, Nothing})
        End Try
    End Sub

    <TestMethod>
    Public Sub UnknownHandlesPrecedeAllHeaderAndSelectorReads()
        Dim probe As New PlanningTextProbe
        For Each name In New String() {"FA_COMMUNALITIES", "FA_FACTORABILITY", "FA_SCORES", "KMEANS_SUMMARY", "KMEANS_ASSIGNMENTS", "KMEANS_PREPROCESS", "KMEANS_REMOVED", "HCLUST_SUMMARY", "HCLUST_AGGLOM", "HCLUST_LEAFORDER", "HCLUST_PREPROCESS", "HCLUST_REMOVED", "CA_SUMMARY", "CA_EIGEN", "CA_ROWS", "CA_ROW_COORD", "CA_ROW_COS2"}
            Dim method = GetType(MultivariateAnalysisUDFs).GetMethod(name)
            Assert.AreEqual(ExcelError.ExcelErrorNA, method.Invoke(Nothing, New Object() {"C11 missing", probe}), name)
        Next
        Assert.AreEqual(ExcelError.ExcelErrorNA, MultivariateAnalysisUDFs.KMEANS_CENTERS(ExcelError.ExcelErrorNA, probe, probe))
        Assert.AreEqual(ExcelError.ExcelErrorNA, MultivariateAnalysisUDFs.HCLUST_MEMBERSHIP(Nothing, probe, probe, probe))
        Assert.AreEqual(0, probe.Reads)
    End Sub

    <TestMethod>
    Public Sub FactorCommunalitiesAndScoresKeepSourceRows()
        Dim model As New Global.BESHStatNG.Core.Multivariate.FactorAnalysis
        model.dataInputs(PcaFactorNativeData(), New Integer() {17, 3, 9, 4, 5, 6, 7, 8}, New String() {"duplicate", "duplicate", "Z"})
        model.settingsInputs(extractionMethod:=Global.BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod.PrincipalComponents,
            retentionMethod:=Global.BESHStatNG.Core.Multivariate.FactorAnalysisRetentionMethod.Fixed, retentionValue:=2)
        model.Calculate()
        WithPcaFactorHandle("FA", model,
            Sub(key)
                Dim table = DirectCast(MultivariateAnalysisUDFs.FA_COMMUNALITIES(key, False), Object(,))
                Assert.AreEqual(3, table.GetLength(0)) : Assert.AreEqual(6, table.GetLength(1))
                Assert.AreEqual("duplicate", table(0, 0))
                Dim scores = DirectCast(MultivariateAnalysisUDFs.FA_SCORES(key, False), Object(,))
                Assert.AreEqual(17, scores(0, 0)) : Assert.AreEqual(3, scores(1, 0))
                ' Independent base-R PCA2 calculation on the original input; no UDF rounding.
                Dim expectedContributions As Double(,) = {{0.985566356892501, 0.00702645775281122}, {0.886988242905859, 0.112408947801821}, {0.93822292056997, 0.0576377852105591}}
                Dim expectedCommunalities = {0.99259281464531235, 0.99939719070767918, 0.99586070578052877}
                For i = 0 To 2
                    Assert.AreEqual(If(i < 2, "duplicate", "Z"), table(i, 0))
                    Assert.AreEqual(1.0, CDbl(table(i, 1)), 2.0E-8)
                    For j = 0 To 1
                        Assert.AreEqual(expectedContributions(i, j), CDbl(table(i, j + 2)), 2.0E-8)
                    Next
                    Assert.AreEqual(expectedCommunalities(i), CDbl(table(i, 4)), 2.0E-8)
                    Assert.AreEqual(1.0 - expectedCommunalities(i), CDbl(table(i, 5)), 2.0E-8)
                Next
                Dim expectedScores As Double(,) = {{-1.33904962260002858, 0.68122372154982513}, {-1.05027648781759808, -1.39204128702839691}, {-0.63639826122691112, 1.28716934929454485}, {-0.34762512644448068, -0.78609565928367742}, {0.34762512644448068, 0.78609565928367742}, {0.49571224807777392, -0.73365969041675116}, {1.19096250096673528, 0.83853162815060345}, {1.33904962260002858, -0.68122372154982513}}
                Dim sourceIds = {17, 3, 9, 4, 5, 6, 7, 8}
                Assert.AreEqual(8, scores.GetLength(0)) : Assert.AreEqual(3, scores.GetLength(1))
                For j = 0 To 1
                    ' A single factor eigenvector may have either sign; all row values must agree.
                    Dim sign = Math.Sign(CDbl(scores(0, j + 1)) * expectedScores(0, j))
                    Assert.AreNotEqual(0, sign)
                    For i = 0 To 7
                        Assert.AreEqual(sourceIds(i), CInt(scores(i, 0)))
                        Assert.AreEqual(expectedScores(i, j), sign * CDbl(scores(i, j + 1)), 2.0E-8)
                    Next
                Next
                Dim labels = {"Determinant of correlation matrix", "Overall KMO", "Bartlett Chi-square", "Bartlett df", "Bartlett p-value", "RMSR"}
                Dim expected = {0.0060468631897202677, 0.58326916939227469, 26.392447382581508, 3.0, 0.0000078929765526367665, 0.0035412259977833675}
                For Each header In {False, True}
                    Dim diagnostics = DirectCast(MultivariateAnalysisUDFs.FA_FACTORABILITY(key, header), Object(,)), start = If(header, 1, 0)
                    Assert.AreEqual(6 + start, diagnostics.GetLength(0)) : Assert.AreEqual(2, diagnostics.GetLength(1))
                    If header Then
                        Assert.AreEqual("Statistic", diagnostics(0, 0)) : Assert.AreEqual("Value", diagnostics(0, 1))
                    End If
                    For i = 0 To 5
                        Assert.AreEqual(labels(i), diagnostics(start + i, 0))
                        If i = 4 Then
                            ' Actual Windows producer formats p-value rows; Common retains the raw Double.
                            Assert.IsInstanceOfType(diagnostics(start + i, 1), GetType(String))
                            Assert.AreEqual(expected(i).ToString("0.00000000", CultureInfo.CurrentCulture), CStr(diagnostics(start + i, 1)))
                        Else
                            Assert.IsInstanceOfType(diagnostics(start + i, 1), If(i = 3, GetType(Integer), GetType(Double)))
                            Assert.AreEqual(expected(i), CDbl(diagnostics(start + i, 1)), If(i = 5, 2.0E-8, 2.0E-9))
                        End If
                    Next
                Next
            End Sub)
    End Sub

    <DataTestMethod>
    <DataRow(False)>
    <DataRow(True)>
    Public Sub FactorabilitySpillPreservesDiagnosticBlanksNominalDfAndValidZeros(duplicateColumn As Boolean)
        Dim data(7, 2) As Double
        For row = 0 To 7
            data(row, 0) = If((row And 4) = 0, 1.0, -1.0)
            data(row, 1) = If(duplicateColumn, data(row, 0), If((row And 2) = 0, 1.0, -1.0))
            data(row, 2) = If((row And 1) = 0, 1.0, -1.0)
        Next
        Dim model As New FactorAnalysis
        model.dataInputs(data, Enumerable.Range(12, 8).ToArray(), {"A", "B", "C"})
        model.settingsInputs(extractionMethod:=FactorAnalysisExtractionMethod.PrincipalComponents,
            retentionMethod:=FactorAnalysisRetentionMethod.Fixed, retentionValue:=1,
            rotationMethod:=FactorAnalysisRotationMethod.Promax, scoreMethod:=FactorAnalysisScoreMethod.None)
        model.Calculate()
        WithPcaFactorHandle("FA", model,
            Sub(key)
                Dim details = DirectCast(MultivariateAnalysisUDFs.FA_FACTORABILITY(key, True), Object(,))
                Assert.AreEqual(7, details.GetLength(0))
                Assert.AreEqual(2, details.GetLength(1))
                Assert.AreEqual("Overall KMO", details(2, 0))
                Assert.AreEqual(String.Empty, details(2, 1))
                Assert.AreEqual("Bartlett df", details(4, 0))
                Assert.AreEqual(3, details(4, 1))
                If duplicateColumn Then
                    Assert.AreEqual(0.0, details(1, 1))
                    Assert.AreEqual(String.Empty, details(3, 1))
                    Assert.AreEqual(String.Empty, details(5, 1))
                Else
                    Assert.AreEqual(1.0, details(1, 1))
                    Assert.AreEqual(0.0, details(3, 1))
                    Assert.AreEqual(PValuePresentation.FormatForDisplay(1.0, Global.BESHStatNG.AppInfrastructure.AppGlobals.PValuePresentation), details(5, 1))
                End If
                Dim summary = DirectCast(MultivariateAnalysisUDFs.FA_SUMMARY(key, False), Object(,))
                Assert.AreEqual(13, summary.GetLength(0))
                Assert.AreEqual("Promax requested. One retained factor bypassed rotation.", summary(2, 1))
                Assert.AreEqual(0, CInt(summary(11, 1)))
            End Sub, factorRotation:="Promax")
    End Sub

    <TestMethod>
    Public Sub FactorFitAndScoresSpillKeepMinimumNormPredictionsAfterListwiseExclusion()
        Dim source(10, 2) As Object
        source(0, 0) = "Reading" : source(0, 1) = "Reading" : source(0, 2) = "Third"
        Dim expected = {-1.0R, -1.0R, -1.0R, -1.0R, 1.0R, 1.0R, 1.0R, 1.0R, 0.0R}
        For i As Integer = 0 To expected.Length - 1
            Dim row = i + 1 + If(i >= 4, 1, 0)
            source(row, 0) = expected(i)
            source(row, 1) = 2.0R * expected(i)
            source(row, 2) = If(i = 8, 0.0R, If((i And 1) = 0, -1.0R, 1.0R))
        Next
        source(5, 0) = 99.0R : source(5, 2) = -99.0R
        Dim result = MultivariateAnalysisUDFs.FA_FIT(source, matrixType:="covariance", extractionMethod:="principalcomponents",
            retentionMethod:="fixed", retentionValue:=1, rotationMethod:="promax", scoreMethod:="regression",
            missingValuePolicy:="listwise")
        Assert.IsInstanceOfType(result, GetType(String))
        Dim handle = DirectCast(result, String)
        StringAssert.StartsWith(handle, "FA:")
        Try
            Dim loadings = DirectCast(MultivariateAnalysisUDFs.FA_LOADINGS(handle, False), Object(,))
            CollectionAssert.AreEqual({"Reading", "Reading", "Third"},
                Enumerable.Range(0, 3).Select(Function(i) CStr(loadings(i, 0))).ToArray())
            Const tolerance As Double = 2.0E-12
            Dim sign = Math.Sign(CDbl(loadings(0, 1)))
            Assert.AreNotEqual(0, sign)
            Assert.AreEqual(1.0R, sign * CDbl(loadings(0, 1)), tolerance)
            Assert.AreEqual(2.0R, sign * CDbl(loadings(1, 1)), tolerance)
            Assert.AreEqual(0.0R, CDbl(loadings(2, 1)), tolerance)
            Dim scores = DirectCast(MultivariateAnalysisUDFs.FA_SCORES(handle, True), Object(,))
            Assert.AreEqual(10, scores.GetLength(0))
            Assert.AreEqual(2, scores.GetLength(1))
            Assert.AreEqual("Row", scores(0, 0))
            Dim squaredSum As Double = 0.0R
            For i As Integer = 0 To expected.Length - 1
                Assert.AreEqual(i + 2 + If(i >= 4, 1, 0), CInt(scores(i + 1, 0)))
                Assert.IsInstanceOfType(scores(i + 1, 1), GetType(Double))
                Dim actual = CDbl(scores(i + 1, 1))
                Assert.AreEqual(expected(i), sign * actual, tolerance)
                squaredSum += actual * actual
            Next
            Assert.AreEqual(0.0R, DirectCast(scores(9, 1), Double))
            Assert.AreEqual(1.0R, squaredSum / 8.0R, tolerance)
            Dim details = DirectCast(MultivariateAnalysisUDFs.FA_FACTORABILITY(handle, False), Object(,))
            Assert.AreEqual(0.0R, DirectCast(details(0, 1), Double))
            Assert.AreEqual(String.Empty, details(1, 1))
            Assert.AreEqual(String.Empty, details(2, 1))
            Assert.AreEqual(3, CInt(details(3, 1)))
            Assert.AreEqual(String.Empty, details(4, 1))
        Finally
            Assert.AreEqual(True, MultivariateAnalysisUDFs.FA_DROP(handle))
        End Try
    End Sub

    <TestMethod>
    Public Sub FactorFitKeepsCachedFitWhenRegressionScoresAreNotEstimable()
        ' Three independent signs generate four columns with one exact dependency:
        ' standardized X3 = (standardized X1 + standardized X2) / sqrt(2).
        Dim source(8, 3) As Object
        source(0, 0) = "X1" : source(0, 1) = "X2" : source(0, 2) = "X3" : source(0, 3) = "X4"
        For i As Integer = 0 To 7
            Dim a = If((i And 4) = 0, -1.0R, 1.0R)
            Dim b = If((i And 2) = 0, -1.0R, 1.0R)
            Dim c = If((i And 1) = 0, -1.0R, 1.0R)
            source(i + 1, 0) = a : source(i + 1, 1) = b : source(i + 1, 2) = a + b : source(i + 1, 3) = a + c
        Next
        Dim result = MultivariateAnalysisUDFs.FA_FIT(source, matrixType:="correlation", extractionMethod:="principalaxis",
            retentionMethod:="fixed", retentionValue:=1, rotationMethod:="none", scoreMethod:="regression",
            communalityInitialization:="one", maxIterations:=2)
        Assert.IsInstanceOfType(result, GetType(String))
        Dim handle = DirectCast(result, String)
        StringAssert.StartsWith(handle, "FA:")
        Try
            Dim loadings = DirectCast(MultivariateAnalysisUDFs.FA_LOADINGS(handle, False), Object(,))
            Assert.AreEqual(4, loadings.GetLength(0))
            Dim incompatibility = CDbl(loadings(2, 1)) - (CDbl(loadings(0, 1)) + CDbl(loadings(1, 1))) / Math.Sqrt(2.0R)
            Assert.IsTrue(Math.Abs(incompatibility) > 0.001R, incompatibility.ToString("R", CultureInfo.InvariantCulture))
            Dim summary = DirectCast(MultivariateAnalysisUDFs.FA_SUMMARY(handle, False), Object(,))
            Assert.AreEqual(13, summary.GetLength(0))
            Assert.AreEqual("Score method", summary(3, 0))
            StringAssert.Contains(CStr(summary(3, 1)).ToLowerInvariant(), "unavailable")
            Assert.AreEqual(1, CInt(summary(7, 1)))
            Dim probe As New PlanningTextProbe
            Assert.AreEqual(ExcelError.ExcelErrorNA, MultivariateAnalysisUDFs.FA_SCORES(handle, probe))
            Assert.AreEqual(0, probe.Reads)
        Finally
            Assert.AreEqual(True, MultivariateAnalysisUDFs.FA_DROP(handle))
        End Try
    End Sub

    <TestMethod>
    Public Sub FactorFitPrincipalAxisKeepsFitAndSeparatesScoreAvailabilityAcrossMethods()
        Dim data = FactorRankUdfSource(fullRank:=False)
        Dim referencePattern As Double() = Nothing
        For Each choice In {"None", "Bartlett", "Regression"}
            Dim key = FitFactorRankUdf(data, "principalaxis", 1, choice)
            StringAssert.StartsWith(key, "FA:")
            Try
                Dim loadings = DirectCast(MultivariateAnalysisUDFs.FA_LOADINGS(key, False), Object(,))
                Assert.AreEqual(4, loadings.GetLength(0))
                Assert.AreEqual(2, loadings.GetLength(1))
                Dim sign = Math.Sign(CDbl(loadings(0, 1)))
                Assert.AreNotEqual(0, sign)
                Dim pattern = Enumerable.Range(0, 4).Select(Function(row) sign * CDbl(loadings(row, 1))).ToArray()
                If referencePattern Is Nothing Then
                    referencePattern = pattern
                Else
                    For i As Integer = 0 To pattern.Length - 1
                        Assert.AreEqual(referencePattern(i), pattern(i), 2.0E-12)
                    Next
                End If
                Dim summary = DirectCast(MultivariateAnalysisUDFs.FA_SUMMARY(key, False), Object(,))
                Assert.AreEqual(13, summary.GetLength(0))
                Assert.AreEqual(2, summary.GetLength(1))
                Assert.AreEqual(1, CInt(summary(7, 1)))
                If choice = "Bartlett" Then
                    Assert.AreEqual(choice, summary(3, 1))
                    Dim scores = DirectCast(MultivariateAnalysisUDFs.FA_SCORES(key, False), Object(,))
                    Assert.AreEqual(8, scores.GetLength(0))
                    Assert.AreEqual(2, scores.GetLength(1))
                    For i As Integer = 0 To 7
                        Assert.AreEqual(i + 2, CInt(scores(i, 0)))
                        Assert.IsInstanceOfType(scores(i, 1), GetType(Double))
                    Next
                Else
                    If choice = "Regression" Then
                        StringAssert.Contains(CStr(summary(3, 1)), "outside the resolved range")
                    Else
                        Assert.AreEqual(choice, summary(3, 1))
                    End If
                    Assert.AreEqual(ExcelError.ExcelErrorNA, MultivariateAnalysisUDFs.FA_SCORES(key))
                End If
            Finally
                Assert.AreEqual(True, MultivariateAnalysisUDFs.FA_DROP(key))
            End Try
        Next
    End Sub

    <TestMethod, DoNotParallelize>
    Public Sub FactorFitRankRefusalPreservesExistingCachedFitAcrossScoreMethods()
        Dim cache = DirectCast(GetType(MultivariateAnalysisUDFs).GetField("_faCache", BindingFlags.NonPublic Or BindingFlags.Static).
            GetValue(Nothing), System.Collections.IDictionary)
        Dim deficient = FactorRankUdfSource(fullRank:=False)
        Dim independent = FactorRankUdfSource(fullRank:=True)
        For Each choice In {"None", "Bartlett", "Regression"}
            Dim initialCount = cache.Count
            Dim accepted = FitFactorRankUdf(deficient, "principalcomponents", 3, choice)
            Dim recovered As String = Nothing
            Dim rejected As String = Nothing
            Try
                StringAssert.StartsWith(accepted, "FA:")
                Assert.AreEqual(initialCount + 1, cache.Count)
                Dim previous = cache(accepted)
                Assert.IsNotNull(previous)
                Dim loadings = DirectCast(MultivariateAnalysisUDFs.FA_LOADINGS(accepted, False), Object(,))
                Assert.AreEqual(4, loadings.GetLength(0))
                Assert.AreEqual(4, loadings.GetLength(1))

                rejected = FitFactorRankUdf(deficient, "principalcomponents", 4, choice)
                StringAssert.StartsWith(rejected, "FactorRetentionRankException:")
                StringAssert.Contains(rejected, "exceed the numerical rank")
                StringAssert.Contains(rejected, "4")
                StringAssert.Contains(rejected, "3")
                Assert.AreEqual(initialCount + 1, cache.Count)
                Assert.AreSame(previous, cache(accepted))
                Dim stillAvailable = DirectCast(MultivariateAnalysisUDFs.FA_LOADINGS(accepted, False), Object(,))
                CollectionAssert.AreEqual(loadings.Cast(Of Object)().ToArray(), stillAvailable.Cast(Of Object)().ToArray())
                Assert.AreEqual(ExcelError.ExcelErrorNA, MultivariateAnalysisUDFs.FA_LOADINGS(rejected))

                recovered = FitFactorRankUdf(independent, "principalcomponents", 4, choice)
                StringAssert.StartsWith(recovered, "FA:")
                Assert.AreNotEqual(accepted, recovered)
                Assert.AreEqual(initialCount + 2, cache.Count)
                Assert.AreSame(previous, cache(accepted))
                Dim fullLoadings = DirectCast(MultivariateAnalysisUDFs.FA_LOADINGS(recovered, False), Object(,))
                Assert.AreEqual(4, fullLoadings.GetLength(0))
                Assert.AreEqual(5, fullLoadings.GetLength(1))
                If choice = "Regression" Then
                    Dim scores = DirectCast(MultivariateAnalysisUDFs.FA_SCORES(recovered, False), Object(,))
                    Assert.AreEqual(8, scores.GetLength(0))
                    Assert.AreEqual(5, scores.GetLength(1))
                End If
            Finally
                MultivariateAnalysisUDFs.FA_DROP(accepted)
                MultivariateAnalysisUDFs.FA_DROP(recovered)
                MultivariateAnalysisUDFs.FA_DROP(rejected)
            End Try
            Assert.AreEqual(initialCount, cache.Count)
        Next
    End Sub

    <TestMethod, DoNotParallelize>
    Public Sub FactorFitCumulativeEndpointPreservesLabelsAndCachedSpectrum()
        Dim cache = DirectCast(GetType(MultivariateAnalysisUDFs).GetField("_faCache", BindingFlags.NonPublic Or BindingFlags.Static).
            GetValue(Nothing), System.Collections.IDictionary)
        Dim original = FactorRankUdfSource(fullRank:=False)
        Const tolerance As Double = 2.0E-6
        For Each order In {New Integer() {0, 1, 2, 3}, New Integer() {1, 2, 0, 3}}
            Dim arranged(8, 3) As Object
            For i As Integer = 0 To 8
                For j As Integer = 0 To 3
                    arranged(i, j) = original(i, order(j))
                Next
            Next
            Dim originalCount = cache.Count
            Dim handle = FitFactorRankUdf(arranged, "principalcomponents", 100, "regression", retention:="variance")
            Dim rejected As String = Nothing
            Dim recovered As String = Nothing
            Try
                StringAssert.StartsWith(handle, "FA:")
                Assert.AreEqual(originalCount + 1, cache.Count)
                Dim fitted = cache(handle)
                Assert.IsNotNull(fitted)
                Dim reference = DirectCast(MultivariateAnalysisUDFs.FA_SUMMARY(handle, False), Object(,))
                Assert.AreEqual(13, reference.GetLength(0))
                Assert.AreEqual(3, CInt(reference(7, 1)))

                Dim loadings = DirectCast(MultivariateAnalysisUDFs.FA_LOADINGS(handle, False), Object(,))
                Assert.AreEqual(4, loadings.GetLength(0))
                Assert.AreEqual(4, loadings.GetLength(1))
                CollectionAssert.AreEqual(order.Select(Function(column) CStr(original(0, column))).ToArray(),
                    Enumerable.Range(0, 4).Select(Function(row) CStr(loadings(row, 0))).ToArray())
                Dim eigen = DirectCast(MultivariateAnalysisUDFs.FA_EIGEN(handle, False), Object(,))
                Assert.AreEqual(4, eigen.GetLength(0))
                Assert.AreEqual(10, eigen.GetLength(1))
                Assert.AreEqual(100.0R, CDbl(eigen(2, 3)), tolerance)
                Assert.IsInstanceOfType(eigen(3, 1), GetType(Double))
                Assert.AreEqual(0.0R, CDbl(eigen(3, 1)), tolerance)
                Assert.AreEqual(String.Empty, eigen(3, 4))

                rejected = FitFactorRankUdf(arranged, "principalcomponents", 4, "regression")
                StringAssert.StartsWith(rejected, "FactorRetentionRankException:")
                StringAssert.Contains(rejected, "exceed the numerical rank")
                Assert.AreEqual(originalCount + 1, cache.Count)
                Assert.AreSame(fitted, cache(handle))
                Dim stillAvailable = DirectCast(MultivariateAnalysisUDFs.FA_EIGEN(handle, False), Object(,))
                CollectionAssert.AreEqual(eigen.Cast(Of Object)().ToArray(), stillAvailable.Cast(Of Object)().ToArray())

                recovered = FitFactorRankUdf(arranged, "principalcomponents", 100, "regression", retention:="variance")
                StringAssert.StartsWith(recovered, "FA:")
                Assert.AreNotEqual(handle, recovered)
                Assert.AreEqual(originalCount + 2, cache.Count)
                Dim scores = DirectCast(MultivariateAnalysisUDFs.FA_SCORES(recovered, False), Object(,))
                Assert.AreEqual(8, scores.GetLength(0))
                Assert.AreEqual(4, scores.GetLength(1))
                CollectionAssert.AreEqual(Enumerable.Range(2, 8).ToArray(),
                    Enumerable.Range(0, 8).Select(Function(row) CInt(scores(row, 0))).ToArray())
            Finally
                MultivariateAnalysisUDFs.FA_DROP(handle)
                MultivariateAnalysisUDFs.FA_DROP(rejected)
                MultivariateAnalysisUDFs.FA_DROP(recovered)
            End Try
            Assert.AreEqual(originalCount, cache.Count)
        Next
    End Sub

    Private Shared Function FactorRankUdfSource(fullRank As Boolean) As Object(,)
        Dim source(8, 3) As Object
        source(0, 0) = "X1" : source(0, 1) = "X2" : source(0, 2) = "X3" : source(0, 3) = "X4"
        For i As Integer = 0 To 7
            Dim a = If((i And 4) = 0, -1.0R, 1.0R)
            Dim b = If((i And 2) = 0, -1.0R, 1.0R)
            Dim c = If((i And 1) = 0, -1.0R, 1.0R)
            source(i + 1, 0) = a : source(i + 1, 1) = b
            source(i + 1, 2) = a + b + If(fullRank, a * b, 0.0R)
            source(i + 1, 3) = a + c
        Next
        Return source
    End Function

    Private Shared Function FitFactorRankUdf(source As Object(,), extraction As String, value As Integer, scores As String,
                                             Optional retention As String = "fixed") As String
        Return DirectCast(MultivariateAnalysisUDFs.FA_FIT(source, matrixType:="correlation", extractionMethod:=extraction,
            retentionMethod:=retention, retentionValue:=value, rotationMethod:="none", scoreMethod:=scores,
            communalityInitialization:="one", maxIterations:=250, epsilon:=0.000001R), String)
    End Function

    <TestMethod>
    Public Sub MissingScoresPrecedeHeaderCoercion()
        Dim probe As New PlanningTextProbe
        WithPcaFactorHandle("FA", New Global.BESHStatNG.Core.Multivariate.FactorAnalysis(),
            Sub(key)
                Assert.AreEqual(ExcelError.ExcelErrorNA, MultivariateAnalysisUDFs.FA_SCORES(key, probe))
                Assert.AreEqual(0, probe.Reads)
            End Sub)
    End Sub

    <TestMethod>
    Public Sub KMeansReportsKeepListwiseIdsAndCacheReference()
        Dim model As New Global.BESHStatNG.Core.Multivariate.KMeans
        model.dataInputs(New Double(,) {{1, 2}, {Double.NaN, 3}, {2, 1}, {9, 8}, {8, 9}},
            New String() {"A", "removed", "A", "D", "E"}, New String() {"same", "same"})
        model.settingsInputs(numberOfClusters:=2, nStarts:=1, randomSeed:=38,
            standardization:=Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode.ZScores,
            missingValuePolicy:=Global.BESHStatNG.Core.Multivariate.ClusterMissingValuePolicy.ListwiseDeletion)
        model.Fit()
        Dim before = model.Result
        WithCorrespondenceClusteringHandle("KMEANS", model,
            Sub(key)
                Dim summary = DirectCast(MultivariateAnalysisUDFs.KMEANS_SUMMARY(" " & key.ToUpperInvariant() & " ", False), Object(,))
                Assert.AreEqual(4, summary(1, 1)) : Assert.AreEqual(1, summary(2, 1))
                Dim assignments = DirectCast(MultivariateAnalysisUDFs.KMEANS_ASSIGNMENTS(key, False), Object(,))
                Assert.AreEqual(1, assignments(0, 0)) : Assert.AreEqual(3, assignments(1, 0))
                Dim removed = DirectCast(MultivariateAnalysisUDFs.KMEANS_REMOVED(key, False), Object(,))
                Assert.AreEqual(2, removed(0, 0)) : Assert.AreEqual("removed", removed(0, 1))
                Assert.IsInstanceOfType(MultivariateAnalysisUDFs.KMEANS_CENTERS(key, "working", False), GetType(Object(,)))
                Assert.IsInstanceOfType(MultivariateAnalysisUDFs.KMEANS_PREPROCESS(key, False), GetType(Object(,)))
                Assert.AreSame(before, model.Result)
            End Sub)
    End Sub

    <TestMethod>
    Public Sub HierarchicalReportsKeepBothCutModesAndLeafIds()
        Dim model As New Global.BESHStatNG.Core.Multivariate.HierarchicalClustering
        model.dataInputs(New Double(,) {{1, 2}, {Double.NaN, 3}, {2, 1}, {9, 8}, {8, 9}},
            New String() {"A", "removed", "A", "D", "E"}, New String() {"same", "same"})
        model.settingsInputs(missingValuePolicy:=Global.BESHStatNG.Core.Multivariate.ClusterMissingValuePolicy.ListwiseDeletion)
        model.Fit()
        Dim before = model.Result
        WithCorrespondenceClusteringHandle("HCLUST", model,
            Sub(key)
                Dim summary = DirectCast(MultivariateAnalysisUDFs.HCLUST_SUMMARY(key, False), Object(,))
                Assert.AreEqual(4, summary(5, 1)) : Assert.AreEqual(1, summary(6, 1))
                Dim leaves = DirectCast(MultivariateAnalysisUDFs.HCLUST_LEAFORDER(key, False), Object(,))
                Assert.AreEqual(4, leaves.GetLength(0))
                CollectionAssert.AreEquivalent(New Integer() {1, 3, 4, 5}, Enumerable.Range(0, 4).Select(Function(i) CInt(leaves(i, 1))).ToArray())
                Assert.IsInstanceOfType(MultivariateAnalysisUDFs.HCLUST_MEMBERSHIP(key, "count", 2, False), GetType(Object(,)))
                Assert.IsInstanceOfType(MultivariateAnalysisUDFs.HCLUST_MEMBERSHIP(key, "height", 0.0R, False), GetType(Object(,)))
                Assert.IsInstanceOfType(MultivariateAnalysisUDFs.HCLUST_AGGLOM(key, False), GetType(Object(,)))
                Assert.IsInstanceOfType(MultivariateAnalysisUDFs.HCLUST_PREPROCESS(key, False), GetType(Object(,)))
                Assert.AreSame(before, model.Result)
            End Sub)
    End Sub

    <TestMethod>
    Public Sub CaDistinctCallbacksKeepAxisValuesAndNames()
        Dim model As New Global.BESHStatNG.Core.Multivariate.CA
        model.data(New Integer(,) {{8, 2, 1}, {2, 7, 3}, {1, 3, 9}}, New String() {"a", "a", "c"}, New String() {"x", "y", "z"})
        model.Calculate()
        WithCorrespondenceClusteringHandle("CA", model,
            Sub(key)
                Dim coords = DirectCast(MultivariateAnalysisUDFs.CA_ROW_COORD(key, False), Object(,))
                Dim cos2 = DirectCast(MultivariateAnalysisUDFs.CA_ROW_COS2(key, False), Object(,))
                Assert.AreEqual("a", coords(0, 0)) : Assert.AreEqual("a", coords(1, 0))
                Assert.AreEqual(model.RowFactors(0)(0), CDbl(coords(0, 1)))
                Assert.AreEqual(model.RowCorr(0)(0), CDbl(cos2(0, 1)))
                Assert.IsInstanceOfType(MultivariateAnalysisUDFs.CA_SUMMARY(key, False), GetType(Object(,)))
                Assert.IsInstanceOfType(MultivariateAnalysisUDFs.CA_EIGEN(key, False), GetType(Object(,)))
                Assert.IsInstanceOfType(MultivariateAnalysisUDFs.CA_ROWS(key, False), GetType(Object(,)))
            End Sub)
    End Sub

    <TestMethod>
    Public Sub ShippingConsumersCallFiveExactLayouts()
        For Each name In New String() {"FA_COMMUNALITIES", "FA_FACTORABILITY", "KMEANS_SUMMARY", "HCLUST_SUMMARY", "CA_SUMMARY"}
            Assert.IsTrue(Calls(GetType(MultivariateAnalysisUDFs).GetMethod(name)).Any(Function(target) target.DeclaringType Is GetType(UdfMultivariateReportPreparation)), name)
        Next
        Assert.IsTrue(GetType(UdfMultivariateReportPreparation).GetMethod("BuildHierarchicalSummary").GetParameters()(8).ParameterType.IsByRef)
    End Sub

    Private Shared Sub WithDiscriminantHandle(family As String, model As Object, action As Action(Of String),
                                             Optional validation As String = "KFold", Optional predictorNames As String() = Nothing)
        Dim owner = GetType(MultivariateAnalysisUDFs)
        Dim typeName = If(family = "CA", "CorrespondenceHandle", If(family = "MCA", "MultipleCorrespondenceHandle", "DiscriminantHandle"))
        Dim fieldName = If(family = "CA", "_caCache", If(family = "MCA", "_mcaCache", "_daCache"))
        Dim handleType = owner.GetNestedType(typeName, BindingFlags.NonPublic)
        Dim info = Activator.CreateInstance(handleType, True), key = family & ":" & Guid.NewGuid().ToString("N")
        Dim settings As New Dictionary(Of String, Object) From {{"Handle", key}, {"Model", model}}
        If family = "MCA" Then
            settings.Add("VariableNames", New String() {"First", "Second"})
            settings.Add("ObservationCount", 4)
        ElseIf family = "DA" Then
            settings.Add("VariableNames", If(predictorNames, New String() {"X", "Y"}))
            settings.Add("GroupVariableName", "Class")
            settings.Add("Method", "Linear")
            settings.Add("Standardization", "None")
            settings.Add("MissingValuePolicy", "ErrorOnMissing")
            settings.Add("PriorMode", "Equal")
            settings.Add("ValidationMode", validation)
            settings.Add("NumberOfFolds", 3)
            settings.Add("HoldoutFraction", 0.25R)
            settings.Add("Stratified", True)
            settings.Add("CovarianceRegularization", 0.00000001R)
        End If
        For Each pair In settings
            handleType.GetProperty(pair.Key).SetValue(info, pair.Value, Nothing)
        Next
        Dim cache = owner.GetField(fieldName, BindingFlags.NonPublic Or BindingFlags.Static).GetValue(Nothing)
        cache.GetType().GetProperty("Item").SetValue(cache, info, New Object() {key})
        Try
            action(key)
        Finally
            Dim remove = cache.GetType().GetMethods().Single(Function(method) method.Name = "TryRemove" AndAlso method.GetParameters().Length = 2)
            remove.Invoke(cache, New Object() {key, Nothing})
        End Try
    End Sub

    Private Shared Function DiscriminantImport(name As String, arguments() As Object) As Boolean
        Dim owner = GetType(MultivariateAnalysisUDFs).Assembly.GetType("BESHStatNG.UdfDataImport", True)
        Return CBool(owner.GetMethod(name, BindingFlags.Static Or BindingFlags.Public Or BindingFlags.NonPublic).Invoke(Nothing, arguments))
    End Function

    <TestMethod>
    Public Sub MissingHandlesPrecedeHeaderAndModelReads()
        Dim probe As New PlanningTextProbe
        For Each name In New String() {"CA_ROW_CONTRIB", "CA_COLUMNS", "CA_COL_COORD", "CA_COL_COS2", "CA_COL_CONTRIB", "MCA_SUMMARY", "MCA_EIGEN", "MCA_BURT", "MCA_INDICATOR", "MCA_CATEGORIES", "MCA_COORD", "MCA_COS2", "MCA_CONTRIB", "DA_SUMMARY", "DA_GROUPSUMMARY"}
            Assert.AreEqual(ExcelError.ExcelErrorNA, GetType(MultivariateAnalysisUDFs).GetMethod(name).Invoke(Nothing, New Object() {"C12 absent", probe}), name)
        Next
        Assert.AreEqual(0, probe.Reads)
    End Sub

    <TestMethod>
    Public Sub CaCallbacksKeepSeparateRowAndColumnMetrics()
        Dim model As New Global.BESHStatNG.Core.Multivariate.CA()
        model.data(New Integer(,) {{8, 2, 1}, {2, 7, 3}, {1, 3, 9}}, New String() {"r", "r", "s"}, New String() {"c", "c", "d"})
        model.Calculate()
        WithDiscriminantHandle("CA", model,
            Sub(key)
                Dim rows = DirectCast(MultivariateAnalysisUDFs.CA_ROW_CONTRIB(key, False), Object(,))
                Dim columns = DirectCast(MultivariateAnalysisUDFs.CA_COLUMNS(key, False), Object(,))
                Dim coord = DirectCast(MultivariateAnalysisUDFs.CA_COL_COORD(key, False), Object(,))
                Dim cos2 = DirectCast(MultivariateAnalysisUDFs.CA_COL_COS2(key, False), Object(,))
                Dim contribution = DirectCast(MultivariateAnalysisUDFs.CA_COL_CONTRIB(key, False), Object(,))
                Assert.AreEqual(model.RowContribution(0)(0), CDbl(rows(0, 1)))
                Assert.AreEqual(model.ColFactors(0)(0), CDbl(coord(0, 1)))
                Assert.AreEqual(model.ColCorr(0)(0), CDbl(cos2(0, 1)))
                Assert.AreEqual(model.ColContribution(0)(0), CDbl(contribution(0, 1)))
                Assert.AreEqual("c", coord(0, 0))
                Assert.AreEqual("c", coord(1, 0))
                Assert.AreEqual(3, columns.GetLength(0))
            End Sub)
    End Sub

    <TestMethod>
    Public Sub McaReportsKeepCategoryOrderAndCacheModel()
        Dim model As New Global.BESHStatNG.Core.Multivariate.CA()
        model.DataMultiple(New String(,) {{"a", "x"}, {"a", "y"}, {"b", "x"}, {"b", "y"}}, New String() {"First", "Second"})
        model.Calculate()
        Dim before = model.Eigenvalues
        WithDiscriminantHandle("MCA", model,
            Sub(key)
                Dim summary = DirectCast(MultivariateAnalysisUDFs.MCA_SUMMARY(" " & key.ToUpperInvariant() & " ", False), Object(,))
                Assert.AreEqual(4, summary(1, 1))
                Assert.AreEqual(2, summary(2, 1))
                Assert.AreEqual(4, summary(3, 1))
                For Each name In New String() {"MCA_EIGEN", "MCA_BURT", "MCA_INDICATOR", "MCA_CATEGORIES", "MCA_COORD", "MCA_COS2", "MCA_CONTRIB"}
                    Assert.IsInstanceOfType(GetType(MultivariateAnalysisUDFs).GetMethod(name).Invoke(Nothing, New Object() {key, False}), GetType(Object(,)), name)
                Next
                Dim coord = DirectCast(MultivariateAnalysisUDFs.MCA_COORD(key, False), Object(,))
                Dim cos2 = DirectCast(MultivariateAnalysisUDFs.MCA_COS2(key, False), Object(,))
                Dim contribution = DirectCast(MultivariateAnalysisUDFs.MCA_CONTRIB(key, False), Object(,))
                Assert.AreEqual(model.ColFactors(0)(0), CDbl(coord(0, 2)))
                Assert.AreEqual(model.ColCorr(0)(0), CDbl(cos2(0, 2)))
                Assert.AreEqual(model.ColContribution(0)(0), CDbl(contribution(0, 2)))
                Assert.AreSame(before, model.Eigenvalues)
            End Sub)
    End Sub

    <TestMethod>
    Public Sub DaSummaryKeepsHostValidationDetailAndGroupReport()
        Dim model As New Global.BESHStatNG.Core.Multivariate.DiscriminantAnalysis()
        model.dataInputs(New Double(,) {{1, 2}, {2, 1}, {3, 3}, {4, 2}, {8, 9}, {9, 8}, {10, 10}, {11, 9}},
            New Object() {"A", "A", "A", "A", "B", "B", "B", "B"},
            New String() {"r1", "r2", "r3", "r4", "r5", "r6", "r7", "r8"}, New String() {"X", "Y"})
        model.settingsInputs()
        model.Fit()
        Dim before = model.TrainingClassification
        WithDiscriminantHandle("DA", model,
            Sub(key)
                Dim summary = DirectCast(MultivariateAnalysisUDFs.DA_SUMMARY(key, False), Object(,))
                Assert.AreEqual(14, summary.GetLength(0))
                Assert.AreEqual(8, summary(4, 1))
                Assert.AreEqual("3 folds; Stratified=True", summary(13, 1))
                Assert.IsInstanceOfType(MultivariateAnalysisUDFs.DA_GROUPSUMMARY(key, False), GetType(Object(,)))
                Assert.AreSame(before, model.TrainingClassification)
            End Sub)
    End Sub

    <TestMethod>
    Public Sub DaModelFailureAndModeFailureBothPrecedeHeader()
        Dim probe As New PlanningTextProbe
        WithDiscriminantHandle("DA", Nothing,
            Sub(key)
                StringAssert.StartsWith(CStr(MultivariateAnalysisUDFs.DA_SUMMARY(key, probe)), "NullReferenceException:")
            End Sub, "not a validation mode")
        WithDiscriminantHandle("DA", New Global.BESHStatNG.Core.Multivariate.DiscriminantAnalysis(),
            Sub(key)
                StringAssert.StartsWith(CStr(MultivariateAnalysisUDFs.DA_SUMMARY(key, probe)), "ArgumentException:")
            End Sub, "not a validation mode")
        Assert.AreEqual(0, probe.Reads)
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub CategoricalImportKeepsExcelSentinelsAndInvariantNumbers(culture As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim arguments As Object() = {New Object(,) {{" First ", ExcelError.ExcelErrorNA}, {1.5R, ExcelEmpty.Value}, {"tail", "z"}}, Nothing, True, Nothing, Nothing}
            Assert.IsTrue(DiscriminantImport("TryGetCategoricalMatrix", arguments))
            Dim data = DirectCast(arguments(3), String(,)), names = DirectCast(arguments(4), String())
            CollectionAssert.AreEqual(New String() {"First", "ExcelErrorNA"}, names)
            Assert.AreEqual("1.5", data(0, 0))
            Assert.AreEqual("", data(0, 1))
            Assert.AreEqual("tail", data(1, 0))
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub VectorsKeepDelimitedPriorityAndNativeNumericErrorPolicy(culture As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim arguments As Object() = {"1,5;2,5", Nothing}
            Assert.IsTrue(DiscriminantImport("TryGetDoubleVector", arguments))
            CollectionAssert.AreEqual(New Double() {15, 25}, DirectCast(arguments(1), Double()))
            arguments = New Object() {"NaN", Nothing}
            Assert.IsTrue(DiscriminantImport("TryGetDoubleVector", arguments))
            Assert.IsTrue(Double.IsNaN(DirectCast(arguments(1), Double())(0)))
            arguments = New Object() {New Object(,) {{Double.NaN}}, New Double() {17}}
            Assert.IsFalse(DiscriminantImport("TryGetDoubleVector", arguments))
            Assert.IsNull(arguments(1))
            arguments = New Object() {New Object(,) {{1, ExcelError.ExcelErrorValue, 3}}, New Double() {17}}
            Assert.IsFalse(DiscriminantImport("TryGetDoubleVector", arguments))
            Assert.IsNull(arguments(1))
            arguments = New Object() {New Object(,) {{" a ", ExcelEmpty.Value, ExcelError.ExcelErrorNA}}, Nothing}
            Assert.IsTrue(DiscriminantImport("TryGetStringVector", arguments))
            CollectionAssert.AreEqual(New String() {"a", "", "ExcelErrorNA"}, DirectCast(arguments(1), String()))
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <TestMethod>
    Public Sub ShippingConsumersCallExactPreparedOwners()
        For Each name In New String() {"MCA_SUMMARY", "DA_SUMMARY"}
            Assert.IsTrue(Calls(GetType(MultivariateAnalysisUDFs).GetMethod(name)).Any(Function(target) target.DeclaringType Is GetType(UdfMultivariateReportPreparation)), name)
        Next
        Dim importer = GetType(MultivariateAnalysisUDFs).Assembly.GetType("BESHStatNG.UdfDataImport", True)
        For Each name In New String() {"TryGetCategoricalMatrix", "TryGetStringVector", "TryGetDoubleVector"}
            Assert.IsTrue(Calls(importer.GetMethod(name, BindingFlags.NonPublic Or BindingFlags.Public Or BindingFlags.Static)).Any(Function(target) target.DeclaringType Is GetType(UdfModelImportPreparation)), name)
        Next
        Assert.IsTrue(GetType(UdfModelImportPreparation).GetMethod("CompleteCategoricalMatrixPrepared").GetParameters()(1).ParameterType.IsByRef)
        Assert.IsTrue(Calls(GetType(MultivariateAnalysisUDFs).GetMethod("DA_SUMMARY")).Any(Function(target) target.Name = "ParseDiscriminantValidationMode"))
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub RocImportKeepsErrorRowsDirectionAndNativeNumberPolicy(culture As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim arguments As Object() = {New Object(,) {{10}, {ExcelError.ExcelErrorValue}, {30}, {40}}, New Object(,) {{1}, {0}, {1}, {0}}, Nothing, "lower", Nothing, Nothing, Nothing, False}
            Assert.IsTrue(DiscriminantImport("TryGetRocInput", arguments))
            Dim values = DirectCast(arguments(4), Double()())
            CollectionAssert.AreEqual(New Double() {-10, -30}, values(0))
            CollectionAssert.AreEqual(New Double() {-40}, values(1))
            Assert.AreEqual("1", arguments(6))
            Assert.AreEqual(True, arguments(7))
            arguments = New Object() {New Object(,) {{"1,5"}, {"2,5"}}, New Object(,) {{1}, {0}}, Nothing, "lower", Nothing, Nothing, Nothing, False}
            Assert.IsTrue(DiscriminantImport("TryGetRocInput", arguments))
            values = DirectCast(arguments(4), Double()())
            CollectionAssert.AreEqual(New Double() {-15}, values(0))
            CollectionAssert.AreEqual(New Double() {-25}, values(1))
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <TestMethod>
    Public Sub FailedAcquisitionRetainsByRefResetAndDirectionPrecedence()
        Dim arguments As Object() = {Nothing, Nothing, Nothing, "lower", New Double()() {New Double() {17}}, "old marker", "old positive", False}
        Assert.IsFalse(DiscriminantImport("TryGetRocInput", arguments))
        Assert.IsNull(arguments(4))
        Assert.IsNull(arguments(5))
        Assert.IsNull(arguments(6))
        Assert.AreEqual(True, arguments(7))
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub ActualPlotConsumersKeepHeadersShapesAndExcelErrors(culture As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim source As Object(,) = {{1}, {2}, {3}, {4}}
            Dim histogram = DirectCast(PlotDataUDFs.HIST_BINS(source), Object(,))
            Assert.AreEqual(3, histogram.GetLength(1))
            Assert.AreEqual("BinMidpoint", histogram(0, 1))
            Dim normal = DirectCast(PlotDataUDFs.HIST_NORMAL(source), Object(,))
            Assert.AreEqual(3, normal.GetLength(1))
            Assert.AreEqual("NormalFrequency", normal(0, 2))
            Dim roc = DirectCast(PlotDataUDFs.ROC_POINTS(New Object(,) {{1}, {2}, {3}, {4}}, New Object(,) {{0}, {0}, {1}, {1}}), Object(,))
            Assert.AreEqual(5, roc.GetLength(1))
            Assert.AreEqual("Threshold", roc(0, 0))
            Dim stats = DirectCast(PlotDataUDFs.ROC_STATS(New Object(,) {{1}, {2}, {3}, {4}}, New Object(,) {{0}, {0}, {1}, {1}}), Object(,))
            Assert.AreEqual(2, stats.GetLength(1))
            Assert.AreEqual("Metric", stats(0, 0))
            Dim curve = DirectCast(PlotDataUDFs.KM_CURVE(New Object(,) {{2}, {5}}, New Object(,) {{1}, {0}}), Object(,))
            Assert.AreEqual(7, curve.GetLength(1))
            Assert.AreEqual("PlotOrder", curve(0, 1))
            Dim calibration = DirectCast(PlotDataUDFs.CALIB_POINTS(New Object(,) {{0}, {1}, {0}, {1}}, New Object(,) {{0.1R}, {0.8R}, {0.3R}, {0.9R}}, 2, "equalwidth"), Object(,))
            Assert.AreEqual(8, calibration.GetLength(1))
            Assert.AreEqual("Bin", calibration(0, 0))
            Assert.AreEqual(ExcelError.ExcelErrorNum, PlotDataUDFs.ROC_POINTS(Nothing, Nothing, Nothing, Nothing, -1))
            Assert.AreEqual(ExcelError.ExcelErrorNum, PlotDataUDFs.KM_CURVE(Nothing, Nothing, Nothing, -1))
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <TestMethod>
    Public Sub AllDaMissingHandlesPrecedeEveryOtherArgument()
        Dim probe As New PlanningTextProbe
        For Each name In New String() {"DA_MEANS", "DA_PREPROCESS", "DA_COVARIANCE", "DA_FUNCTIONS", "DA_CANONICAL", "DA_CANONCOEF", "DA_CENTROIDS", "DA_CONFUSION", "DA_CASEWISE", "DA_PREDICT", "DA_REMOVED"}
            Dim method = GetType(MultivariateAnalysisUDFs).GetMethod(name)
            Dim arguments = Enumerable.Repeat(Of Object)(probe, method.GetParameters().Length).ToArray()
            arguments(0) = "C13 absent"
            Assert.AreEqual(ExcelError.ExcelErrorNA, method.Invoke(Nothing, arguments), name)
        Next
        Assert.AreEqual(0, probe.Reads)
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub DaReportsAndPredictionKeepCacheModelAndSourceRows(culture As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim model As New Global.BESHStatNG.Core.Multivariate.DiscriminantAnalysis()
            model.dataInputs(New Double(,) {{1, 2}, {2, 1}, {3, 3}, {4, 2}, {8, 9}, {9, 8}, {10, 10}, {11, 9}},
                New Object() {"A", "A", "A", "A", "B", "B", "B", "B"},
                New String() {"r1", "r2", "r3", "r4", "r5", "r6", "r7", "r8"}, New String() {"X", "Y"})
            model.settingsInputs()
            model.Fit()
            Dim training = model.TrainingClassification, prepared = model.PreparedData, first = model.GroupStatistics(0)
            WithDiscriminantHandle("DA", model,
                Sub(key)
                    Dim means = DirectCast(MultivariateAnalysisUDFs.DA_MEANS(key, "original", True), Object(,))
                    Assert.AreEqual("Group", means(0, 0))
                    Assert.AreEqual(first.MeanOriginal(0), means(1, 1))
                    Dim covariance = DirectCast(MultivariateAnalysisUDFs.DA_COVARIANCE(key, "a", False), Object(,))
                    Assert.AreEqual(first.CovarianceWorking(0, 0), covariance(0, 1))
                    Dim prediction = DirectCast(MultivariateAnalysisUDFs.DA_PREDICT(key, New Object(,) {{2, 2}, {9, 9}},
                        New Object(,) {{"caseB"}, {"caseA"}}, New Object(,) {{"A"}, {"B"}}, True), Object(,))
                    Assert.AreEqual("caseB", prediction(1, 1))
                    Assert.AreEqual("caseA", prediction(2, 1))
                    Assert.AreEqual("A", prediction(1, 2))
                    Assert.AreEqual("B", prediction(2, 2))
                    Dim probe As New PlanningTextProbe
                    StringAssert.StartsWith(CStr(MultivariateAnalysisUDFs.DA_COVARIANCE(key, "absent", probe)), "ArgumentException:")
                    StringAssert.StartsWith(CStr(MultivariateAnalysisUDFs.DA_CONFUSION(key, "bad source", probe)), "ArgumentException:")
                    Assert.AreEqual(0, probe.Reads)
                    Assert.AreSame(training, model.TrainingClassification)
                    Assert.AreSame(prepared, model.PreparedData)
                    Assert.AreSame(first, model.GroupStatistics(0))
                End Sub)
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <TestMethod>
    Public Sub CachedDaOutputsKeepLegacyShapeWithAlignedValidationPosteriors()
        Const tolerance As Double = 1.0E-12
        Dim model As New Global.BESHStatNG.Core.Multivariate.DiscriminantAnalysis()
        model.dataInputs(New Double(,) {{-2.0}, {0.0}, {-1.0}, {1.0}, {0.0}, {2.0}},
            {"A", "B", "A", "B", "A", "B"}, arVarNames:={"X"})
        model.settingsInputs(priorMode:=Global.BESHStatNG.Core.Multivariate.DiscriminantPriorMode.Equal, covarianceRegularization:=0)
        model.validationInputs(Global.BESHStatNG.Core.Multivariate.DiscriminantValidationMode.LeaveOneOut)
        model.Fit()
        WithDiscriminantHandle("DA", model,
            Sub(key)
                Dim training = DirectCast(MultivariateAnalysisUDFs.DA_CONFUSION(key, "training", True), Object(,))
                Assert.AreEqual("Observed", training(0, 0))
                Assert.AreEqual(3.0, CDbl(training(1, 1)), tolerance)
                Assert.AreEqual(0.0, CDbl(training(1, 2)), tolerance)
                Assert.AreEqual(1.0, CDbl(training(2, 1)), tolerance)
                Assert.AreEqual(2.0, CDbl(training(2, 2)), tolerance)
                Dim held = DirectCast(MultivariateAnalysisUDFs.DA_CASEWISE(key, "validation", 1, False), Object(,))
                Assert.AreEqual(1, held.GetLength(0))
                Assert.AreEqual(9, held.GetLength(1))
                Assert.AreEqual(1, CInt(held(0, 0)))
                Assert.AreEqual("A", held(0, 3))
                Assert.AreEqual(0.9828759666842724, CDbl(held(0, 4)), tolerance)
                Assert.AreEqual(CDbl(held(0, 4)), CDbl(held(0, 5)), tolerance)
                Assert.AreEqual(2.7, CDbl(held(0, 7)), tolerance)
                Assert.AreEqual(10.8, CDbl(held(0, 8)), tolerance)
                Dim result = DirectCast(MultivariateAnalysisUDFs.DA_PREDICT(key, New Object(,) {{0.0}, {2.0}},
                    New Object(,) {{"zero"}, {"two"}}, New Object(,) {{"B"}, {"B"}}, True), Object(,))
                Assert.AreEqual("zero", result(1, 1))
                Assert.AreEqual("B", result(1, 2))
                Assert.AreEqual("A", result(1, 3))
                Assert.AreEqual(0.5, CDbl(result(1, 4)), tolerance)
                Assert.AreEqual("B", result(2, 3))
            End Sub, validation:="LeaveOneOut", predictorNames:={"X"})
    End Sub

    <TestMethod>
    Public Sub PublicDaFitPreservesTranslatedDecisionsAndCanonicalSpills()
        Const origin As Double = 1.0E9
        Const tolerance As Double = 1.0E-10
        Dim predictors As Object(,) = {{origin - 2.0}, {origin}, {origin - 1.0}, {origin + 1.0}, {origin}, {origin + 2.0}}
        Dim groups As Object(,) = {{"A"}, {"B"}, {"A"}, {"B"}, {"A"}, {"B"}}
        Dim fit = MultivariateAnalysisUDFs.DA_FIT(predictors, groups, varNames:="Reading", priorMode:="equal",
            covarianceRegularization:=0.0, validationMode:="leaveoneout")
        Assert.IsInstanceOfType(fit, GetType(String))
        Dim handle = DirectCast(fit, String)
        StringAssert.StartsWith(handle, "DA:")
        Try
            Dim training = DirectCast(MultivariateAnalysisUDFs.DA_CASEWISE(handle, "training", includeHeader:=True), Object(,))
            Assert.AreEqual(7, training.GetLength(0))
            Assert.AreEqual(9, training.GetLength(1))
            CollectionAssert.AreEqual({"A", "A", "A", "B", "A", "B"},
                Enumerable.Range(1, 6).Select(Function(row) CStr(training(row, 3))).ToArray())
            Assert.AreEqual(1.0 / (1.0 + Math.Exp(-4.0)), CDbl(training(1, 4)), tolerance)
            Assert.AreEqual(0.5, CDbl(training(2, 4)), tolerance)

            Dim held = DirectCast(MultivariateAnalysisUDFs.DA_CASEWISE(handle, "validation", 1, False), Object(,))
            Assert.AreEqual(1, held.GetLength(0))
            Assert.AreEqual(9, held.GetLength(1))
            Assert.AreEqual(1, CInt(held(0, 0)))
            Assert.AreEqual("A", held(0, 3))
            Assert.AreEqual(0.9828759666842724, CDbl(held(0, 4)), tolerance)
            Assert.AreEqual(CDbl(held(0, 4)), CDbl(held(0, 5)), tolerance)
            Assert.AreEqual(2.7, CDbl(held(0, 7)), tolerance)
            Assert.AreEqual(10.8, CDbl(held(0, 8)), tolerance)

            Dim confusion = DirectCast(MultivariateAnalysisUDFs.DA_CONFUSION(handle, "training", True), Object(,))
            Assert.AreEqual("Observed", confusion(0, 0))
            Assert.AreEqual("A", confusion(1, 0))
            Assert.AreEqual("B", confusion(2, 0))
            Assert.AreEqual(3.0, CDbl(confusion(1, 1)), tolerance)
            Assert.AreEqual(0.0, CDbl(confusion(1, 2)), tolerance)
            Assert.AreEqual(1.0, CDbl(confusion(2, 1)), tolerance)
            Assert.AreEqual(2.0, CDbl(confusion(2, 2)), tolerance)

            Dim prediction = DirectCast(MultivariateAnalysisUDFs.DA_PREDICT(handle, New Object(,) {{origin}, {origin + 2.0}},
                New Object(,) {{"zero"}, {"two"}}, New Object(,) {{"B"}, {"B"}}, True), Object(,))
            Assert.AreEqual(3, prediction.GetLength(0))
            Assert.AreEqual(9, prediction.GetLength(1))
            Assert.AreEqual("zero", prediction(1, 1))
            Assert.AreEqual("B", prediction(1, 2))
            Assert.AreEqual("A", prediction(1, 3))
            Assert.AreEqual(0.5, CDbl(prediction(1, 4)), tolerance)
            Assert.AreEqual("B", prediction(2, 3))
            Assert.AreEqual(1.0 / (1.0 + Math.Exp(-4.0)), CDbl(prediction(2, 4)), tolerance)

            Dim canonical = DirectCast(MultivariateAnalysisUDFs.DA_CANONICAL(handle, True), Object(,))
            Assert.AreEqual(2, canonical.GetLength(0))
            Assert.AreEqual(5, canonical.GetLength(1))
            Assert.AreEqual("WilksLambda(step-down)", canonical(0, 4))
            Assert.AreEqual(1.5, CDbl(canonical(1, 1)), tolerance)
            Assert.AreEqual(Math.Sqrt(3.0 / 5.0), CDbl(canonical(1, 2)), tolerance)
            Assert.AreEqual(1.0, CDbl(canonical(1, 3)), tolerance)
            Assert.AreEqual(2.0 / 5.0, CDbl(canonical(1, 4)), tolerance)

            Dim coefficients = DirectCast(MultivariateAnalysisUDFs.DA_CANONCOEF(handle, True), Object(,))
            Assert.AreEqual(2, coefficients.GetLength(0))
            Assert.AreEqual(2, coefficients.GetLength(1))
            Assert.AreEqual("Reading", coefficients(1, 0))
            Dim coefficient = CDbl(coefficients(1, 1))
            Assert.AreEqual(1.0, Math.Abs(coefficient), tolerance)
            Dim centroids = DirectCast(MultivariateAnalysisUDFs.DA_CENTROIDS(handle, True), Object(,))
            Assert.AreEqual(3, centroids.GetLength(0))
            Assert.AreEqual(2, centroids.GetLength(1))
            Assert.AreEqual("A", centroids(1, 0))
            Assert.AreEqual("B", centroids(2, 0))
            Assert.AreEqual(coefficient * (origin - 1.0), CDbl(centroids(1, 1)), tolerance)
            Assert.AreEqual(coefficient * (origin + 1.0), CDbl(centroids(2, 1)), tolerance)
        Finally
            Assert.AreEqual(True, MultivariateAnalysisUDFs.DA_DROP(handle))
        End Try
    End Sub

    <TestMethod>
    Public Sub PublicDaPredictKeepsPosteriorAcrossOrthogonalMagnitude()
        Const tolerance As Double = 1.0E-10
        Const probabilityBAtOne As Double = 0.8807970779778823
        Const probabilityBAtMinusOne As Double = 0.11920292202211755
        Dim predictors As Object(,) = {{-2.0, -1.0}, {-2.0, 1.0}, {0.0, -1.0}, {0.0, 1.0}, {-1.0, 0.0},
            {0.0, -1.0}, {0.0, 1.0}, {2.0, -1.0}, {2.0, 1.0}, {1.0, 0.0}}
        Dim groups As Object(,) = {{"A"}, {"A"}, {"A"}, {"A"}, {"A"}, {"B"}, {"B"}, {"B"}, {"B"}, {"B"}}
        Dim fit = MultivariateAnalysisUDFs.DA_FIT(predictors, groups, varNames:="X,Y", method:="linear",
            standardization:="none", priorMode:="equal", covarianceRegularization:=0.0, validationMode:="none")
        Assert.IsInstanceOfType(fit, GetType(String))
        Dim handle = DirectCast(fit, String)
        StringAssert.StartsWith(handle, "DA:")

        Dim query As Object(,) = {{1.0, 0.0}, {1.0, 1.0E8}, {1.0, 2.0E8}, {1.0, 1.0E9}, {-1.0, 1.0E9}, {0.0, 1.0E9}}
        Dim labels As Object(,) = {{"origin"}, {"Y=1e8"}, {"Y=2e8"}, {"Y=1e9"}, {"opposite X"}, {"tie"}}
        Try
            'The two within-class scatters each equal 4 I. Eight pooled
            'degrees of freedom give covariance I and zero effective ridge.
            Dim pooled = DirectCast(MultivariateAnalysisUDFs.DA_COVARIANCE(handle, includeHeader:=True), Object(,))
            Assert.AreEqual(3, pooled.GetLength(0))
            Assert.AreEqual(3, pooled.GetLength(1))
            Assert.AreEqual("X", pooled(1, 0))
            Assert.AreEqual("Y", pooled(2, 0))
            Assert.AreEqual(1.0, CDbl(pooled(1, 1)), tolerance)
            Assert.AreEqual(0.0, CDbl(pooled(1, 2)), tolerance)
            Assert.AreEqual(0.0, CDbl(pooled(2, 1)), tolerance)
            Assert.AreEqual(1.0, CDbl(pooled(2, 2)), tolerance)

            Dim prediction = DirectCast(MultivariateAnalysisUDFs.DA_PREDICT(handle, query, labels, includeHeader:=True), Object(,))
            Assert.AreEqual(7, prediction.GetLength(0))
            Assert.AreEqual(9, prediction.GetLength(1))
            CollectionAssert.AreEqual({"Row", "Label", "Actual", "Predicted", "Assigned Posterior",
                "Posterior[A]", "Posterior[B]", "Distance2[A]", "Distance2[B]"},
                Enumerable.Range(0, 9).Select(Function(column) CStr(prediction(0, column))).ToArray())

            'With means (-1,0) and (1,0), equal priors and identity covariance,
            'the difference B minus A is 2 X for every finite Y in this fixture.
            Dim expectedClass = {"B", "B", "B", "B", "A", "A"}
            Dim expectedB = {probabilityBAtOne, probabilityBAtOne, probabilityBAtOne, probabilityBAtOne,
                probabilityBAtMinusOne, 0.5}
            For index As Integer = 0 To expectedClass.Length - 1
                Dim row = index + 1
                Dim probabilityB = expectedB(index)
                Assert.AreEqual(row, CInt(prediction(row, 0)))
                Assert.AreEqual(labels(index, 0), prediction(row, 1))
                Assert.AreEqual(expectedClass(index), prediction(row, 3))
                Assert.AreEqual(If(expectedClass(index) = "B", probabilityB, 1.0 - probabilityB),
                    CDbl(prediction(row, 4)), tolerance)
                Assert.AreEqual(1.0 - probabilityB, CDbl(prediction(row, 5)), tolerance)
                Assert.AreEqual(probabilityB, CDbl(prediction(row, 6)), tolerance)
            Next

            Assert.AreEqual(4.0, CDbl(prediction(1, 7)), tolerance)
            Assert.AreEqual(0.0, CDbl(prediction(1, 8)), tolerance)
            Assert.AreEqual(1.0E18, CDbl(prediction(4, 7)))
            Assert.AreEqual(CDbl(prediction(4, 7)), CDbl(prediction(4, 8)))

            Dim noHeader = DirectCast(MultivariateAnalysisUDFs.DA_PREDICT(handle, query, labels, includeHeader:=False), Object(,))
            Assert.AreEqual(6, noHeader.GetLength(0))
            Assert.AreEqual(9, noHeader.GetLength(1))
            Assert.AreEqual("Y=1e9", noHeader(3, 1))
            Assert.AreEqual("B", noHeader(3, 3))
            Assert.AreEqual(probabilityBAtOne, CDbl(noHeader(3, 6)), tolerance)
        Finally
            Assert.AreEqual(True, MultivariateAnalysisUDFs.DA_DROP(handle))
        End Try
        Dim gate As New PlanningTextProbe
        Assert.AreEqual(ExcelError.ExcelErrorNA, MultivariateAnalysisUDFs.DA_PREDICT(handle, query, includeHeader:=gate))
        Assert.AreEqual(0, gate.Reads)
    End Sub

    <TestMethod>
    Public Sub PublicDaFitKeepsNearbyClassesDistinctWithDistantFirstClass()
        Const tolerance As Double = 1.0E-12
        Const probabilityCAtOne As Double = 0.8807970779778823
        Const probabilityCAtMinusOne As Double = 0.11920292202211755
        Dim predictors As Object(,) = {{999999999.0}, {1000000000.0}, {1000000001.0},
            {-2.0}, {-1.0}, {0.0}, {0.0}, {1.0}, {2.0}}
        Dim groups As Object(,) = {{"A"}, {"A"}, {"A"}, {"B"}, {"B"}, {"B"}, {"C"}, {"C"}, {"C"}}
        Dim labels As Object(,) = {{"A1"}, {"A2"}, {"A3"}, {"B1"}, {"B2"}, {"B3"}, {"C1"}, {"C2"}, {"C3"}}
        Dim fit = MultivariateAnalysisUDFs.DA_FIT(predictors, groups, varNames:="X", rowLabels:=labels,
            method:="linear", standardization:="none", priorMode:="equal", covarianceRegularization:=0.0,
            validationMode:="none")
        Assert.IsInstanceOfType(fit, GetType(String))
        Dim handle = DirectCast(fit, String)
        StringAssert.StartsWith(handle, "DA:")
        Try
            Dim training = DirectCast(MultivariateAnalysisUDFs.DA_CASEWISE(handle, "training", includeHeader:=True), Object(,))
            Assert.AreEqual(10, training.GetLength(0))
            Assert.AreEqual(11, training.GetLength(1))
            CollectionAssert.AreEqual({"Row", "Label", "Actual", "Predicted", "Assigned Posterior",
                "Posterior[A]", "Posterior[B]", "Posterior[C]", "Distance2[A]", "Distance2[B]", "Distance2[C]"},
                Enumerable.Range(0, 11).Select(Function(column) CStr(training(0, column))).ToArray())
            CollectionAssert.AreEqual({"A", "A", "A", "B", "B", "B", "B", "C", "C"},
                Enumerable.Range(1, 9).Select(Function(row) CStr(training(row, 3))).ToArray())
            Assert.AreEqual(8, CInt(training(8, 0)))
            Assert.AreEqual("C2", training(8, 1))
            Assert.AreEqual("C", training(8, 2))
            Assert.AreEqual(1.0, CDbl(training(2, 4)), tolerance)
            Assert.AreEqual(probabilityCAtMinusOne, CDbl(training(5, 7)), tolerance)
            Assert.AreEqual(0.5, CDbl(training(6, 4)), tolerance)
            Assert.AreEqual(0.5, CDbl(training(6, 7)), tolerance)
            Assert.AreEqual(probabilityCAtOne, CDbl(training(8, 4)), tolerance)
            Assert.AreEqual(probabilityCAtMinusOne, CDbl(training(8, 6)), tolerance)
            Assert.AreEqual(probabilityCAtOne, CDbl(training(8, 7)), tolerance)
            Assert.IsTrue(CDbl(training(8, 5)) < tolerance)
            Assert.IsInstanceOfType(training(8, 8), GetType(Double))
            Assert.AreEqual(4.0, CDbl(training(8, 9)), tolerance)
            Assert.AreEqual(0.0, CDbl(training(8, 10)), tolerance)

            Dim confusion = DirectCast(MultivariateAnalysisUDFs.DA_CONFUSION(handle, "training", True), Object(,))
            Assert.AreEqual(6, confusion.GetLength(0))
            Assert.AreEqual(7, confusion.GetLength(1))
            CollectionAssert.AreEqual({"A", "B", "C"},
                Enumerable.Range(1, 3).Select(Function(index) CStr(confusion(0, index))).ToArray())
            CollectionAssert.AreEqual({"A", "B", "C"},
                Enumerable.Range(1, 3).Select(Function(index) CStr(confusion(index, 0))).ToArray())
            Dim counts As Double() = {3, 0, 0, 0, 3, 0, 0, 1, 2}
            For index As Integer = 0 To counts.Length - 1
                Assert.AreEqual(counts(index), CDbl(confusion(1 + index \ 3, 1 + index Mod 3)), tolerance)
            Next
            Assert.AreEqual(800.0 / 9.0, CDbl(confusion(5, 6)), tolerance)

            Dim query As Object(,) = {{1.0}, {-1.0}, {0.0}, {1000000000.0}}
            Dim queryLabels As Object(,) = {{"right"}, {"left"}, {"tie"}, {"distant"}}
            Dim prediction = DirectCast(MultivariateAnalysisUDFs.DA_PREDICT(handle, query, queryLabels,
                includeHeader:=True), Object(,))
            Assert.AreEqual(5, prediction.GetLength(0))
            Assert.AreEqual(11, prediction.GetLength(1))
            CollectionAssert.AreEqual({"C", "B", "B", "A"},
                Enumerable.Range(1, 4).Select(Function(row) CStr(prediction(row, 3))).ToArray())
            Assert.AreEqual("right", prediction(1, 1))
            Assert.AreEqual("distant", prediction(4, 1))
            Assert.IsTrue(CDbl(prediction(1, 5)) < tolerance)
            Assert.AreEqual(probabilityCAtOne, CDbl(prediction(1, 4)), tolerance)
            Assert.AreEqual(probabilityCAtMinusOne, CDbl(prediction(1, 6)), tolerance)
            Assert.AreEqual(probabilityCAtOne, CDbl(prediction(1, 7)), tolerance)
            Assert.AreEqual(1.0, CDbl(prediction(1, 5)) + CDbl(prediction(1, 6)) + CDbl(prediction(1, 7)), tolerance)
            Assert.AreEqual(probabilityCAtMinusOne, CDbl(prediction(2, 7)), tolerance)
            Assert.AreEqual(0.5, CDbl(prediction(3, 4)), tolerance)
            Assert.AreEqual(0.5, CDbl(prediction(3, 7)), tolerance)
            Assert.AreEqual(1.0, CDbl(prediction(4, 4)), tolerance)
        Finally
            Assert.AreEqual(True, MultivariateAnalysisUDFs.DA_DROP(handle))
        End Try
    End Sub

    <DataTestMethod>
    <DataRow("BESHStatNG.WorksheetFunctions.MultivariateAnalysisUDFs", "FindWrappedDiscriminantTable", "BESHStatNG.Excel.Common.MultivariateAnalysisUDFsReports")>
    <DataRow("BESHStatNG.WorksheetFunctions.MultivariateAnalysisUDFs", "DA_COVARIANCE", "BESHStatNG.Excel.Common.MultivariateAnalysisUDFsReports")>
    <DataRow("BESHStatNG.WorksheetFunctions.PlotDataUDFs", "HIST_BINS", "BESHStatNG.Excel.Common.PlotDataUDFsReports")>
    <DataRow("BESHStatNG.WorksheetFunctions.PlotDataUDFs", "HIST_NORMAL", "BESHStatNG.Excel.Common.PlotDataUDFsReports")>
    <DataRow("BESHStatNG.WorksheetFunctions.PlotDataUDFs", "BuildKaplanMeierStepTable", "BESHStatNG.Excel.Common.PlotDataUDFsReports")>
    <DataRow("BESHStatNG.WorksheetFunctions.PlotDataUDFs", "StackHomogeneousTables", "BESHStatNG.Excel.Common.PlotDataUDFsReports")>
    <DataRow("BESHStatNG.UdfDataImport", "TryGetRocInput", "BESHStatNG.Excel.Common.UdfPlotDataPreparation")>
    <DataRow("BESHStatNG.UdfDataImport", "TryGetSurvivalRecords", "BESHStatNG.Excel.Common.UdfPlotDataPreparation")>
    Public Sub ShippingBodiesBindActualPreparedOwners(owner As String, name As String, portable As String)
        Dim assembly = GetType(MultivariateAnalysisUDFs).Assembly
        Dim declaringType = assembly.GetType(owner, True)
        Dim method As MethodInfo
        If owner = GetType(PlotDataUDFs).FullName AndAlso (name = "HIST_BINS" OrElse name = "HIST_NORMAL") Then
            method = declaringType.GetMethods(BindingFlags.Static Or BindingFlags.Public).
                Single(Function(candidate) candidate.Name = name AndAlso candidate.IsDefined(GetType(ExcelFunctionAttribute), False))
        Else
            method = declaringType.GetMethod(name, BindingFlags.Static Or BindingFlags.Public Or BindingFlags.NonPublic)
        End If
        Assert.IsTrue(Calls(method).Any(Function(target) target.DeclaringType.FullName = portable), name)
        Assert.IsTrue(GetType(UdfPlotFiniteDoubleReader).GetMethod("Invoke").GetParameters()(1).ParameterType.IsByRef)
        Assert.IsTrue(GetType(UdfPlotStatusReader).GetMethod("Invoke").GetParameters()(1).ParameterType.IsByRef)
    End Sub


    Private Delegate Function PropensityScoreGuess(cells As Object(,), explicitPositive As Object, ByRef label As String) As Boolean
    Private Shared PropensityScoreLabel As String
    Private Class PropensityScoreCell
        Public Reads As Integer
        Public Value As String = ""
        Public Failure As Exception
        Public Overrides Function ToString() As String
            Reads += 1
            PropensityScoreLabel = "converted"
            If Failure IsNot Nothing Then Throw Failure
            Return Value
        End Function
    End Class

    Private Shared Function PropensityScoreNativeGuess() As PropensityScoreGuess
        Dim owner = GetType(MultivariateAnalysisUDFs).Assembly.GetType("BESHStatNG.UdfDataImport", True)
        Dim method = owner.GetMethod("GuessPositiveClass", BindingFlags.Static Or BindingFlags.NonPublic)
        Dim emitted As New DynamicMethod("CurrentOnlyContinuation14Guess", GetType(Boolean),
            New Type() {GetType(Object(,)), GetType(Object), GetType(String).MakeByRefType()}, GetType(UdfPreparationAdapterTests).Module, True)
        Dim il = emitted.GetILGenerator()
        il.Emit(Global.System.Reflection.Emit.OpCodes.Ldarg_0) : il.Emit(Global.System.Reflection.Emit.OpCodes.Ldarg_1) : il.Emit(Global.System.Reflection.Emit.OpCodes.Ldarg_2)
        il.Emit(Global.System.Reflection.Emit.OpCodes.Call, method) : il.Emit(Global.System.Reflection.Emit.OpCodes.Ret)
        Return DirectCast(emitted.CreateDelegate(GetType(PropensityScoreGuess)), PropensityScoreGuess)
    End Function

    <DataTestMethod, DoNotParallelize, DataRow("", False), DataRow("sk-SK", False), DataRow("", True), DataRow("sk-SK", True)>
    Public Sub ActualNativeAliasIsRetainedOnFalse(culture As String, whitespace As Boolean)
        Dim oldCulture = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim cell As New PropensityScoreCell With {.Value = If(whitespace, " ", "")}
            PropensityScoreLabel = "before"
            Assert.IsFalse(PropensityScoreNativeGuess()(New Object(,) {{"red"}, {"green"}, {"blue"}}, cell, PropensityScoreLabel))
            Assert.AreEqual("converted", PropensityScoreLabel)
            Assert.AreEqual(1, cell.Reads)
        Finally
            CultureInfo.CurrentCulture = oldCulture
        End Try
    End Sub

    <TestMethod, DoNotParallelize>
    Public Sub NativeFailureKeepsConversionEffectsAndExactException()
        Dim expected As New InvalidOperationException("conversion exception"), cell As New PropensityScoreCell With {.Failure = expected}
        Dim guess = PropensityScoreNativeGuess()
        PropensityScoreLabel = "before"
        Dim actual = Assert.ThrowsException(Of InvalidOperationException)(Sub() guess(Nothing, cell, PropensityScoreLabel))
        Assert.AreSame(expected, actual)
        Assert.AreEqual("converted", PropensityScoreLabel)
        Assert.AreEqual(1, cell.Reads)
        PropensityScoreLabel = "before"
        Assert.ThrowsException(Of NullReferenceException)(Sub() guess(Nothing, Nothing, PropensityScoreLabel))
        Assert.IsNull(PropensityScoreLabel)
    End Sub

    <TestMethod, DoNotParallelize>
    Public Sub NativeStatusConversionAndLowerBoundsKeepAlias()
        Dim guess = PropensityScoreNativeGuess(), explicitCell As New PropensityScoreCell(), statusCell As New PropensityScoreCell With {.Value = "red"}
        PropensityScoreLabel = "before"
        Assert.IsFalse(guess(New Object(,) {{statusCell}, {"green"}, {"blue"}}, explicitCell, PropensityScoreLabel))
        Assert.AreEqual("converted", PropensityScoreLabel)
        Assert.IsTrue(statusCell.Reads >= 1)
        Dim cells = DirectCast(Array.CreateInstance(GetType(Object), New Integer() {1, 1}, New Integer() {1, 1}), Object(,))
        PropensityScoreLabel = "before"
        Assert.ThrowsException(Of IndexOutOfRangeException)(Sub() guess(cells, explicitCell, PropensityScoreLabel))
        Assert.AreEqual("converted", PropensityScoreLabel)
    End Sub

    <DataTestMethod, DoNotParallelize, DataRow(""), DataRow("sk-SK")>
    Public Sub NativeBinaryAndExplicitErrorsKeepPolicy(culture As String)
        Dim oldCulture = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim guess = PropensityScoreNativeGuess()
            Assert.IsTrue(guess(New Object(,) {{0}, {1}, {ExcelError.ExcelErrorNA}}, "event", PropensityScoreLabel))
            Assert.AreEqual("event", PropensityScoreLabel)
            Assert.IsTrue(guess(New Object(,) {{0}, {1}}, Nothing, PropensityScoreLabel))
            Assert.AreEqual("1", PropensityScoreLabel)
            Assert.IsTrue(guess(New Object(,) {{"no"}, {"yes"}}, ExcelError.ExcelErrorValue, PropensityScoreLabel))
            Assert.AreEqual("ExcelErrorValue", PropensityScoreLabel)
        Finally
            CultureInfo.CurrentCulture = oldCulture
        End Try
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub PsmNativeOptionsKeepCoercionAndDiagnosticPrecedence(culture As String)
        Dim oldCulture = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim method = GetType(PropensityScoreUDFs).GetMethod("BuildFitOptions", BindingFlags.NonPublic Or BindingFlags.Static)
            Dim options = DirectCast(method.Invoke(Nothing, New Object() {"matching", "ATT", "supplied", "ratio=4;seed=7", "ratio=2"}), Global.BESHStatNG.Core.CausalInference.PsmComprehensiveFitOptions)
            Assert.AreEqual(2, options.StandardOptions.MatchingRatio)
            Assert.AreEqual(7, options.StandardOptions.RandomSeed)
            Assert.AreEqual(Global.BESHStatNG.Core.CausalInference.PsmScoreMethod.Supplied, options.StandardOptions.ScoreMethod)
            options = DirectCast(method.Invoke(Nothing, New Object() {"optimal", Nothing, Nothing, "ratio=4;replacement=true", Nothing}), Global.BESHStatNG.Core.CausalInference.PsmComprehensiveFitOptions)
            Assert.AreEqual(1, options.StandardOptions.MatchingRatio)
            Assert.IsFalse(options.StandardOptions.WithReplacement)
            Dim invalid As New PropensityScoreCell With {.Failure = New InvalidOperationException("method conversion first")}
            Dim caught = Assert.ThrowsException(Of TargetInvocationException)(Sub() method.Invoke(Nothing, New Object() {invalid, Nothing, Nothing, Nothing, Nothing}))
            Assert.AreSame(invalid.Failure, caught.InnerException)
        Finally
            CultureInfo.CurrentCulture = oldCulture
        End Try
    End Sub

    <TestMethod>
    Public Sub PsmUnknownTableDoesNotReadMissingHandleState()
        Dim method = GetType(PropensityScoreUDFs).GetMethod("ResolveNamedTable", BindingFlags.NonPublic Or BindingFlags.Static)
        Dim table = DirectCast(method.Invoke(Nothing, New Object() {Nothing, "unknown"}), Object(,))
        Assert.AreEqual("Unknown PSM table: unknown", table(0, 0))
        Assert.AreEqual(1, table.GetLength(0))
        Dim failure = Assert.ThrowsException(Of TargetInvocationException)(Sub() method.Invoke(Nothing, New Object() {Nothing, "summary"}))
        Assert.IsInstanceOfType(failure.InnerException, GetType(NullReferenceException))
    End Sub

    <TestMethod, DoNotParallelize>
    Public Sub PsmHandleAlphaCacheReferenceAndSpecificCleanup()
        Dim owner = GetType(PropensityScoreUDFs), nested = owner.GetNestedType("PsmUdfHandle", BindingFlags.NonPublic)
        Dim value = Activator.CreateInstance(nested, True)
        Assert.AreEqual(0.05R, DirectCast(nested.GetProperty("Alpha").GetValue(value), Double))
        nested.GetProperty("Alpha").SetValue(value, 0.2R)
        Dim cache = DirectCast(owner.GetField("_psmCache", BindingFlags.NonPublic Or BindingFlags.Static).GetValue(Nothing), System.Collections.IDictionary)
        Dim key As String = "PSM:" & Guid.NewGuid().ToString("N")
        cache.Add(key, value)
        Try
            Dim find = owner.GetMethod("TryGetPsmHandle", BindingFlags.NonPublic Or BindingFlags.Static), args = New Object() {key.ToUpperInvariant(), Nothing}
            Assert.AreEqual(True, find.Invoke(Nothing, args))
            Assert.AreSame(value, args(1))
            Assert.AreEqual(0.2R, DirectCast(nested.GetProperty("Alpha").GetValue(args(1)), Double))
            Dim absent = New Object() {ExcelError.ExcelErrorValue, value}
            Assert.AreEqual(False, find.Invoke(Nothing, absent))
            Assert.IsNull(absent(1))
            Assert.AreEqual(True, PropensityScoreUDFs.PS_CLEANUP(key))
            Assert.AreEqual(False, PropensityScoreUDFs.PS_CLEANUP(key))
        Finally
            If cache.Contains(key) Then cache.Remove(key)
        End Try
    End Sub

    <DataTestMethod>
    <DataRow("BESHStatNG.UdfDataImport", "GuessPositiveClass", "BESHStatNG.Excel.Common.UdfClassLabelPreparation")>
    <DataRow("BESHStatNG.UdfDataImport", "TryGetPsmData", "BESHStatNG.Excel.Common.UdfPsmDataPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.PropensityScoreUDFs", "BuildFitOptions", "BESHStatNG.Excel.Common.UdfPsmDataPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.PropensityScoreUDFs", "ResolveNamedTable", "BESHStatNG.Excel.Common.UdfPsmDataPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.PropensityScoreUDFs", "DataImportSummaryTable", "BESHStatNG.Excel.Common.UdfPsmDataPreparation")>
    Public Sub ShippingConsumersReachActualPreparedApis(owner As String, name As String, prepared As String)
        Dim method = GetType(PropensityScoreUDFs).Assembly.GetType(owner, True).GetMethod(name, BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Static)
        Assert.IsTrue(Calls(method).Any(Function(target) target.DeclaringType.FullName = prepared))
    End Sub

    <DataTestMethod, DataRow(False), DataRow(True)>
    Public Sub CoxSummaryTestsHandleAlphaAndDropBoundaries(header As Boolean)
        Dim owner = GetType(CoxUDFs), nested = owner.GetNestedType("CoxModelHandle", BindingFlags.NonPublic)
        Dim handle = Activator.CreateInstance(nested, True)
        Dim result As New Global.BESHStatNG.Core.CoxResult With {
            .Coefficients = New Double() {1}, .VarCov = New Double(,) {{1}},
            .LogLikelihoodNull = -10, .LogLikelihood = -8, .Iterations = 3, .Converged = True}
        nested.GetProperty("Result").SetValue(handle, result)
        nested.GetProperty("VarNames").SetValue(handle, New String() {"Dose"})
        Dim cache = DirectCast(owner.GetField("_coxCache", BindingFlags.NonPublic Or BindingFlags.Static).GetValue(Nothing), System.Collections.IDictionary)
        Dim key = "COX:" & Guid.NewGuid().ToString("N")
        cache.Add(key, handle)
        Try
            Assert.AreEqual(ExcelError.ExcelErrorValue, CoxUDFs.COX_SUMMARY("", Nothing, -1))
            Assert.AreEqual(ExcelError.ExcelErrorNA, CoxUDFs.COX_SUMMARY("absent", Nothing, -1))
            Assert.AreEqual(ExcelError.ExcelErrorNum, CoxUDFs.COX_SUMMARY(key, Nothing, -1))
            Dim summary = DirectCast(CoxUDFs.COX_SUMMARY(key.ToUpperInvariant(), header, 0.1R), Object(,))
            Assert.AreEqual(If(header, 2, 1), summary.GetLength(0))
            Assert.AreEqual("Dose", summary(If(header, 1, 0), 0))
            Dim tests = DirectCast(CoxUDFs.COX_TESTS(key, header), Object(,))
            Assert.AreEqual(If(header, 7, 5), tests.GetLength(0))
            Assert.AreEqual("Likelihood-ratio chi-square", tests(If(header, 1, 0), 0))
            result.Coefficients = New Double() {}
            Assert.AreEqual("Invalid coefficient vector length.", CoxUDFs.COX_TESTS(key, header))
            Assert.AreEqual(True, CoxUDFs.COX_DROP(key))
            Assert.AreEqual(ExcelError.ExcelErrorNA, CoxUDFs.COX_SUMMARY(key))
        Finally
            If cache.Contains(key) Then cache.Remove(key)
        End Try
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub GeeSummaryTestsKeepNativeCacheAndInvariantLabels(culture As String)
        Dim previous = CultureInfo.CurrentCulture
        Dim owner = GetType(GEEUDFs), nested = owner.GetNestedType("GeeHandle", BindingFlags.NonPublic)
        Dim handle = Activator.CreateInstance(nested, True)
        Dim model As New Global.BESHStatNG.Core.GEE(Nothing, Nothing, Nothing)
        model.results = New Global.BESHStatNG.Core.LMresult With {
            .Coeffs_est = New Double() {1, 2}, .Coeffs_SEs = New Double() {1, 1},
            .ModelTableLabels = New String() {"QIC"}, .ModelTableVals = New Object(,) {{12.0R}}}
        nested.GetProperty("Model").SetValue(handle, model)
        nested.GetProperty("VarNames").SetValue(handle, New String() {"Dose"})
        nested.GetProperty("Alpha").SetValue(handle, 0.055R)
        Dim cache = DirectCast(owner.GetField("_geeCache", BindingFlags.NonPublic Or BindingFlags.Static).GetValue(Nothing), System.Collections.IDictionary)
        Dim key = "GEE:" & Guid.NewGuid().ToString("N")
        cache.Add(key, handle)
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Assert.AreEqual(ExcelError.ExcelErrorNA, GEEUDFs.GEE_SUMMARY("absent", Nothing, -1))
            Assert.AreEqual(ExcelError.ExcelErrorNum, GEEUDFs.GEE_SUMMARY(key, Nothing, -1))
            Dim summary = DirectCast(GEEUDFs.GEE_SUMMARY(key.ToUpperInvariant()), Object(,))
            Assert.AreEqual("94.5% CI Lower", summary(0, 6))
            Assert.AreEqual("Dose", summary(2, 0))
            Dim tests = DirectCast(GEEUDFs.GEE_TESTS(key), Object(,))
            Assert.AreEqual(3, tests.GetLength(0))
            Assert.AreEqual("QIC", tests(1, 0))
            Assert.AreEqual("Computational time (s)", tests(2, 0))
            Assert.AreEqual(0.0R, tests(2, 1))
        Finally
            CultureInfo.CurrentCulture = previous
            cache.Remove(key)
        End Try
    End Sub

    <DataTestMethod>
    <DataRow("GeeLsmEstimateComponent", "ProfileValues", "UdfGeeComponent")>
    <DataRow("GeeLsmEstimateAtProfile", "TimeSpecified", "UdfGeeAtProfile")>
    <DataRow("GeeLsmEstimateAtProfile", "TimeValue", "UdfGeeAtProfile")>
    <DataRow("GeeLsmEstimateAtProfile", "ProfileValues", "UdfGeeAtProfile")>
    Public Sub FourExactMovedGeePropertiesUseActualInheritedAccessors(owner As String, name As String, portableOwner As String)
        Dim nested = GetType(GEEUDFs).GetNestedType(owner, BindingFlags.NonPublic)
        Dim first = Activator.CreateInstance(nested, True), second = Activator.CreateInstance(nested, True)
        Dim prop = nested.GetProperty(name)
        Assert.IsTrue(prop.DeclaringType.FullName.StartsWith("BESHStatNG.Excel.Common." & portableOwner & "`1", StringComparison.Ordinal))
        If name = "ProfileValues" Then
            Assert.AreNotSame(prop.GetValue(first), prop.GetValue(second))
            Dim value = Activator.CreateInstance(prop.PropertyType)
            prop.SetValue(first, value)
            Assert.AreSame(value, prop.GetValue(first))
        ElseIf name = "TimeSpecified" Then
            Assert.AreEqual(False, prop.GetValue(first))
            prop.SetValue(first, True)
            Assert.AreEqual(True, prop.GetValue(first))
        Else
            Assert.IsTrue(Double.IsNaN(DirectCast(prop.GetValue(first), Double)))
            prop.SetValue(first, 2.5R)
            Assert.AreEqual(2.5R, prop.GetValue(first))
        End If
    End Sub

    <TestMethod>
    Public Sub ExactCoxLambdaKeepsItsCompiledIdentityFunction()
        Dim parent = GetType(CoxUDFs).GetMethod("COX_RESID")
        Dim targets = Calls(parent).Where(Function(method) method.Name.StartsWith("_Lambda$__", StringComparison.Ordinal)).ToArray()
        Assert.AreEqual(1, targets.Length)
        Dim target = targets(0)
        Dim instance = If(target.IsStatic, Nothing, Activator.CreateInstance(target.DeclaringType, True))
        Assert.AreEqual(42, target.Invoke(instance, New Object() {42}))
    End Sub

    <DataTestMethod>
    <DataRow("BESHStatNG.WorksheetFunctions.CoxUDFs", "COX_FIT", "BESHStatNG.Excel.Common.UdfCoxInputPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.CoxUDFs", "COX_SUMMARY", "BESHStatNG.Excel.Common.UdfCoxGeeReportPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.CoxUDFs", "COX_TESTS", "BESHStatNG.Excel.Common.UdfCoxGeeReportPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.CoxUDFs", "COX_RESID", "BESHStatNG.Excel.Common.UdfCoxGeeReportPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.CoxUDFs", "COX_BASELINE", "BESHStatNG.Excel.Common.UdfCoxGeeReportPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.GEEUDFs", "GEE_SUMMARY", "BESHStatNG.Excel.Common.UdfCoxGeeReportPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.GEEUDFs", "GEE_TESTS", "BESHStatNG.Excel.Common.UdfCoxGeeReportPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.GEEUDFs", "GEE_RESID", "BESHStatNG.Excel.Common.UdfCoxGeeReportPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.GEEUDFs", "GEE_PRED", "BESHStatNG.Excel.Common.UdfCoxGeeReportPreparation")>
    <DataRow("BESHStatNG.WorksheetFunctions.GEEUDFs", "MaterializeRows", "BESHStatNG.Excel.Common.UdfCoxGeeReportPreparation")>
    Public Sub ActualShippingConsumersReachCommonPreparation(owner As String, name As String, prepared As String)
        Dim method = GetType(CoxUDFs).Assembly.GetType(owner, True).GetMethod(name, BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Static)
        Assert.IsTrue(Calls(method).Any(Function(target) target.DeclaringType.FullName = prepared))
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub LooseNumericImportKeepsNativeResetAndCulture(culture As String)
        Dim previous = CultureInfo.CurrentCulture
        Dim method = GetType(GEEUDFs).Assembly.GetType("BESHStatNG.UdfDataImport", True).
            GetMethod("TryGetLooseNumericVector", BindingFlags.NonPublic Or BindingFlags.Static)
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            For Each input As Object In New Object() {ExcelMissing.Value, ExcelEmpty.Value, ExcelError.ExcelErrorValue, "", "1;bad", "NaN", New Object(,) {{1, 2}, {3, 4}}}
                Dim rejected As Object() = {input, New Double() {99}}
                Assert.AreEqual(False, method.Invoke(Nothing, rejected))
                Assert.IsNull(rejected(1))
            Next
            Dim accepted As Object() = {"1,5;2.5", New Double() {99}}
            Assert.AreEqual(True, method.Invoke(Nothing, accepted))
            CollectionAssert.AreEqual(New Double() {1, 5, 2.5}, DirectCast(accepted(1), Double()))
            Assert.IsTrue(Calls(method).Any(Function(target) target.DeclaringType Is GetType(UdfModelImportPreparation) AndAlso target.Name = "TryGetLooseNumericTextPrepared"))
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub CoxBaselineTextPolicyUsesWindowsWidthAndCase(culture As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim table = UdfCoxGeeReportPreparation.CreateCoxBaselineTable(2, "ｓｕｒｖｉｖａｌ")
            Dim row As Integer = 1
            UdfCoxGeeReportPreparation.AppendCoxBaselineRows(table, New Double(,) {{7, 0.8, 0.2}}, "stratum", "ｓｕｒｖｉｖａｌ", row)
            Assert.AreEqual(3, table.GetLength(1))
            Assert.AreEqual(0.8R, table(1, 2))
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub


    Private Shared Function LmmPrivateMember(owner As String, name As String) As MethodInfo
        Select Case owner & "." & name
            Case "GEEUDFs.GeeNormalizeDesignColumnName" : Return GetType(Global.BESHStatNG.Excel.Common.GEEUDFsMetadata).GetMethod("GeeNormalizeDesignColumnName", BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Static)
            Case "LinearModelUDFs.AppendFootnotes" : Return GetType(Global.BESHStatNG.Excel.Common.UdfRegressionFamilyReportPreparation).GetMethod("AppendFootnotes", BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Static)
            Case "LinearModelUDFs.AppendFootnotesInPlace" : Return GetType(Global.BESHStatNG.Excel.Common.UdfRegressionFamilyReportPreparation).GetMethod("AppendFootnotesInPlace", BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Static)
            Case "LinearModelUDFs.DropTopRows" : Return GetType(Global.BESHStatNG.Excel.Common.UdfRegressionFamilyReportPreparation).GetMethod("DropTopRows", BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Static)
            Case "LmmUDFs.TryBuildLmmExpandedDesign" : Return GetType(Global.BESHStatNG.Excel.Common.UdfLmmInputPreparation).GetMethod("TryBuildExpandedDesign", BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Static)
        End Select
        Return GetType(LmmUDFs).Assembly.GetType("BESHStatNG.WorksheetFunctions." & owner, True).
            GetMethod(name, BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Static)
    End Function

    <DataTestMethod, DataRow("GLMUDFs"), DataRow("GLMNbUDFs")>
    Public Sub ParameterNameAllocationKeepsErrorPrecedence(owner As String)
        Dim method = LmmPrivateMember(owner, "BuildParameterNames")
        Dim overflow = Assert.ThrowsException(Of TargetInvocationException)(Sub() method.Invoke(Nothing, New Object() {Nothing, Integer.MinValue}))
        Assert.IsInstanceOfType(overflow.InnerException, GetType(OverflowException))
        Dim missing = Assert.ThrowsException(Of TargetInvocationException)(Sub() method.Invoke(Nothing, New Object() {Nothing, 0}))
        Assert.IsInstanceOfType(missing.InnerException, GetType(NullReferenceException))
    End Sub

    <DataTestMethod>
    <DataRow("GLMUDFs", False), DataRow("GLMUDFs", True), DataRow("GLMNbUDFs", False), DataRow("GLMNbUDFs", True)>
    Public Sub ParameterNamesPreserveSourceAliasesAndDefaults(owner As String, intercept As Boolean)
        Dim method = LmmPrivateMember(owner, "BuildParameterNames")
        Dim handleType = method.GetParameters()(0).ParameterType
        Dim handle = Activator.CreateInstance(handleType, True)
        Dim source As String() = {" A ", ""}
        handleType.GetProperty("InterceptIncluded").SetValue(handle, intercept)
        handleType.GetProperty("VarNames").SetValue(handle, source)
        Dim names = DirectCast(method.Invoke(Nothing, New Object() {handle, 3}), String())
        CollectionAssert.AreEqual(If(intercept, New String() {"Intercept", " A ", "Param3"}, New String() {" A ", "Param2", "Param3"}), names)
        Assert.AreSame(source, handleType.GetProperty("VarNames").GetValue(handle))
        Assert.AreNotSame(source, names)
    End Sub

    <TestMethod>
    Public Sub NativeFootnotesKeepNoOpAliasAndPartialWrites()
        Dim append = LmmPrivateMember("LinearModelUDFs", "AppendFootnotes")
        Dim drop = LmmPrivateMember("LinearModelUDFs", "DropTopRows")
        Dim inplace = LmmPrivateMember("LinearModelUDFs", "AppendFootnotesInPlace")
        Dim table As Object(,) = {{1}, {2}}
        Assert.AreSame(table, append.Invoke(Nothing, New Object() {table, Nothing}))
        Assert.AreSame(table, drop.Invoke(Nothing, New Object() {table, 0}))
        Dim empty = DirectCast(drop.Invoke(Nothing, New Object() {table, 2}), Object(,))
        Assert.AreEqual(1, empty.GetLength(0))
        Assert.IsNull(empty(0, 0))
        Dim failure = Assert.ThrowsException(Of TargetInvocationException)(Sub() inplace.Invoke(Nothing, New Object() {table, 1, New String() {"first", "second"}}))
        Assert.IsInstanceOfType(failure.InnerException, GetType(IndexOutOfRangeException))
        Assert.AreEqual("first", table(1, 0))
        Assert.AreEqual(1, table(0, 0))
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK"), DataRow("tr-TR")>
    Public Sub GeeNormalizationAndScaleKeepOriginalPolicy(culture As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim normalize = LmmPrivateMember("GEEUDFs", "GeeNormalizeDesignColumnName")
            Assert.AreEqual("å1β", normalize.Invoke(Nothing, New Object() {" Å_1-β "}))
            Assert.AreEqual(String.Empty, normalize.Invoke(Nothing, New Object() {Nothing}))
            Dim scale = LmmPrivateMember("GEEUDFs", "ParseGeeLsmEstimateScale")
            For Each value As Object In New Object() {Nothing, ExcelMissing.Value, ExcelEmpty.Value, "link", "unsupported"}
                Assert.AreEqual(False, scale.Invoke(Nothing, New Object() {value}))
            Next
            For Each value As String In New String() {"response", "MEAN", "probability", "mu"}
                Assert.AreEqual(True, scale.Invoke(Nothing, New Object() {value}))
            Next
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <TestMethod>
    Public Sub LmmImportedCountKeepsNullAndArrayLengthContract()
        Dim inputType = GetType(LmmUDFs).Assembly.GetType("BESHStatNG.WorksheetFunctions.LmmUDFs+LmmImportedInputs", True)
        Dim value = Activator.CreateInstance(inputType, True)
        Dim count = inputType.GetProperty("N")
        Assert.AreEqual(0, count.GetValue(value))
        inputType.GetProperty("Y").SetValue(value, New Double() {1, 2, 3})
        Assert.AreEqual(3, count.GetValue(value))
        inputType.GetProperty("Y").SetValue(value, Array.Empty(Of Double)())
        Assert.AreEqual(0, count.GetValue(value))
    End Sub

    <TestMethod>
    Public Sub LmmExpandedDesignKeepsNativeByRefAliasesAndFailureReset()
        Dim method = LmmPrivateMember("LmmUDFs", "TryBuildLmmExpandedDesign")
        Dim raw As Double(,) = {{1, 2}, {3, 4}}
        Dim args As Object() = {raw, New String() {" X1 ", " "}, Nothing, Nothing, True, False, True, "fixedFormula", " Z ", New Double(,) {{99}}, New String() {"prior"}, "prior"}
        Assert.AreEqual(True, method.Invoke(Nothing, args))
        Assert.AreSame(raw, args(9))
        CollectionAssert.AreEqual(New String() {"Z1", "Z2"}, DirectCast(args(10), String()))
        Assert.IsNull(args(11))
        args(0) = Nothing
        Assert.AreEqual(False, method.Invoke(Nothing, args))
        Assert.IsNull(args(9))
        Assert.AreEqual(0, DirectCast(args(10), String()).Length)
        Assert.AreEqual("fixedFormula requires a non-empty predictor matrix.", args(11))
    End Sub

    <TestMethod>
    Public Sub LmmNamesKeepNativeNullGuardAndIndependentCopies()
        Dim method = LmmPrivateMember("LmmUDFs", "EnsureLmmResultUsesHandleNames")
        method.Invoke(Nothing, New Object() {Nothing})
        Dim handleType = method.GetParameters()(0).ParameterType
        Dim handle = Activator.CreateInstance(handleType, True)
        handleType.GetProperty("FixedEffectNames").SetValue(handle, New String() {"F"})
        method.Invoke(Nothing, New Object() {handle})
        Dim result As New Global.BESHStatNG.Core.regression.MixedModelResult
        Dim source As String() = {"R"}
        handleType.GetProperty("Result").SetValue(handle, result)
        handleType.GetProperty("RandomEffectNames").SetValue(handle, source)
        method.Invoke(Nothing, New Object() {handle})
        Assert.AreEqual("F", result.FixedEffectNames(0))
        Assert.AreEqual("R", result.RandomCovarianceLabels(0))
        Assert.AreNotSame(source, result.RandomCovarianceLabels)
    End Sub


    Private NotInheritable Class CovarianceConversionProbe
        Public Calls As Integer
        Public First As String
        Public Second As String
        Public FailureAt As Integer
        Public Failure As Exception
        Public ReadOnly Cultures As New List(Of String)()
        Public Overrides Function ToString() As String
            Calls += 1
            Cultures.Add(CultureInfo.CurrentCulture.Name)
            If Calls = FailureAt Then Throw Failure
            Return If(Calls = 1, First, Second)
        End Function
    End Class

    Private Shared Function NativeCovariance(value As Object, fallback As String) As String
        Dim owner = GetType(UdfLinearAlgebra).Assembly.GetType("BESHStatNG.UdfScalarUtilities", True)
        Dim method = owner.GetMethod("NormalizeMixedModelResidualCovarianceName", BindingFlags.NonPublic Or BindingFlags.Static)
        Return DirectCast(method.Invoke(Nothing, New Object() {value, fallback}), String)
    End Function

    <DataTestMethod>
    <DataRow("", "default")>
    <DataRow("   ", "default")>
    <DataRow("identity", "Identity")>
    <DataRow(" hetero_geneous AR(1) ", "Heterogeneous AR(1)")>
    <DataRow("toep-h", "Heterogeneous Toeplitz (TOEPH)")>
    <DataRow("unstructured", "UN")>
    Public Sub CovarianceKnownOrBlankConvertsExactlyOnce(first As String, expected As String)
        Dim probe As New CovarianceConversionProbe With {.First = first, .Second = "wrong", .FailureAt = 2, .Failure = New ApplicationException("second conversion must not run")}
        Assert.AreEqual(expected, NativeCovariance(probe, "default"))
        Assert.AreEqual(1, probe.Calls)
    End Sub

    <TestMethod>
    Public Sub CovarianceUnknownReevaluatesAndReturnsSecondTrimmedValueWithoutRemapping()
        Dim probe As New CovarianceConversionProbe With {.First = "unknown-token", .Second = "  HCS  "}
        Assert.AreEqual("HCS", NativeCovariance(probe, "default"))
        Assert.AreEqual(2, probe.Calls)
    End Sub

    <DataTestMethod>
    <DataRow(1)>
    <DataRow(2)>
    Public Sub CovarianceConversionExceptionPropagatesFromTheOriginalStage(stage As Integer)
        Dim failure As New ApplicationException("covariance-conversion-stage")
        Dim probe As New CovarianceConversionProbe With {.First = "unknown-token", .Second = "unused", .FailureAt = stage, .Failure = failure}
        Dim caught As TargetInvocationException = Assert.ThrowsException(Of TargetInvocationException)(Sub() NativeCovariance(probe, "default"))
        Assert.AreSame(failure, caught.InnerException)
        Assert.AreEqual(stage, probe.Calls)
    End Sub

    <TestMethod>
    Public Sub CovarianceMissingNullAndExcelErrorKeepHostConversionPolicy()
        For Each missing As Object In New Object() {Nothing, ExcelMissing.Value, ExcelEmpty.Value}
            Assert.AreEqual("fallback", NativeCovariance(missing, "fallback"))
            Assert.IsNull(NativeCovariance(missing, Nothing))
        Next
        Assert.AreEqual(ExcelError.ExcelErrorNA.ToString(), NativeCovariance(ExcelError.ExcelErrorNA, "fallback"))
    End Sub

    <DataTestMethod>
    <DataRow("")>
    <DataRow("sk-SK")>
    Public Sub CovarianceBothConversionsObserveTheNativeCurrentCulture(cultureName As String)
        Dim prior = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = If(cultureName = "", CultureInfo.InvariantCulture, CultureInfo.GetCultureInfo(cultureName))
            Dim probe As New CovarianceConversionProbe With {.First = "unknown", .Second = " final "}
            Assert.AreEqual("final", NativeCovariance(probe, "UN"))
            CollectionAssert.AreEqual(New String() {cultureName, cultureName}, probe.Cultures.ToArray())
        Finally
            CultureInfo.CurrentCulture = prior
        End Try
    End Sub

    <TestMethod>
    Public Sub MmrmNoInterceptRetainsOriginalArrayAliasAndNullPrecedence()
        Dim native = GetType(Global.BESHStatNG.WorksheetFunctions.MixedModelUDFs).GetMethod("AddInterceptIfRequested", System.Reflection.BindingFlags.NonPublic Or System.Reflection.BindingFlags.Static)
        Assert.IsNotNull(native)
        Dim data(,) As Double = {{1.0, 2.0}, {3.0, 4.0}}
        Assert.AreSame(data, native.Invoke(Nothing, New Object() {data, False}))
        Dim withIntercept = DirectCast(native.Invoke(Nothing, New Object() {data, True}), Double(,))
        Assert.AreNotSame(data, withIntercept)
        Assert.AreEqual(3, withIntercept.GetLength(1))
        Assert.AreEqual(1.0, withIntercept(0, 0))
        For Each includeIntercept As Boolean In New Boolean() {False, True}
            Dim ex = Assert.ThrowsException(Of System.Reflection.TargetInvocationException)(Sub() native.Invoke(Nothing, New Object() {Nothing, includeIntercept}))
            Assert.IsInstanceOfType(ex.InnerException, GetType(ArgumentNullException))
            Assert.AreEqual("x", DirectCast(ex.InnerException, ArgumentNullException).ParamName)
        Next
    End Sub

    <TestMethod>
    Public Sub MedianErrorCellsRetainDistinctOriginalBoxesThroughWindowsAdapter()
        Dim times As Object(,) = {{1.0}, {2.0}, {3.0}}
        Dim status As Object(,) = {{0.0}, {0.0}, {0.0}}
        Dim result(,) As Object = Nothing
        Assert.IsTrue(Global.BESHStatNG.UdfDataImport.TryComputeSurvivalMedianCi(times, status, Nothing, 0.05R, result))
        Assert.AreEqual(ExcelError.ExcelErrorNA, DirectCast(result(0, 1), ExcelError))
        Assert.AreEqual(ExcelError.ExcelErrorNA, DirectCast(result(0, 2), ExcelError))
        Assert.AreNotSame(result(0, 1), result(0, 2))
        Assert.AreNotSame(result(0, 2), result(0, 3))
    End Sub

End Class
