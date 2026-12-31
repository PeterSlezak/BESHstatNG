Option Explicit On
Option Strict On
Option Infer On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Reflection
Imports System.Reflection.Emit
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Core.CausalInference
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PropensityScoreWorkflowAdapterTests
    Private Shared Function Calls(method As MethodInfo) As List(Of MethodBase)
        Dim bytes = method.GetMethodBody().GetILAsByteArray(), values As New List(Of MethodBase)
        For offset = 0 To bytes.Length - 5
            If bytes(offset) <> &H28 AndAlso bytes(offset) <> &H6F AndAlso bytes(offset) <> &H73 Then Continue For
            Try
                values.Add(method.Module.ResolveMethod(BitConverter.ToInt32(bytes, offset + 1)))
            Catch ex As ArgumentException
            End Try
        Next
        Return values
    End Function
    'Decode actual instructions only for the precise writer/callback route below.
    'No module-wide or recursive call-graph search is used to satisfy the guard.
    Private Shared Function LoveWriterInstructions(method As MethodBase) As List(Of Tuple(Of OpCode,MemberInfo))
        Dim opcodes=GetType(OpCodes).GetFields(BindingFlags.Public Or BindingFlags.Static).Where(Function(field) field.FieldType Is GetType(OpCode)).Select(Function(field) DirectCast(field.GetValue(Nothing),OpCode)).ToDictionary(Function(opcode) opcode.Value)
        Dim body=method.GetMethodBody()
        Assert.IsNotNull(body)
        Dim bytes=body.GetILAsByteArray(),index=0,result As New List(Of Tuple(Of OpCode,MemberInfo))
        While index<bytes.Length
            Dim value As Short=CShort(bytes(index)) : index+=1
            If value=&HFE Then value=CShort(-512+CInt(bytes(index))) : index+=1
            Dim opcode=opcodes(value),size=0,member As MemberInfo=Nothing
            Select Case opcode.OperandType
                Case OperandType.InlineNone : size=0
                Case OperandType.ShortInlineBrTarget,OperandType.ShortInlineI,OperandType.ShortInlineVar : size=1
                Case OperandType.InlineVar : size=2
                Case OperandType.InlineI8,OperandType.InlineR : size=8
                Case OperandType.InlineSwitch : size=4+4*BitConverter.ToInt32(bytes,index)
                Case Else : size=4
            End Select
            Assert.IsTrue(index+size<=bytes.Length,"The exact compiler body must decode completely.")
            If opcode.OperandType=OperandType.InlineMethod Then member=method.Module.ResolveMethod(BitConverter.ToInt32(bytes,index))
            If opcode.OperandType=OperandType.InlineField Then member=method.Module.ResolveField(BitConverter.ToInt32(bytes,index))
            result.Add(Tuple.Create(opcode,member))
            index+=size
        End While
        Assert.AreEqual(bytes.Length,index)
        Return result
    End Function

    <TestMethod>
    Public Sub CompiledRunUsesCommonEffectiveOptionsAndExactlyOneCoreFit()
        Dim flags = BindingFlags.Instance Or BindingFlags.NonPublic
        Dim owner = GetType(Ui20PropensityScoreMatching)
        Dim run = Calls(owner.GetMethod("RunPSM", flags))
        Assert.AreEqual(1, run.Where(Function(m) m.DeclaringType = GetType(PsmComprehensiveBackend) AndAlso m.Name = "Fit").Count())
        Assert.IsTrue(run.Any(Function(m) m.Name = "BuildFitOptions"))
        Dim build = Calls(owner.GetMethod("BuildFitOptions", flags))
        Assert.IsTrue(build.Any(Function(m) m.DeclaringType = GetType(PsmRequestSelection) AndAlso m.Name = "CreateEffectiveOptions"))
        Dim getData = Calls(owner.GetMethod("GetData", flags))
        Assert.IsTrue(getData.Any(Function(m) m.DeclaringType = GetType(psmData) AndAlso m.Name = "get_AlignedAxis"))
        Dim import = Calls(GetType(psmData).GetMethod("BuildPsmInput", flags))
        Assert.IsTrue(import.Any(Function(m) m.DeclaringType = GetType(PsmAlignedInputAxis) AndAlso m.IsConstructor))
    End Sub
    <TestMethod>
    Public Sub UdfRawDesignOnlyKeepsOptimalAssignmentAndBalanceWithoutOutcome()
        Dim imported As psmData = Nothing
        Dim treatment As Object(,) = {{1.0R}, {1.0R}, {0.0R}, {0.0R}}
        Dim covariates As Object(,) = {{0.0R}, {1.0R}, {2.0R}, {3.0R}}
        Dim scores As Object(,) = {{0.25R}, {0.375R}, {0.375R}, {0.875R}}
        Dim ids As Object(,) = {{"12"}, {"13"}, {"14"}, {"15"}}
        Assert.IsTrue(Global.BESHStatNG.UdfDataImport.TryGetPsmData(ids, treatment, Nothing, covariates, Nothing,
            PsmScoreMethod.Supplied, scores, Nothing, Nothing, Nothing, imported))
        Assert.IsNull(imported.Input.Outcome)
        Assert.AreEqual(4, imported.Input.RowCount)
        Dim options As New PsmComprehensiveFitOptions With {.RunMethod = PsmBackendRunMethod.OptimalPairMatching,
            .IncludeDoublyRobustEstimate = False,
            .StandardOptions = New PsmOptions With {.ScoreMethod = PsmScoreMethod.Supplied, .Caliper = 0.25R,
                .CaliperScale = PsmCaliperScale.RawPropensityScore}}
        Dim fit = PsmComprehensiveBackend.Fit(imported.Input, options)
        Dim link = fit.Result.Matches.Single()
        Assert.AreEqual("13", imported.Input.Ids(link.TreatedRowIndex))
        Assert.AreEqual("14", imported.Input.Ids(link.ControlRowIndex))
        Assert.AreEqual(0.0R, link.Distance, 1.0E-12)
        Assert.IsNull(fit.Result.MatchedEffect)
        Assert.IsTrue(fit.LovePlotRows.Count > 0)
        Dim matches = UdfPsmDataPreparation.BuildNamedTable(fit, options, Function() imported.Input,
                                                           Function() imported.RowIds, "matches", Function() Nothing)
        Assert.AreEqual(2, matches.GetLength(0))
        Dim effects = UdfPsmDataPreparation.BuildNamedTable(fit, options, Function() imported.Input,
                                                           Function() imported.RowIds, "effect", Function() Nothing)
        Assert.AreEqual("No effect estimates available", CStr(effects(0, 0)))
    End Sub

    <TestMethod>
    Public Sub ExactTupleDelimitersDoNotCreateCrossGroupPartners()
        Dim imported As New psmData()
        imported.DataImportFromRawMatrices(New PsmDataRawMatrixSpec With {
            .ModelRawInput = New Object(,) {{1, 1}, {0, 2}, {1, 3}, {0, 4}},
            .ModelVariableNames = {"t", "x"}, .TreatmentKey = "t", .SelectedCovariateKeys = New List(Of String) From {"x"},
            .SuppliedScoreRawInput = New Object(,) {{0.2R}, {0.8R}, {0.8R}, {0.2R}},
            .SuppliedScoreVariableNames = {"e"}, .ScoreMethod = PsmScoreMethod.Supplied,
            .ExactGroupRawInput = New Object(,) {{"A | B", "C"}, {"A | B", "C"}, {"A", "B | C"}, {"A", "B | C"}},
            .ExactGroupVariableNames = {"Exact1", "Exact2"}, .FirstSourceRow = 12})
        Assert.IsNull(imported.Input.Outcome)
        Dim input = imported.Input
        CollectionAssert.AreEqual({12, 13, 14, 15}, imported.RowIds)
        Assert.AreEqual(input.ExactGroupKeys(0), input.ExactGroupKeys(1))
        Assert.AreNotEqual(input.ExactGroupKeys(0), input.ExactGroupKeys(2))
        Assert.AreEqual(input.ExactGroupKeys(2), input.ExactGroupKeys(3))
        Dim roles = New PsmBackendRunMethod() {PsmBackendRunMethod.StandardNearestNeighbor, PsmBackendRunMethod.OptimalPairMatching}
        For Each role In roles
            Dim options As New PsmComprehensiveFitOptions With {.RunMethod = role, .StandardOptions = New PsmOptions With {
                .ScoreMethod = PsmScoreMethod.Supplied, .CaliperScale = PsmCaliperScale.RawPropensityScore, .Caliper = 0.1R}}
            Dim fit = PsmComprehensiveBackend.Fit(input, options)
            Assert.AreEqual(0, fit.Result.Matches.Count)
            Assert.IsTrue(fit.FinalDesign.Weights.All(Function(weight) weight = 0.0R))
            Assert.IsNull(fit.FinalDesign.Effect)
            Assert.AreEqual("No matches available", CachedPsmTable(imported, options, fit, "matches")(0, 0))

            options.StandardOptions.Caliper = 0.7R
            fit = PsmComprehensiveBackend.Fit(input, options)
            AssertPairLinks(fit, imported.RowIds, {"12->13", "14->15"}, 0.6R)
            Dim table = CachedPsmTable(imported, options, fit, "matches")
            CollectionAssert.AreEquivalent(input.ExactGroupLabels.Distinct().ToArray(),
                {CStr(table(1, 8)), CStr(table(2, 8))})
            CollectionAssert.AreEquivalent({"12->13", "14->15"},
                {$"{table(1, 1)}->{table(1, 3)}", $"{table(2, 1)}->{table(2, 3)}"})
            Dim worksheet = PsmReportSelectionPolicy.MatchSheets(True)(0).
                BuildTables(input, imported.RowIds, fit, options, Nothing).Single().returnSelf()
            CollectionAssert.AreEquivalent({"12->13", "14->15"},
                {$"{worksheet(2, 1)}->{worksheet(2, 3)}", $"{worksheet(3, 1)}->{worksheet(3, 3)}"})

            options.StandardOptions.CommonSupport = PsmCommonSupportMode.DropOutsideOverlapRange
            fit = PsmComprehensiveBackend.Fit(input, options)
            Assert.AreEqual(0, fit.Result.Matches.Count)
            Assert.IsFalse(fit.Result.Observations.Any(Function(row) row.IsEligible))
            options.StandardOptions.CommonSupport = PsmCommonSupportMode.None

            Dim permutation = {3, 0, 2, 1}
            Dim permuted As New PsmInputData With {
                .Treatment = permutation.Select(Function(i) input.Treatment(i)).ToArray(),
                .Covariates = New Double(,) {{4}, {1}, {3}, {2}},
                .SuppliedPropensityScores = permutation.Select(Function(i) input.SuppliedPropensityScores(i)).ToArray(),
                .ExactGroupKeys = permutation.Select(Function(i) input.ExactGroupKeys(i)).ToArray(),
                .ExactGroupLabels = permutation.Select(Function(i) input.ExactGroupLabels(i)).ToArray()}
            fit = PsmComprehensiveBackend.Fit(permuted, options)
            AssertPairLinks(fit, permutation.Select(Function(i) imported.RowIds(i)).ToArray(), {"12->13", "14->15"}, 0.6R)
            permuted.ExactGroupKeys = Nothing
            permuted.ExactGroupLabels = Nothing
            options.StandardOptions.Caliper = 0.1R
            fit = PsmComprehensiveBackend.Fit(permuted, options)
            AssertPairLinks(fit, permutation.Select(Function(i) imported.RowIds(i)).ToArray(), {"12->15", "14->13"}, 0.0R)
        Next
    End Sub

    <TestMethod>
    Public Sub UdfExactTupleMembershipDrivesSubclassAndCemWeights()
        Dim treated As Object(,) = {{1}, {1}, {0}, {1}, {0}, {0}, {1}}
        Dim x As Object(,) = {{1}, {2}, {3}, {4}, {5}, {6}, {7}}
        Dim scores As Object(,) = {{0.5R}, {0.5R}, {0.5R}, {0.5R}, {0.5R}, {0.5R}, {0.05R}}
        Dim exact As Object(,) = {{"A | B", "C"}, {"A | B", "C"}, {"A | B", "C"}, {"A", "B | C"},
            {"A", "B | C"}, {"A", "B | C"}, {"a", "B | C"}}
        Dim imported As psmData = Nothing
        Assert.IsTrue(Global.BESHStatNG.UdfDataImport.TryGetPsmData(Nothing, treated, Nothing, x, Nothing,
            PsmScoreMethod.Supplied, scores, exact, Nothing, Nothing, imported))
        Dim options As New PsmComprehensiveFitOptions With {.RunMethod = PsmBackendRunMethod.StandardSubclassification,
            .StandardOptions = New PsmOptions With {.ScoreMethod = PsmScoreMethod.Supplied,
            .NormalizeWeightsToSampleSize = False, .TrimPropensityLower = 0.1R, .SubclassificationStrata = 2}}
        Dim fit = PsmComprehensiveBackend.Fit(imported.Input, options)
        CollectionAssert.AreEqual({1.0R, 1.0R, 2.0R, 1.0R, 0.5R, 0.5R, 0.0R}, fit.FinalDesign.Weights)
        Dim subclass = fit.Result.SubclassIds
        CollectionAssert.AreEqual({subclass(0), subclass(0), subclass(0), subclass(3), subclass(3), subclass(3), 0}, subclass)
        Assert.IsTrue(subclass(0) > 0 AndAlso subclass(3) > 0)
        Assert.AreNotEqual(subclass(0), subclass(3))
        options.RunMethod = PsmBackendRunMethod.CoarsenedExactMatching
        options.CoarseningSpec = New PsmCoarseningSpec With {.CutPoints = {New Double() {0, 10}},
            .NormalizeWeightsToSampleSize = False}
        fit = PsmComprehensiveBackend.Fit(imported.Input, options)
        Dim cem = fit.CoarsenedExactResult
        CollectionAssert.AreEqual({1.0R, 1.0R, 2.0R, 1.0R, 0.5R, 0.5R, 0.0R}, cem.Weights)
        Assert.AreEqual(cem.RowStratumIds(0), cem.RowStratumIds(2))
        Assert.AreEqual(cem.RowStratumIds(3), cem.RowStratumIds(5))
        Assert.AreNotEqual(cem.RowStratumIds(0), cem.RowStratumIds(3))
        Assert.AreEqual(-1, cem.RowStratumIds(6))
        Assert.AreEqual(2, cem.Strata.Count)
        Assert.IsTrue(cem.Strata.All(Function(cell) cell.Key.StartsWith("E=""", StringComparison.Ordinal)))
        options.RunMethod = PsmBackendRunMethod.WeightingOnly
        Dim disallowed = Assert.ThrowsException(Of PsmEligibilityException)(Sub() PsmComprehensiveBackend.Fit(imported.Input, options))
        Assert.AreEqual("weighting-exact", disallowed.Code)
    End Sub

    <TestMethod>
    Public Sub AipwReportAndCacheShareCorrectedEstimateAndUnavailableLimits()
        Dim treated As Object(,) = {{1}, {1}, {1}, {1}, {0}, {0}, {0}, {0}}
        Dim x As Object(,) = {{-1}, {-1}, {1}, {1}, {-1}, {-1}, {1}, {1}}
        Dim y As Object(,) = {{7}, {9}, {9}, {7}, {4}, {6}, {4}, {6}}
        Dim scores As Object(,) = {{0.5R}, {0.5R}, {0.5R}, {0.5R}, {0.5R}, {0.5R}, {0.5R}, {0.5R}}
        Dim imported As psmData = Nothing
        Assert.IsTrue(Global.BESHStatNG.UdfDataImport.TryGetPsmData(Nothing, treated, y, x, Nothing,
            PsmScoreMethod.Supplied, scores, Nothing, Nothing, Nothing, imported))
        Dim options As New PsmComprehensiveFitOptions With {.RunMethod = PsmBackendRunMethod.WeightingOnly,
            .StandardOptions = New PsmOptions With {.ScoreMethod = PsmScoreMethod.Supplied}}
        Dim diagnostic = PsmReportSelectionPolicy.DiagnosticSheets(True)(0)
        Dim fit = PsmComprehensiveBackend.Fit(imported.Input, options)
        Dim cached = CachedPsmTable(imported, options, fit, "aipw")
        Dim worksheet = diagnostic.BuildTables(imported.Input, imported.RowIds, fit, options, Nothing).
            Select(Function(table) table.returnSelf()).Single(Function(table) CStr(table(0, 0)) = "Doubly robust AIPW estimate")
        Assert.AreEqual(3.0R, CDbl(cached(1, 2)), 1.0E-12)
        Assert.AreEqual(Math.Sqrt(4.0R / 7.0R), CDbl(cached(1, 3)), 1.0E-12)
        For i = 2 To 5
            Assert.AreEqual(cached(1, i), worksheet(2, i))
        Next
        options.StandardOptions.ScoreMethod = PsmScoreMethod.LogisticRegression
        fit = PsmComprehensiveBackend.Fit(imported.Input, options)
        cached = CachedPsmTable(imported, options, fit, "aipw")
        Assert.AreEqual(3.0R, CDbl(cached(1, 2)), 1.0E-12)
        For i = 3 To 5
            Assert.IsNull(cached(1, i))
        Next
        Assert.IsTrue(fit.Warnings.Contains(PsmDoublyRobustEstimator.FittedScoreUncertainty))
        fit.DoublyRobustResult.Effect = Nothing
        Assert.AreEqual("No doubly robust effect estimate available", CachedPsmTable(imported, options, fit, "aipw")(0, 0))
    End Sub

    Private Shared Function CachedPsmTable(imported As psmData, options As PsmComprehensiveFitOptions,
                                            fit As PsmComprehensiveResult, name As String) As Object(,)
        Dim owner = GetType(Global.BESHStatNG.WorksheetFunctions.PropensityScoreUDFs)
        Dim handleType = owner.GetNestedType("PsmUdfHandle", BindingFlags.NonPublic)
        Dim entry = Activator.CreateInstance(handleType, True)
        handleType.GetProperty("Data").SetValue(entry, imported)
        handleType.GetProperty("FitOptions").SetValue(entry, options)
        handleType.GetProperty("Result").SetValue(entry, fit)
        Dim cache = DirectCast(owner.GetField("_psmCache", BindingFlags.NonPublic Or BindingFlags.Static).GetValue(Nothing),
            System.Collections.IDictionary)
        Dim key As String = "PSM:" & Guid.NewGuid().ToString("N")
        cache.Add(key, entry)
        Try
            Dim lookup As Object() = {key, Nothing}
            Assert.AreEqual(True, owner.GetMethod("TryGetPsmHandle", BindingFlags.NonPublic Or BindingFlags.Static).Invoke(Nothing, lookup))
            Return DirectCast(owner.GetMethod("ResolveNamedTable", BindingFlags.NonPublic Or BindingFlags.Static).
                Invoke(Nothing, New Object() {lookup(1), name}), Object(,))
        Finally
            cache.Remove(key)
        End Try
    End Function

    Private Shared Sub AssertPairLinks(fit As PsmComprehensiveResult, rows As Integer(), expected As String(), distance As Double)
        Dim links = fit.Result.Matches.Select(Function(link) $"{rows(link.TreatedRowIndex)}->{rows(link.ControlRowIndex)}").ToArray()
        CollectionAssert.AreEquivalent(expected, links)
        For Each link In fit.Result.Matches
            Assert.AreEqual(distance, link.Distance, 1.0E-12)
        Next
    End Sub

    <TestMethod>
    Public Sub RawImporterOmittedOutcomeKeepsPhysicalRowsForWorksheetReport()
        Dim spec As New PsmDataRawMatrixSpec With {
            .ModelRawInput = New Object(,) {{1.0R, 1.0R}, {1.0R, Nothing}, {0.0R, 2.0R}, {0.0R, 3.0R}},
            .ModelVariableNames = {"t", "x"}, .TreatmentKey = "t", .SelectedCovariateKeys = New List(Of String) From {"x"},
            .SuppliedScoreRawInput = New Object(,) {{0.2R}, {0.6R}, {0.18R}, {0.4R}}, .SuppliedScoreVariableNames = {"p"},
            .ScoreMethod = PsmScoreMethod.Supplied, .FirstSourceRow = 12}
        Dim imported As New psmData()
        imported.DataImportFromRawMatrices(spec)
        Assert.IsNull(imported.OutcomeData)
        Assert.IsNull(imported.Input.Outcome)
        CollectionAssert.AreEqual({12, 14, 15}, imported.AlignedAxis.SourceRowIds())
        Dim options As New PsmComprehensiveFitOptions With {.IncludeDoublyRobustEstimate = False,
            .StandardOptions = New PsmOptions With {.ScoreMethod = PsmScoreMethod.Supplied}}
        Dim fit = PsmComprehensiveBackend.Fit(imported.Input, options)
        Dim plan = PsmReportSelectionPolicy.Plan(False, False, False, False, False)
        Dim results = plan(1).BuildTables(imported.Input, imported.RowIds, fit, options, Nothing)
        Assert.AreEqual(6, results.Count)
        Assert.IsTrue(fit.LovePlotRows.Count > 0)
    End Sub

    <TestMethod>
    Public Sub UdfRefitOptionsRetainSourceRowsAndSeparateOriginalFromNewScores()
        Dim data As Object(,) = {{1.0R, 0.0R}, {0.0R, 0.0R}, {0.0R, 0.0R}, {0.0R, 0.0R},
            {1.0R, 1.0R}, {1.0R, 1.0R}, {0.0R, 1.0R}, {0.0R, 1.0R},
            {1.0R, 2.0R}, {1.0R, 2.0R}, {1.0R, 2.0R}, {0.0R, 2.0R}}
        Dim imported As New psmData()
        imported.DataImportFromRawMatrices(New PsmDataRawMatrixSpec With {.ModelRawInput = data,
            .ModelVariableNames = {"t", "x"}, .TreatmentKey = "t", .SelectedCovariateKeys = New List(Of String) From {"x"},
            .FirstSourceRow = 12})
        Dim options As New PsmComprehensiveFitOptions With {.RunMethod = PsmBackendRunMethod.WeightingOnly}
        UdfPsmPreparation.ApplyOptionText(options, "refitAfterTrimming=true;trimupper=0.6;ridge=0;standardize=false")
        Assert.IsTrue(options.StandardOptions.RefitAfterTrimming)
        Dim fit = PsmComprehensiveBackend.Fit(imported.Input, options)
        Dim audit = UdfPsmDataPreparation.BuildNamedTable(fit, options, Function() imported.Input,
                                                         Function() imported.RowIds, "refitScores", Function() Nothing)
        Assert.AreEqual(13, audit.GetLength(0))
        Assert.AreEqual(12, CInt(audit(1, 0)))
        Assert.AreEqual(0.25R, CDbl(audit(1, 2)), 1.0E-6)
        Assert.AreEqual(0.5R, CDbl(audit(5, 2)), 1.0E-6)
        Assert.AreEqual(0.75R, CDbl(audit(9, 1)), 1.0E-6)
        Assert.AreEqual(20, CInt(audit(9, 0)))
        Assert.IsNull(audit(9, 2))
        Assert.AreEqual(False, CBool(audit(9, 3)))
        Assert.AreEqual(0.0R, fit.FinalDesign.Weights(8), 1.0E-12)
    End Sub

    <TestMethod>
    Public Sub CachedAndWorksheetBootstrapPreserveDiagnosticsWithoutAnInterval()
        Dim imported As psmData = Nothing
        Dim scores As Object(,) = {{0.5R}, {0.5R}}
        Assert.IsTrue(Global.BESHStatNG.UdfDataImport.TryGetPsmData(Nothing, New Object(,) {{1}, {0}},
            New Object(,) {{8}, {5}}, New Object(,) {{0}, {1}}, Nothing, PsmScoreMethod.Supplied,
            scores, Nothing, Nothing, Nothing, imported))
        Dim owner = GetType(Global.BESHStatNG.WorksheetFunctions.PropensityScoreUDFs)
        Dim optionReader = owner.GetMethod("BuildFitOptions", BindingFlags.NonPublic Or BindingFlags.Static)
        Dim options = DirectCast(optionReader.Invoke(Nothing, New Object() {"weighting", "ATT", "supplied", Nothing,
            "bootstrapReplicates=5;bootstrapSeed=12345"}), PsmComprehensiveFitOptions)
        options = New PsmRequestSelection(options).CreateEffectiveOptions()
        Dim fit = PsmComprehensiveBackend.Fit(imported.Input, options)
        Assert.AreEqual(3.0R, fit.FinalDesign.Effect.Estimate, 1.0E-12)
        Dim handleType = owner.GetNestedType("PsmUdfHandle", BindingFlags.NonPublic)
        Dim value = Activator.CreateInstance(handleType, True)
        handleType.GetProperty("Data").SetValue(value, imported)
        handleType.GetProperty("FitOptions").SetValue(value, options)
        handleType.GetProperty("Result").SetValue(value, fit)
        Dim cache = DirectCast(owner.GetField("_psmCache", BindingFlags.NonPublic Or BindingFlags.Static).GetValue(Nothing),
            System.Collections.IDictionary)
        Dim key As String = "PSM:" & Guid.NewGuid().ToString("N")
        cache.Add(key, value)
        Try
            Dim getHandle = owner.GetMethod("TryGetPsmHandle", BindingFlags.NonPublic Or BindingFlags.Static)
            Dim lookup As Object() = {key, Nothing}
            Assert.AreEqual(True, getHandle.Invoke(Nothing, lookup))
            Dim resolve = owner.GetMethod("ResolveNamedTable", BindingFlags.NonPublic Or BindingFlags.Static)
            Dim summary = DirectCast(resolve.Invoke(Nothing, New Object() {lookup(1), "bootstrap"}), Object(,))
            Dim draws = DirectCast(resolve.Invoke(Nothing, New Object() {lookup(1), "bootstrapDraws"}), Object(,))
            Assert.AreEqual(5, CInt(summary(9, 1)))
            Assert.AreEqual(2, CInt(summary(10, 1)))
            Assert.AreEqual(3, CInt(summary(11, 1)))
            Assert.AreEqual(0.0R, CDbl(summary(14, 1)), 1.0E-12)
            Assert.IsNull(summary(15, 1))
            Assert.IsNull(summary(16, 1))
            Assert.AreEqual(6, draws.GetLength(0))
            Assert.AreEqual(2, Enumerable.Range(1, 5).Count(Function(i) Object.Equals(3.0R, draws(i, 1))))
            Assert.AreEqual(3, Enumerable.Range(1, 5).Count(Function(i) Object.Equals("MissingArm", draws(i, 2))))
            Dim report = PsmReportSelectionPolicy.Plan(False, False, False, False, False)(1)
            Dim tables = report.BuildTables(imported.Input, imported.RowIds, fit, options, Nothing)
            Assert.AreEqual("Weighting bootstrap", CStr(tables(tables.Count - 2).returnSelf()(0, 0)))
            Assert.AreEqual("Bootstrap draws", CStr(tables.Last().returnSelf()(0, 0)))
        Finally
            cache.Remove(key)
        End Try
    End Sub

    <DataTestMethod, DataRow("ATO", 6.0R, 0.8R, 1.2R), DataRow("ATM", 6.333333333333333R, 1.0R, 2.0R)>
    Public Sub UdfSubclassEffectsUseSelectedCellMasses(target As String, effect As Double, firstMass As Double, secondMass As Double)
        Dim treated As Object(,) = {{1.0R}, {1.0R}, {1.0R}, {1.0R}, {0.0R}, {1.0R}, {1.0R}, {0.0R}, {0.0R}, {0.0R}}
        Dim scores As Object(,) = {{0.1R}, {0.15R}, {0.2R}, {0.25R}, {0.3R}, {0.7R}, {0.75R}, {0.8R}, {0.85R}, {0.9R}}
        Dim outcomes As Object(,) = {{4.0R}, {4.0R}, {6.0R}, {6.0R}, {2.0R}, {13.0R}, {15.0R}, {5.0R}, {6.0R}, {7.0R}}
        Dim imported As psmData = Nothing
        Assert.IsTrue(Global.BESHStatNG.UdfDataImport.TryGetPsmData(Nothing, treated, outcomes, scores, Nothing,
            PsmScoreMethod.Supplied, scores, Nothing, Nothing, Nothing, imported))
        Dim options = UdfPsmDataPreparation.CreateFitOptionsPrepared()
        UdfPsmPreparation.ApplyOptionText(options, $"method=subclassification;estimand={target};score=supplied;strata=2;normalize=false")
        UdfPsmDataPreparation.CompleteFitOptionsPrepared(options)
        Dim fit = PsmComprehensiveBackend.Fit(imported.Input, options)
        Dim weights = fit.FinalDesign.Weights
        Assert.AreEqual(firstMass, weights.Take(4).Sum(), 1.0E-12)
        Assert.AreEqual(firstMass, weights(4), 1.0E-12)
        Assert.AreEqual(secondMass, weights.Skip(5).Take(2).Sum(), 1.0E-12)
        Assert.AreEqual(secondMass, weights.Skip(7).Sum(), 1.0E-12)
        Dim table = UdfPsmDataPreparation.BuildNamedTable(fit, options, Function() imported.Input,
                                                         Function() imported.RowIds, "effect", Function() Nothing)
        Assert.AreEqual(2, table.GetLength(0))
        Assert.AreEqual(target, CStr(table(1, 1)))
        Assert.AreEqual(effect, CDbl(table(1, 2)), 1.0E-12)
        Assert.IsTrue(Double.IsNaN(CDbl(table(1, 3))))
    End Sub

    <TestMethod>
    Public Sub CompiledWriterUsesPhasePlansSourceRowsAndOneSharedLoveProjection()
        Dim owner = GetType(Ui20PropensityScoreMatching), flags = BindingFlags.NonPublic Or BindingFlags.Instance
        Dim writer = Calls(owner.GetMethod("WritePsmResults", flags))
        For Each name In {"Plan", "DiagnosticSheets", "LoveSheets", "MatchSheets", "CemSheets"}
            Assert.IsTrue(writer.Any(Function(m) m.DeclaringType = GetType(PsmReportSelectionPolicy) AndAlso m.Name = name), name)
        Next
        Assert.IsTrue(writer.Any(Function(m) m.DeclaringType = GetType(PsmReportSheet) AndAlso m.Name = "BuildTables"))
        Assert.IsTrue(writer.Any(Function(m) m.DeclaringType = GetType(PsmAlignedInputAxis) AndAlso m.Name = "SourceRowIds"))
        Dim loveEntry = owner.GetMethod("PlanLovePlot", flags)
        Assert.IsNotNull(loveEntry)
        Assert.AreEqual("BESHStatNG", owner.Assembly.GetName().Name)
        Assert.AreEqual(1, Enumerable.Count(writer, Function(method) method.Equals(loveEntry)))
        Dim completeReport = writer.FindIndex(Function(method) method.DeclaringType Is GetType(WorksheetReportSession) AndAlso method.Name = "CompleteWorkbook")
        Dim publishReport = writer.FindIndex(Function(method) method.DeclaringType Is GetType(WorksheetReportSession) AndAlso method.Name = "PublishWorkbook")
        Assert.IsTrue(writer.FindIndex(Function(method) method.Equals(loveEntry)) < completeReport AndAlso completeReport < publishReport)

        Dim instructions = LoveWriterInstructions(loveEntry)
        Dim buildTable = GetType(graphics.PsmLovePlotExcel).GetMethod("BuildProjectedDataTable", BindingFlags.Public Or BindingFlags.Static)
        Dim addChart = GetType(graphics.PsmLovePlotExcel).GetMethod("AddProjectedChart", BindingFlags.Public Or BindingFlags.Static)
        Dim captureSource = GetType(ProcessListofResultTables).GetMethod("writeToSheet")
        Dim planDrawing = GetType(NativeWorksheetDrawing).GetMethod("AtAnchor", BindingFlags.NonPublic Or BindingFlags.Static)
        Assert.IsNotNull(captureSource)
        Assert.IsNotNull(planDrawing)
        Assert.AreEqual(1, Enumerable.Count(instructions, Function(item) item.Item1.Value = OpCodes.Newobj.Value AndAlso
            item.Item2.DeclaringType Is GetType(PsmLovePlotProjection)))

        Dim drawAddresses = instructions.Where(Function(item) item.Item1.Value = OpCodes.Ldftn.Value OrElse item.Item1.Value = OpCodes.Ldvirtftn.Value).
            Select(Function(item) TryCast(item.Item2, MethodInfo)).Where(Function(method) method IsNot Nothing AndAlso method.ReturnType Is GetType(Void) AndAlso
                method.GetParameters().Select(Function(parameter) parameter.ParameterType).SequenceEqual(planDrawing.GetParameters()(3).ParameterType.GetMethod("Invoke").
                    GetParameters().Select(Function(parameter) parameter.ParameterType))).ToArray()
        Assert.AreEqual(1, drawAddresses.Length)
        Dim draw = drawAddresses(0)
        Assert.AreEqual(owner, draw.DeclaringType.DeclaringType)
        Assert.IsTrue(draw.DeclaringType.IsDefined(GetType(Runtime.CompilerServices.CompilerGeneratedAttribute), False))
        Assert.AreSame(loveEntry.Module, draw.Module)
        Dim drawIndex = instructions.FindIndex(Function(item) draw.Equals(item.Item2))
        Dim captureIndex = instructions.FindIndex(Function(item) captureSource.Equals(item.Item2))
        Dim planIndex = instructions.FindIndex(Function(item) planDrawing.Equals(item.Item2))
        Assert.AreEqual(1, Enumerable.Count(instructions, Function(item) planDrawing.Equals(item.Item2)))
        Assert.IsTrue(captureIndex >= 0 AndAlso captureIndex < drawIndex AndAlso drawIndex < planIndex,
                      "The source table is captured before its chart delegate is scheduled.")
        Dim delegateIndex = drawIndex + 1
        While instructions(delegateIndex).Item1.Value = OpCodes.Nop.Value : delegateIndex += 1 : End While
        Assert.AreEqual(OpCodes.Newobj.Value, instructions(delegateIndex).Item1.Value)
        Assert.AreEqual(planDrawing.GetParameters()(3).ParameterType, instructions(delegateIndex).Item2.DeclaringType)

        Dim callback = LoveWriterInstructions(draw)
        Assert.AreEqual(1, Enumerable.Count(callback, Function(item) item.Item1.Value = OpCodes.Call.Value AndAlso addChart.Equals(item.Item2)))
        Assert.AreEqual(0, Enumerable.Count(callback, Function(item) item.Item1.Value = OpCodes.Newobj.Value AndAlso item.Item2.DeclaringType Is GetType(PsmLovePlotProjection)))
        Dim projectionReads = callback.Where(Function(item) item.Item1.Value = OpCodes.Ldfld.Value AndAlso TypeOf item.Item2 Is FieldInfo AndAlso
            DirectCast(item.Item2, FieldInfo).FieldType Is GetType(PsmLovePlotProjection)).ToArray()
        Assert.AreEqual(1, projectionReads.Length)
        Dim projectionField = DirectCast(projectionReads(0).Item2, FieldInfo)
        Dim storeIndex = instructions.FindIndex(Function(item) item.Item1.Value = OpCodes.Stfld.Value AndAlso projectionField.Equals(item.Item2))
        Assert.IsTrue(storeIndex > 0)
        Assert.AreEqual(1, Enumerable.Count(instructions, Function(item) item.Item1.Value = OpCodes.Stfld.Value AndAlso projectionField.Equals(item.Item2)))
        Dim constructorIndex = storeIndex - 1
        While instructions(constructorIndex).Item1.Value = OpCodes.Nop.Value : constructorIndex -= 1 : End While
        Assert.AreEqual(OpCodes.Newobj.Value, instructions(constructorIndex).Item1.Value)
        Assert.AreEqual(GetType(PsmLovePlotProjection), instructions(constructorIndex).Item2.DeclaringType)
        Dim tableIndex = instructions.FindIndex(Function(item) item.Item1.Value = OpCodes.Call.Value AndAlso buildTable.Equals(item.Item2))
        Assert.AreEqual(1, Enumerable.Count(instructions, Function(item) buildTable.Equals(item.Item2)))
        Assert.IsTrue(storeIndex < tableIndex AndAlso tableIndex < captureIndex)
        Dim tableArgument = tableIndex - 1
        While instructions(tableArgument).Item1.Value = OpCodes.Nop.Value : tableArgument -= 1 : End While
        Assert.AreEqual(OpCodes.Ldfld.Value, instructions(tableArgument).Item1.Value)
        Assert.AreEqual(projectionField, instructions(tableArgument).Item2, "The captured source and deferred drawing use the same frozen projection.")

        Dim publish = GetType(DeferredWorksheetWorkbook).GetMethod("Publish", flags, Nothing,
            {GetType(System.Windows.Forms.IWin32Window), GetType(Action), GetType(String)}, Nothing)
        Dim publication = LoveWriterInstructions(publish)
        Dim writeIndex = publication.FindIndex(Function(item) TypeOf item.Item2 Is MethodInfo AndAlso
            item.Item2.DeclaringType Is GetType(ExcelDnaResultWriter) AndAlso item.Item2.Name = "WriteAuthorizedOutputBlock")
        Dim renderIndex = publication.FindLastIndex(Function(item) item.Item1.Value = OpCodes.Ldfld.Value AndAlso
            item.Item2.DeclaringType Is GetType(NativeWorksheetDrawing) AndAlso item.Item2.Name = "Render")
        Assert.IsTrue(writeIndex >= 0 AndAlso writeIndex < renderIndex, "The shared publisher writes the retained source before inspecting and rendering drawings.")
        For Each name In {"BuildPlotDataTable", "AddChart"}
            Dim renderer = Calls(GetType(graphics.PsmLovePlotExcel).GetMethod(name, BindingFlags.Public Or BindingFlags.Static))
            Assert.IsTrue(renderer.Any(Function(m) m.DeclaringType = GetType(PsmLovePlotProjection) AndAlso m.IsConstructor))
        Next
    End Sub
    <DataTestMethod><DataRow(0)><DataRow(1)><DataRow(2)><DataRow(3)><DataRow(4)><DataRow(5)><DataRow(6)><DataRow(7)>
    Public Sub ActualHostSourceTableFacadeMatchesFrozenWindowsWithoutExcel(id As Integer)
        Dim rows = PropensityScoreWorkflowFixture.LoveRows(id)
        Assert.AreEqual(MultivariateControlChartPreparationFixture.Hash(PropensityScoreWorkflowLegacy.BuildPlotDataTable(rows)), MultivariateControlChartPreparationFixture.Hash(graphics.PsmLovePlotExcel.BuildPlotDataTable(rows)))
        GetType(graphics.PsmLovePlotExcel).GetMethod("AddChart").Invoke(Nothing, New Object() {Nothing, rows, 420.0R, 20.0R, 720.0R, 420.0R})
    End Sub
    <DataTestMethod><DataRow(1, False)><DataRow(20, False)><DataRow(200, False)><DataRow(20, True)>
    Public Sub RawImporterKeepsAlignmentAndPhysicalRows(first As Integer, formula As Boolean)
        Dim spec As New PsmDataRawMatrixSpec With {
            .ModelRawInput = New Object(,) {{1.0R, 1.2R}, {0.0R, 1.3R}, {1.0R, 1.4R}, {0.0R, 1.5R}, {1.0R, 1.6R}, {0.0R, 1.7R}},
            .ModelVariableNames = {"t", "x"}, .TreatmentKey = "t", .SelectedCovariateKeys = New List(Of String) From {"x"},
            .EffectItems = New String() {"x"}, .TermSpecs = New Dictionary(Of String, TermSpec)(StringComparer.Ordinal),
            .OutcomeRawInput = New Object(,) {{10.0R}, {7.0R}, {Nothing}, {6.0R}, {9.0R}, {8.0R}}, .OutcomeVariableNames = {"y"},
            .SuppliedScoreRawInput = New Object(,) {{0.2R}, {0.21R}, {0.3R}, {0.31R}, {0.4R}, {0.41R}}, .SuppliedScoreVariableNames = {"ps"},
            .IdRawInput = New Object(,) {{"duplicate"}, {"duplicate"}, {"third"}, {"fourth"}, {"fifth"}, {"sixth"}}, .IdVariableNames = {"id"},
            .ScoreMethod = PsmScoreMethod.Supplied, .FirstSourceRow = first}
        If formula Then spec.FormulaText = "'x'"
        Dim imported As New psmData()
        imported.DataImportFromRawMatrices(spec)
        Assert.IsFalse(imported.bZeroValid)
        Assert.AreEqual(1, imported.DroppedRowsDuringAlignment)
        CollectionAssert.AreEqual({first, first + 1, first + 3, first + 4, first + 5}, imported.RowIds)
        CollectionAssert.AreEqual(imported.RowIds, imported.AlignedAxis.SourceRowIds())
        Assert.AreEqual(5, imported.Input.RowCount)
        Assert.AreEqual("duplicate", imported.AlignedAxis.Rows(0).Id)
        Assert.AreEqual("duplicate", imported.AlignedAxis.Rows(1).Id)
        CollectionAssert.AreEqual(imported.Input.CovariateNames, imported.AlignedAxis.ExpandedCovariates.ToArray())
        Assert.AreEqual(1, imported.AlignedAxis.DroppedRows)
    End Sub
    <TestMethod>
    Public Sub ExactLabelRetainsOriginalColumnOrderNothingBlankUnicodeAndDelimiter()
        Dim group = PsmExactGroup.FromCells({"Ω", Nothing, "B | C"})
        Assert.AreEqual("""Ω"" |  | ""B | C""", group.Label)
        Assert.AreNotEqual(group.Key, PsmExactGroup.FromCells({"Ω", "", "B | C"}).Key)
        Assert.AreEqual(""""" | """" | """"", PsmExactGroup.FromCells({"", "", ""}).Label)
        Assert.AreEqual("A | B", PsmExactGroup.FromCells({"A | B"}).Label)
    End Sub
    <DataTestMethod><DataRow("")><DataRow("sk-SK")>
    Public Sub WindowsCultureParsingFeedsTypedOptionsUnchanged(culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim text = 0.2R.ToString(CultureInfo.CurrentCulture)
            Dim parsed = UIprocedures.ParseUiDouble(text, "caliper")
            Dim options = PropensityScoreWorkflowFixture.Options(0, 0, 0)
            options.StandardOptions.Caliper = parsed : options.StandardOptions.CaliperScale = PsmCaliperScale.RawPropensityScore
            Assert.AreEqual(0.2R, New PsmRequestSelection(options).CreateEffectiveOptions().StandardOptions.Caliper)
            Assert.AreEqual(5, UIprocedures.ParseUiInteger("5", "strata"))
            Assert.ThrowsException(Of FormatException)(Sub() UIprocedures.ParseUiInteger("1.2", "strata"))
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub RawCategoricalAndInteractionDesignRemainsHostOwned(useFormula As Boolean)
        Dim spec As New PsmDataRawMatrixSpec With {
            .ModelRawInput = New Object(,) {{1.0R, 1.2R, 1.0R}, {0.0R, 1.3R, 2.0R}, {1.0R, 1.4R, 1.0R}, {0.0R, 1.5R, 2.0R}, {1.0R, 1.6R, 1.0R}, {0.0R, 1.7R, 2.0R}},
            .ModelVariableNames = {"t", "x", "site"}, .TreatmentKey = "t", .SelectedCovariateKeys = New List(Of String) From {"x", "site"},
            .TermSpecs = New Dictionary(Of String, TermSpec)(StringComparer.Ordinal),
            .OutcomeRawInput = New Object(,) {{10.0R}, {7.0R}, {9.0R}, {6.0R}, {9.0R}, {8.0R}}, .OutcomeVariableNames = {"y"},
            .ExactGroupRawInput = New Object(,) {{"Ω", "A"}, {"Ω", "A"}, {"Ω", "B"}, {"Ω", "B"}, {"Ω", "A"}, {"Ω", "A"}}, .ExactGroupVariableNames = {"site", "other"}, .FirstSourceRow = 77}
        If useFormula Then spec.FormulaText = "'x' + factor('site') + 'x':factor('site')"
        Dim imported As New psmData
        imported.DataImportFromRawMatrices(spec)
        Assert.AreEqual(6, imported.Input.RowCount)
        Assert.AreEqual(If(useFormula, 3, 2), imported.Input.CovariateCount)
        Assert.AreEqual("77", imported.Input.Ids(0))
        Assert.AreEqual("Ω | A", imported.AlignedAxis.Rows(0).ExactLabel)
        Assert.IsTrue(imported.AlignedAxis.HasExactGroups)
        Assert.IsFalse(imported.AlignedAxis.HasSuppliedScores)
        CollectionAssert.AreEqual(imported.Input.CovariateNames, imported.AlignedAxis.ExpandedCovariates.ToArray())
        For i = 0 To imported.Input.RowCount - 1
            Assert.AreEqual(imported.RowIds(i), imported.AlignedAxis.Rows(i).SourceRow.Value)
            For j = 0 To imported.Input.CovariateCount - 1
                Assert.AreEqual(imported.ExpandedData(i, j + 1), imported.Input.Covariates(i, j))
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub RawTextModelCovariatesRetainExistingNumericImportRejection()
        Dim spec As New PsmDataRawMatrixSpec With {.ModelRawInput = New Object(,) {{1.0R, "A"}, {0.0R, "B"}}, .ModelVariableNames = {"t", "site"}, .TreatmentKey = "t", .SelectedCovariateKeys = New List(Of String) From {"site"}, .TermSpecs = New Dictionary(Of String, TermSpec), .OutcomeRawInput = New Object(,) {{10.0R}, {7.0R}}, .OutcomeVariableNames = {"y"}}
        Dim imported As New psmData
        imported.DataImportFromRawMatrices(spec)
        Assert.IsTrue(imported.bZeroValid)
        Assert.IsNull(imported.Input)
        Assert.IsNull(imported.AlignedAxis)
    End Sub
End Class
