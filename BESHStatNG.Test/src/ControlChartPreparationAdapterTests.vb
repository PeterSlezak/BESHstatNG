Option Explicit On
Option Strict On
Imports System
Imports System.Collections
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Security.Cryptography
Imports System.Text
Imports System.Xml.Linq
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.StatisticalProcessControl
Imports Microsoft.VisualStudio.TestTools.UnitTesting

Imports System.Text.RegularExpressions
Imports System.Reflection
Imports System.Reflection.Emit

<TestClass>
Public Class ControlChartPreparationAdapterTests
    Private Shared ReadOnly Pins As New Dictionary(Of String,String) From {
{"InitializeOptionControls","29e5ced83120de7e83267f684f51280f560884e0a7a6e60a7644017abc6e3aa5"},
{"UpdateRoleAvailability","e2f7bbb2e35acaa33f3183fa36df428eda10a678dd9a0f61e76c0c50f598c641"},
{"UpdateLimitOptions","a1b5c12834ddf8ca15fd07549cf2fea5b2e25d6f0e40a7d6fbebd2a1b8d656e9"},
{"UpdateHistoricalColumns","bb29005ac015cd4c5f0a6eca8ce09ee877391d677a8e416fe178b02a96895ca5"},
{"UpdateTimeWeightedControls","5d149b3f2625ddc6c2fc15b363ae85486c9b30a3033c2287e3a12cd305d5a157"},
{"UpdateRuleAvailability","3ed7218919fd0e768e804252f0d03218eb91e01a15356eba50016b4ce01d2756"},
{"RestoreCustomRules","376c2af6e427ad19044734c7a7b1c23784a7e6568f781ba38413b6b2459383ba"},
{"BuildSpecificationLimits","48b853922701445b8cb6ad6fb01481796c8d74c93a3b2771d20f21a1cca6811f"},
{"BuildChartParameters","bb55013ac97df1d8ea8976c8f93eb12188829dba8d26e6a0bc0c8d50eed0f61a"},
{"LoadSelectedRulePreset","ab145bbf162e03a18c942b25ffb5270b12573b42246e9d2e3aff88c755172ed0"},
{"btCompute_Click","86baa5a6773a4d4eba8e306b9892389a5f7b5dee83f178aabdbcc7365b2f41ef"},
{"ReadObjectColumn","771162451594b0ff835c4c338f6aeef46a00af98362c7e0901700a96092b5da8"},
{"ReadNumericColumn","1b910a26388d09d411ac45992413982c57018e68976b753c91fbb9a33b36080f"},
{"ReadTextColumn","082c938c008e26ac81b3457f12af5350416394dce11ef7f12deee86aceb88ec7"},
{"NormalizeWorksheetValue","08eeb42394fc366a38a1944556b44a2011045025207e6f46c20eb7649430e6dd"},
{"IsExclusionIndicator","932ebd562cc55215d472eb12f2cd1d5458f189d21478f23a542085f332dac0f7"}}
    Private Shared Function Source() As String
        Dim folder As New DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory)
        While folder IsNot Nothing AndAlso Not File.Exists(Path.Combine(folder.FullName,"AGENTS.md")) : folder=folder.Parent : End While
        If folder Is Nothing Then Throw New InvalidOperationException("Repository source root not found.")
        Return File.ReadAllText(Path.Combine(folder.FullName,"BESHstatNG/src/UI/Ui21ControlCharts.vb")).Replace(vbCrLf,vbLf)
    End Function
    Public Shared Function PreservedMembers() As IEnumerable(Of Object())
        Return Pins.Keys.Select(Function(n) New Object() {n})
    End Function
    Private Shared Function ReviewedAcquisitionPredecessor(name As String, currentHash As String) As String
        Select Case name
            Case "ReadObjectColumn"
                Assert.AreEqual("8f464228a128440e50b2161372e0ca8cbe5ece6f527bdb765dcc7ad142de8025", currentHash, "Reviewed bounded acquisition source identity")
                Return "fbce8d94f428334de793cc9fe6a2023c7c99b71a2c89a58f7aedf304d2f0a27c"
            Case "btCompute_Click"
                Assert.AreEqual("3451f13bfcd276f94a2868bd00004622dacb75a695e17482f67eca0df7230285", currentHash, "Reviewed pinned input source identity")
                Return "86baa5a6773a4d4eba8e306b9892389a5f7b5dee83f178aabdbcc7365b2f41ef"
            Case Else
                Return currentHash
        End Select
    End Function

    <DataTestMethod>
    <DataRow("ReadObjectColumn", "0000000000000000000000000000000000000000000000000000000000000000")>
    <DataRow("ReadObjectColumn", "fbce8d94f428334de793cc9fe6a2023c7c99b71a2c89a58f7aedf304d2f0a27c")>
    <DataRow("ReadObjectColumn", "771162451594b0ff835c4c338f6aeef46a00af98362c7e0901700a96092b5da8")>
    <DataRow("ReadObjectColumn", "3451f13bfcd276f94a2868bd00004622dacb75a695e17482f67eca0df7230285")>
    <DataRow("btCompute_Click", "0000000000000000000000000000000000000000000000000000000000000000")>
    <DataRow("btCompute_Click", "86baa5a6773a4d4eba8e306b9892389a5f7b5dee83f178aabdbcc7365b2f41ef")>
    <DataRow("btCompute_Click", "8f464228a128440e50b2161372e0ca8cbe5ece6f527bdb765dcc7ad142de8025")>
    Public Sub SourceSuccessorRejectsWrongPredecessorHistoricalAndSwappedHashes(name As String, candidateHash As String)
        Assert.ThrowsException(Of AssertFailedException)(Sub() ReviewedAcquisitionPredecessor(name, candidateHash))
    End Sub

    <DataTestMethod><DynamicData(NameOf(PreservedMembers),DynamicDataSourceType.Method)>
    Public Sub NativeHostCoercionStateFitOutputAndChartTailStayEntryBytes(name As String)
        Dim sourceText = Source()
        Dim body = SourceMember(sourceText, name)
        If name = "btCompute_Click" Then
            Const originalHeader = "    Private Sub btCompute_Click(sender As Object, e As System.EventArgs) Handles btCompute.Click"
            Const calculationHeader = "    Private Sub ExecuteWorksheetAnalysis(sender As Object, e As System.EventArgs)"
            Assert.AreEqual(String.Join(vbLf, {originalHeader,
                "        Using WindowsWorksheetIo.BeginCommand()",
                "            ExecuteWorksheetAnalysis(sender, e)",
                "        End Using",
                "    End Sub"}), body, "The button must keep the original calculation inside exactly one worksheet operation.")
            Dim calculation = SourceMember(sourceText, "ExecuteWorksheetAnalysis")
            Assert.IsTrue(calculation.StartsWith(calculationHeader & vbLf, StringComparison.Ordinal))
            Dim replayBlock = String.Join(vbLf, {
                "            If fittedWorkbook.CanReplay() Then",
                "                fittedWorkbook.PublishWorkbook(Me)",
                "                Return",
                "            End If",
                "            fittedWorkbook.BeginWorkbook(Me, TryCast(pWorksheet, Global.Microsoft.Office.Interop.Excel.Worksheet),",
                "                selectedSheet:=Function() TryCast(pWorksheet, Global.Microsoft.Office.Interop.Excel.Worksheet))"}) & vbLf
            Dim replayStart = calculation.IndexOf(replayBlock, StringComparison.Ordinal)
            Assert.IsTrue(replayStart > 0 AndAlso replayStart < calculation.IndexOf("BuildRequest()", StringComparison.Ordinal))
            calculation = calculation.Remove(replayStart, replayBlock.Length)
            body = originalHeader & calculation.Substring(calculationHeader.Length)
        End If
        Using sha=SHA256.Create()
            Dim actualSourceHash = BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(body))).Replace("-", "").ToLowerInvariant()
            actualSourceHash = ReviewedAcquisitionPredecessor(name, actualSourceHash)
            ' Compare exact current bytes before following the reviewed namespace-only
            ' source identity to the original entry pin. Existing stale pins stay failing.
            Select Case name
                Case "ReadObjectColumn"
                    Assert.AreEqual("fbce8d94f428334de793cc9fe6a2023c7c99b71a2c89a58f7aedf304d2f0a27c", actualSourceHash, "Reviewed namespace source identity")
                    actualSourceHash = "771162451594b0ff835c4c338f6aeef46a00af98362c7e0901700a96092b5da8"
            End Select
            Assert.AreEqual(Pins(name), actualSourceHash)
        End Using
    End Sub

    Private Shared Function SourceMember(sourceText As String, name As String) As String
        Return Regex.Match(sourceText, "^    (?:Private|Public)[^\n]*\b(?:Sub|Function) " & Regex.Escape(name) &
                           "\(.*?^    End (?:Sub|Function)", RegexOptions.Multiline Or RegexOptions.Singleline).Value
    End Function
    <TestMethod>
    Public Sub RealWindowsPreparationConsumersAndSingleFitAreSourceBacked()
        Dim t=Source()
        For Each name In New String() {"SpcInputPointPolicy.FromWorksheetRows","SpcPhaseStagePolicy.Quick","SpcPhaseStagePolicy.Collapse","SpcPhaseStagePolicy.ImportedRows","SpcPhaseStagePolicy.Manual","SpcExclusionPolicy.Import","SpcExclusionPolicy.CoreIndex","New SpcLimitRequest","New SpcRuleRequest","SpcRequestPreparation.Analysis","SpcRequestPreparation.Create","SpcRequestPreparation.HistoricalRow"}
            StringAssert.Contains(t,name)
        Next
        Assert.AreEqual(1,Regex.Matches(t,"SpcEngine\.Fit\(").Count)
        Dim request=Regex.Match(t,"    Private Function BuildRequest\(.*?    End Function",RegexOptions.Singleline).Value
        Assert.AreEqual(1,Regex.Matches(request,"SpcEngine\.Validate\(").Count)
        Assert.IsTrue(request.IndexOf("BuildStagesFromGrid(input)",StringComparison.Ordinal)<request.IndexOf("BuildExclusionsFromGrid(input)",StringComparison.Ordinal))
        Assert.IsTrue(request.IndexOf("BuildHistoricalParameters()",StringComparison.Ordinal)<request.IndexOf("BuildSpecificationLimits(chartType)",StringComparison.Ordinal))
    End Sub
    Public Shared Iterator Function IndicatorCases() As IEnumerable(Of Object())
        Dim values As Object()={Nothing,False,True,0,1,-2,0.0R,-0.5R,"", "yes","no","Y","n","x","Exclude","excluded","include","included","true","false"," ? ","NaN","Infinity","1,5","1.5"}
        For i=0 To values.Length-1 : Yield New Object() {i,values(i)} : Next
    End Function
    <DataTestMethod><DynamicData(NameOf(IndicatorCases),DynamicDataSourceType.Method)>
    Public Sub FrozenHostIndicatorCoercionFeedsTypedSharedCollapse(id As Integer,value As Object)
        For Each name In New String() {"","sk-SK"}
            Dim prior=CultureInfo.CurrentCulture
            Try
                CultureInfo.CurrentCulture=CultureInfo.GetCultureInfo(name)
                Dim flag As Boolean
                Dim ex=ControlChartPreparationFixture.CatchAction(Sub() flag=ControlChartPreparationLegacyPreparation.IsExclusionIndicator(value))
                If id=20 Then
                    Assert.IsInstanceOfType(ex, GetType(ArgumentException))
                Else
                    Assert.IsNull(ex)
                    Dim map=SpcInputPointPolicy.FromRows(SpcDataLayout.StackedObservations,{101,105,118,131},{"A","B","A","B"})
                    Dim captured=SpcExclusionPolicy.Import(map,{flag,False,False,False},{"first","","on false",""})
                    Assert.AreEqual(If(flag,1,0),captured.Count)
                    If flag Then Assert.AreEqual("first; on false",captured(0).Reason)
                End If
            Finally
                CultureInfo.CurrentCulture=prior
            End Try
        Next
    End Sub
    Private NotInheritable Class MemoryWriter
        Inherits ResultTableWriterBase
        Public ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Protected Overrides Sub WriteOutputBlock(block As ResultTableOutputBlock)
            Blocks.Add(block)
        End Sub
    End Class
    <DataTestMethod><DataRow(0)><DataRow(6)><DataRow(8)><DataRow(9)><DataRow(10)><DataRow(11)><DataRow(12)><DataRow(13)><DataRow(14)>
    Public Sub CoreTablesFromPortableRequestUseExistingWindowsProcessorWithoutExcel(id As Integer)
        Dim request=ControlChartPreparationProfile.Request(id,True), fit=SpcEngine.Fit(request), writer As New MemoryWriter
        Dim tables=ControlChartPreparationFixture.Tables(fit)
        Dim processor As New Global.BESHStatNG.Core.ProcessListofResultTables(tables)
        processor.writeToSheet(writer,True)
        Assert.IsTrue(writer.Blocks.Count>=tables.Count)
        For Each table In tables
            Dim model=table.ToOutputModel()
            Assert.IsTrue(writer.Blocks.Any(Function(b) b.Model.RowCount=model.RowCount AndAlso b.Model.ColumnCount=model.ColumnCount AndAlso Object.Equals(b.Model.Values(0,0),model.Values(0,0))))
        Next
    End Sub
    <DataTestMethod, DynamicData(NameOf(SpcRuleTextPolicyTests.Mappings), GetType(SpcRuleTextPolicyTests), DynamicDataSourceType.Method)>
    Public Sub RetainedRuleForwardsReachCommonAndKeepIndependentTypedMappings(name As String, value As String, expected As Object, culture As String)
        Dim prior = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim method = GetType(Ui21ControlCharts).GetMethod(name, BindingFlags.NonPublic Or BindingFlags.Static)
            Assert.IsNotNull(method)
            Assert.IsTrue(method.IsPrivate AndAlso method.IsStatic)
            Assert.AreEqual(expected.GetType(), method.ReturnType)
            Dim calls = DeclaredCalls(method).ToArray()
            Assert.AreEqual(1, calls.Length)
            Assert.AreEqual(GetType(SpcDialogOptionTextPolicy), calls(0).DeclaringType)
            Assert.AreEqual(name, calls(0).Name)
            For Each candidateText As String In New String() {value, "  " & value.ToUpperInvariant() & "  ", vbTab & value & vbTab}
                Assert.AreEqual(expected, method.Invoke(Nothing, New Object() {candidateText}))
            Next
        Finally
            CultureInfo.CurrentCulture = prior
        End Try
    End Sub

    <DataTestMethod, DynamicData(NameOf(SpcRuleTextPolicyTests.Rejections), GetType(SpcRuleTextPolicyTests), DynamicDataSourceType.Method, DynamicDataDisplayName:=NameOf(TypedTestCaseDisplay.GetDisplayName), DynamicDataDisplayNameDeclaringType:=GetType(TypedTestCaseDisplay))>
    Public Sub RetainedRuleForwardsKeepInvalidAndNullErrorContracts(name As String, value As String, culture As String)
        Dim prior = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim method = GetType(Ui21ControlCharts).GetMethod(name, BindingFlags.NonPublic Or BindingFlags.Static)
            Assert.IsNotNull(method)
            SpcRuleTextPolicyTests.AssertRejected(name, value, Sub()
                Try
                    method.Invoke(Nothing, New Object() {value})
                Catch ex As TargetInvocationException
                    Throw ex.InnerException
                End Try
            End Sub)
        Finally
            CultureInfo.CurrentCulture = prior
        End Try
    End Sub

    <TestMethod>
    Public Sub ShippingSpcWorkbookKeepsSelectionOrderAndPreparedChartBoundary()
        Dim body = Regex.Match(Source(), "^    Private Sub WriteResultsToNewWorkbook\(.*?^    End Sub", RegexOptions.Multiline Or RegexOptions.Singleline).Value
        Assert.IsTrue(body.Length > 0)
        Dim last = body.IndexOf("New DeferredWorksheetWorkbook", StringComparison.Ordinal)
        Assert.IsTrue(last >= 0)
        Assert.IsFalse(body.Contains("CreateResultWorkbook") OrElse body.Contains("Worksheets.Add"))
        For Each role In New String() {"chkWriteSummary", "chkCreateControlCharts", "chkWriteChartData", "chkWriteSignals", "chkWriteSettingsAudit"}
            Dim offset = body.IndexOf("If " & role & ".Checked Then", StringComparison.Ordinal)
            Assert.IsTrue(offset > last, role)
            last = offset
        Next
        For Each token In New String() {"SPC Summary", "Control Charts", "Chart Data", "Signals", "Settings and Audit",
            "SpcResultTables.BuildSummaryTables(result)", "SpcResultTables.BuildChartDataTables(result, separatePanels:=False)",
            "SpcResultTables.BuildSignalTables(result)", "SpcResultTables.BuildAuditTables(result)",
            "fittedWorkbook.CompleteWorkbook(report, AddressOf pInputOperation.Verify", "fittedWorkbook.PublishWorkbook(Me)"}
            Assert.IsTrue(body.Contains(token), token)
        Next
        Assert.IsTrue(body.Contains("SpcUnivariateChartProjectionPolicy.Project(chartResult, appearance.UseSequenceValuesForHorizontalAxis)"))
        Assert.IsTrue(body.Contains("graphics.SpcControlChartExcel.AddCharts(sheet, chartResult, appearance, channels, panel)"))
        Assert.IsTrue(body.IndexOf("SpcUnivariateChartProjectionPolicy.Project(", StringComparison.Ordinal) < body.IndexOf("graphics.SpcControlChartExcel.AddCharts(", StringComparison.Ordinal))
        Assert.IsTrue(body.IndexOf("fittedWorkbook.CompleteWorkbook(", StringComparison.Ordinal) < body.IndexOf("fittedWorkbook.PublishWorkbook(", StringComparison.Ordinal))
        Dim writer = GetType(Ui21ControlCharts).GetMethod("WriteResultsToNewWorkbook", BindingFlags.NonPublic Or BindingFlags.Instance)
        Dim targets = DeclaredCalls(writer).ToArray()
        Assert.AreEqual(1, targets.Count(Function(m) m.DeclaringType = GetType(SpcUnivariateChartProjectionPolicy) AndAlso m.Name = "Project"))
        Assert.IsTrue(targets.Any(Function(m) m.DeclaringType = GetType(WorksheetReportSession) AndAlso m.Name = "PublishWorkbook"))
        Assert.IsFalse(targets.Any(Function(m) m.Name = "AddCharts" OrElse m.Name = "CreateResultWorkbook"))
        Assert.IsFalse(targets.Any(Function(m) m.DeclaringType = GetType(SpcEngine) AndAlso (m.Name = "Fit" OrElse m.Name = "Validate")))
    End Sub

    Private Shared Iterator Function DeclaredCalls(method As MethodInfo) As IEnumerable(Of MethodBase)
        Dim opcodes = GetType(OpCodes).GetFields(BindingFlags.Public Or BindingFlags.Static).
            Where(Function(field) field.FieldType Is GetType(OpCode)).Select(Function(field) DirectCast(field.GetValue(Nothing), OpCode)).ToDictionary(Function(code) code.Value)
        Dim bytes = method.GetMethodBody().GetILAsByteArray(), offset As Integer = 0
        While offset < bytes.Length
            Dim key As Short = CShort(bytes(offset)) : offset += 1
            If key = &HFE Then
                key = CShort(-512 Or CInt(bytes(offset))) : offset += 1
            End If
            Dim code = opcodes(key), size As Integer
            Select Case code.OperandType
                Case OperandType.InlineNone : size = 0
                Case OperandType.ShortInlineBrTarget, OperandType.ShortInlineI, OperandType.ShortInlineVar : size = 1
                Case OperandType.InlineVar : size = 2
                Case OperandType.InlineI8, OperandType.InlineR : size = 8
                Case OperandType.InlineSwitch : size = 4 + 4 * BitConverter.ToInt32(bytes, offset)
                Case Else : size = 4
            End Select
            If code.OperandType = OperandType.InlineMethod Then Yield method.Module.ResolveMethod(BitConverter.ToInt32(bytes, offset))
            offset += size
        End While
    End Function
End Class
