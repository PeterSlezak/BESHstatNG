Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Reflection
Imports System.Runtime.Remoting.Messaging
Imports System.Runtime.Remoting.Proxies
Imports System.Runtime.Serialization
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common.Nca
Imports BESHStatNG.WorksheetFunctions
Imports ExcelDna.Integration
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel = Microsoft.Office.Interop.Excel

<TestClass>
Public Class NcaFormulaWindowsTests
    Private Shared ReadOnly ScalarSuffixes As String() = {
        "Cmax", "Tmax", "Clast", "Tlast", "AUCt", "AUMCt", "MRTt", "Lambdaz", "Thalf", "AUCi",
        "AUMCi", "MRTi", "CL", "Vd", "Clast_pre", "AUCi_pre", "AUMCi_pre", "MRTi_pre", "CL_pre", "Vd_pre"}
    Private Shared ReadOnly DoseScalars As New HashSet(Of String)({"CL", "Vd", "CL_pre", "Vd_pre"}, StringComparer.Ordinal)

    Friend Shared Function ExportNames() As String()
        Return ScalarSuffixes.Concat({"NCA", "PARAMS"}).Select(Function(suffix) "BESH.PK." & suffix).ToArray()
    End Function

    Private Shared Function Exports() As Dictionary(Of String, MethodInfo)
        Return GetType(NcaWorksheetUdfs).Assembly.GetTypes().
            SelectMany(Function(owner) owner.GetMethods(BindingFlags.Public Or BindingFlags.Static Or BindingFlags.DeclaredOnly)).
            Where(Function(method) If(method.GetCustomAttribute(Of ExcelFunctionAttribute)()?.Name, String.Empty).StartsWith("BESH.PK.", StringComparison.OrdinalIgnoreCase)).
            ToDictionary(Function(method) method.GetCustomAttribute(Of ExcelFunctionAttribute)().Name, StringComparer.OrdinalIgnoreCase)
    End Function

    <TestMethod>
    Public Sub WindowsExportsResolveAndMatchAnalyticBolus()
        Dim exportsByName = Exports()
        CollectionAssert.AreEquivalent(ExportNames(), exportsByName.Keys.ToArray())
        CollectionAssert.AreEqual(ScalarSuffixes, NcaFormulaCatalog.Scalars.Select(Function(item) item.Suffix).ToArray())
        For Each name In ExportNames()
            Dim method = exportsByName(name)
            Dim attribute = method.GetCustomAttribute(Of ExcelFunctionAttribute)()
            Assert.IsTrue(method.IsPublic AndAlso method.IsStatic, name)
            Assert.AreEqual(GetType(NcaWorksheetUdfs), method.DeclaringType, name)
            Assert.IsFalse(attribute.IsThreadSafe, name)
            Assert.IsFalse(attribute.IsMacroType, name)
            StringAssert.EndsWith(attribute.HelpTopic, "/udf/pharmacokinetics/")
            Dim suffix = name.Substring("BESH.PK.".Length)
            Dim expected As String()
            Dim required As Integer
            Select Case suffix
                Case "PARAMS"
                    expected = {"handle"}
                    required = 1
                Case "NCA"
                    expected = {"time", "conc", "dose", "route", "timeUnit", "concUnit", "doseUnit", "integration", "terminalMask",
                                "infusionDuration", "ivOrigin", "suppliedC0", "lloq", "cutoff", "partialStart", "partialEnd"}
                    required = 4
                Case Else
                    Dim dose = DoseScalars.Contains(suffix)
                    expected = If(dose, {"time", "conc", "dose"}, {"time", "conc"}).Concat({"route", "integration", "term", "Tinf"}).ToArray()
                    required = If(dose, 3, 2)
            End Select
            Dim parameters = method.GetParameters()
            CollectionAssert.AreEqual(expected, parameters.Select(Function(parameter) parameter.GetCustomAttribute(Of ExcelArgumentAttribute)().Name).ToArray())
            For index = 0 To parameters.Length - 1
                Dim argument = parameters(index).GetCustomAttribute(Of ExcelArgumentAttribute)()
                Assert.AreEqual(index >= required, parameters(index).IsOptional, name)
                If index >= required Then Assert.IsNull(parameters(index).DefaultValue, name)
                Assert.AreEqual({"time", "conc", "term", "terminalMask"}.Contains(argument.Name), argument.AllowReference, name)
                Assert.IsFalse(String.IsNullOrWhiteSpace(argument.Description), name)
            Next
        Next

        Dim k = Math.Log(2)
        Dim auc = 15 / k
        Dim aumc = 15 / (k * k) - 4 / k
        Dim expectedMetrics As Double() = {16, 0, 1, 4, auc, aumc, aumc / auc, k, 1,
            16 / k, 16 / (k * k), 1 / k, 10 * k, 10, 1, 16 / k, 16 / (k * k), 1 / k, 10 * k, 10}
        Dim times = Column(0, 1, 2, 3, 4)
        Dim conc = Column(16, 8, 4, 2, 1)
        Dim mask = Column(False, False, True, True, True)
        Dim scope = New WindowsNcaFormulaScope()
        scope.ObserveWorkbook("book", Sheets("[Bolus]Data", "bolus-data"))
        Dim host = NewHost(scope, Caller(6, 0, 4, "[Bolus]Data"))
        NcaWorksheetUdfs.WithTestHost(host,
            Sub()
                Dim token = DirectCast(CallPublic(exportsByName, "NCA", times, conc, 160.0R, "BOLUS",
                                                  ExcelMissing.Value, ExcelMissing.Value, ExcelMissing.Value, "LOG-LINEAR", mask), String)
                Dim spill = DirectCast(CallPublic(exportsByName, "PARAMS", token), Object(,))
                Assert.AreEqual(5, spill.GetLength(1))
                CollectionAssert.AreEqual({"Endpoint", "Value", "Unit", "Status", "Tail"},
                                          Enumerable.Range(0, 5).Select(Function(c) CStr(spill(0, c))).ToArray())
                For index = 0 To ScalarSuffixes.Length - 1
                    Dim suffix = ScalarSuffixes(index)
                    Dim arguments As Object() = If(DoseScalars.Contains(suffix),
                        New Object() {times, conc, 160.0R, "BOLUS", "LOG-LINEAR", mask}, New Object() {times, conc, "BOLUS", "LOG-LINEAR", mask})
                    Dim actual = CallPublic(exportsByName, suffix, arguments)
                    AssertNumber(expectedMetrics(index), actual, suffix)
                    Assert.AreEqual(CDbl(actual), CDbl(SpillValue(spill, suffix)), suffix)
                Next
                AssertNumber(22.5, NcaWorksheetUdfs.PKAUCt(times, conc, "BOLUS", ExcelMissing.Value), "default linear AUCt")
                AssertNumber(24, NcaWorksheetUdfs.PKAUMCt(times, conc, "BOLUS", ExcelMissing.Value), "default linear AUMCt")
                AssertNumber(10, SpillValue(spill, "vss-observed"), "Vss")
                Assert.AreEqual(ExcelError.ExcelErrorValue, NcaWorksheetUdfs.PKCL(times, conc, ExcelMissing.Value, "BOLUS"))
            End Sub)
    End Sub

    <TestMethod>
    Public Sub WindowsDomainErrorsAndReferencePreflight()
        Dim rangeReads = 0
        Dim maximum = 9L
        Dim scope = New WindowsNcaFormulaScope()
        scope.ObserveWorkbook("book", Sheets("[Test]Input", "input"))
        Dim host = New WindowsNcaFormulaHost(scope, Function() Caller(6, 0, 4, "[Test]Input"),
            Function(reference)
                rangeReads += 1
                Return If(reference.ColumnFirst = 0, Column(0, 1, 2, 3, 4), Column(16, 8, 4, 2, 1))
            End Function,
            Function() Tuple.Create(maximum, 20L))
        Dim t = Column(0, 1, 2, 3, 4)
        Dim c = Column(16, 8, 4, 2, 1)
        NcaWorksheetUdfs.WithTestHost(host,
            Sub()
                Dim timeRange As New ExcelReference(1, 5, 0, 0, New IntPtr(6))
                Dim concRange As New ExcelReference(1, 5, 1, 1, New IntPtr(6))
                Assert.AreEqual(ExcelError.ExcelErrorNum, NcaWorksheetUdfs.PKCmax(timeRange, concRange))
                Assert.AreEqual(0, rangeReads)
                maximum = 100
                Dim incomplete As New ExcelReference(1, 6, 0, 0, New IntPtr(6))
                Assert.AreEqual(ExcelError.ExcelErrorValue, NcaWorksheetUdfs.PKCmax(incomplete, concRange))
                Assert.AreEqual(1, rangeReads)
                AssertNumber(16, NcaWorksheetUdfs.PKCmax(timeRange, concRange), "complete reference acquisition")
                Assert.AreEqual(3, rangeReads)
                maximum = Long.MaxValue
                Dim tallTime As New ExcelReference(1, 262145, 0, 0, New IntPtr(6))
                Dim tallConcentration As New ExcelReference(1, 262145, 1, 1, New IntPtr(6))
                Assert.AreEqual(ExcelError.ExcelErrorNum, NcaWorksheetUdfs.PKCmax(tallTime, tallConcentration),
                                "independent acquisition memory budget with unlimited worksheet settings")
                Assert.AreEqual(3, rangeReads, "reject the full profile before any range read")
                Assert.AreEqual(ExcelError.ExcelErrorDiv0, NcaWorksheetUdfs.PKCmax(t, Column(0, 1, ExcelError.ExcelErrorDiv0, 2, 1)))
                Assert.AreEqual(ExcelError.ExcelErrorRef, NcaWorksheetUdfs.PKCmax(t, c, ExcelError.ExcelErrorRef))
                Assert.AreEqual(ExcelError.ExcelErrorValue, NcaWorksheetUdfs.PKCmax(t, Column(0, 1, "#DIV/0!", 2, 1)))
                Dim gap = Column(0, 1, ExcelEmpty.Value, 2, 1)
                AssertNumber(2, NcaWorksheetUdfs.PKCmax(t, gap), "measured peak remains available with a gap")
                Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKAUCt(t, gap))
                AssertNumber(3.5, NcaWorksheetUdfs.PKAUCt(t, Column(0, 1, 0, 2, 1)), "numeric zero remains an observation")
                Assert.AreEqual(ExcelError.ExcelErrorValue, NcaWorksheetUdfs.PKCmax(t, c, ExcelEmpty.Value))
                Assert.AreEqual(ExcelError.ExcelErrorValue, NcaWorksheetUdfs.PKCmax(t, c, ExcelMissing.Value, ExcelMissing.Value, 4.0R))
                Assert.AreEqual(ExcelError.ExcelErrorNum, NcaWorksheetUdfs.PKCL(t, c, 0.0R))
                Assert.AreEqual(ExcelError.ExcelErrorNum, NcaWorksheetUdfs.PKCmax(t, c, "INFUSION"))
                Assert.AreEqual(ExcelError.ExcelErrorValue, NcaWorksheetUdfs.PKCmax(t, c, "UNKNOWN"))
                Assert.AreEqual(ExcelError.ExcelErrorValue, NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS", "fortnight"))
                Assert.AreEqual(ExcelError.ExcelErrorNum, NcaWorksheetUdfs.PKPARAMS(NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS")))
            End Sub)
    End Sub

    <TestMethod>
    Public Sub WindowsHandlesStayWithProducerAndWorkbookEpoch()
        Dim scope = New WindowsNcaFormulaScope(capacity:=3)
        Dim active = Caller(11, 0, 4, "[First]PK")
        Dim host = NewHost(scope, Function() active)
        scope.ObserveWorkbook("one-physical-book", Sheets("[First]PK", "first-tab"))
        scope.ObserveWorkbook("two-physical-book", Sheets("[Second]PK", "second-tab"))
        Dim t = Column(0, 1, 2, 3, 4)
        Dim c = Column(16, 8, 4, 2, 1)
        NcaWorksheetUdfs.WithTestHost(host,
            Sub()
                Dim first = NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS")
                Assert.IsInstanceOfType(first, GetType(String))
                Assert.AreEqual(first, NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS"))
                active = Caller(11, 0, 7, "[First]PK")
                Dim otherProducer = NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS")
                Assert.AreNotEqual(first, otherProducer)
                active = Caller(12, 0, 4, "[Second]PK")
                Dim otherWorkbook = NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS")
                Assert.AreNotEqual(first, otherWorkbook)
                Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(first))
                active = Caller(111, 0, 4, "[First]PK")
                Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(first))
                active = Caller(11, 0, 4, "[First]PK")
                Assert.IsInstanceOfType(NcaWorksheetUdfs.PKPARAMS(otherProducer), GetType(Object(,)))
                Dim edited = NcaWorksheetUdfs.PKNCA(t, Column(16, 7, 4, 2, 1), 160.0R, "BOLUS")
                Assert.AreNotEqual(edited, first)
                Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(first))
                AssertNumber(21.5, SpillValue(DirectCast(NcaWorksheetUdfs.PKPARAMS(edited), Object(,)), "AUCt"), "edited AUCt")
                Assert.AreEqual(ExcelError.ExcelErrorNum, NcaWorksheetUdfs.PKNCA(t, c, 0.0R, "BOLUS"))
                Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(edited))
                Assert.IsInstanceOfType(NcaWorksheetUdfs.PKPARAMS(otherProducer), GetType(Object(,)))
                Dim allTerminal = Column(0, 1, 1, 1, 1)
                Dim lastThree = Column(0, 0, 1, 1, 1)
                Dim manual = NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS", terminalMask:=allTerminal)
                Dim maskChange = NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS", terminalMask:=lastThree)
                Assert.AreNotEqual(manual, maskChange)
                Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(manual))
                Dim cl = CDbl(SpillValue(DirectCast(NcaWorksheetUdfs.PKPARAMS(maskChange), Object(,)), "CL"))
                Dim doseChange = NcaWorksheetUdfs.PKNCA(t, c, 320.0R, "BOLUS", terminalMask:=lastThree)
                Assert.AreNotEqual(maskChange, doseChange)
                Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(maskChange))
                AssertNumber(2 * cl, SpillValue(DirectCast(NcaWorksheetUdfs.PKPARAMS(doseChange), Object(,)), "CL"), "dose-only edit")
                scope.SheetChanged("one-physical-book", "[First]PK", "first-tab", 0, 0, 6, 9)
                Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(otherProducer))
                Dim beforeClose = NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS")
                scope.WorkbookClosing("one-physical-book")
                Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(beforeClose))
                scope.ObserveWorkbook("one-physical-book", Sheets("[First]PK", "first-tab"))
                Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(beforeClose))
                Dim afterReopen = NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS")
                Assert.AreNotEqual(beforeClose, afterReopen)
                scope.EndSession()
                Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(afterReopen))
                Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS"))
                AssertNumber(16, NcaWorksheetUdfs.PKCmax(t, c), "safe scalar without scope")
                scope.ObserveWorkbook("one-physical-book", Sheets("[First]PK", "first-tab"))
                Assert.IsInstanceOfType(NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS"), GetType(String))
            End Sub)
    End Sub

    <TestMethod>
    Public Sub WindowsBolusMeasuredZeroWithholdsOriginDependentPublicResults()
        Dim t = Column(0, 1, 2, 3, 4)
        Dim measured = Column(0, 8, 4, 2, 1)
        Dim restored = Column(16, 8, 4, 2, 1)
        Dim independent As New Dictionary(Of String, Double)(StringComparer.Ordinal) From {
            {"Cmax", 8.0R}, {"Tmax", 1.0R}, {"Clast", 1.0R}, {"Tlast", 4.0R},
            {"Lambdaz", Math.Log(2.0R)}, {"Thalf", 1.0R}, {"Clast_pre", 1.0R}
        }
        Dim scope = New WindowsNcaFormulaScope()
        scope.ObserveWorkbook("profile-workbook", Sheets("[Bolus]PK", "profile-tab"))
        Dim exportsByName = Exports()
        NcaWorksheetUdfs.WithTestHost(NewHost(scope, Caller(6, 0, 4, "[Bolus]PK")),
            Sub()
                Dim previous = NcaWorksheetUdfs.PKNCA(t, restored, 160.0R, "BOLUS")
                Assert.IsInstanceOfType(previous, GetType(String))
                Dim actual As New Dictionary(Of String, Object)(StringComparer.Ordinal)
                For Each suffix In ScalarSuffixes
                    Dim args = If(DoseScalars.Contains(suffix),
                        New Object() {t, measured, 160.0R, "BOLUS"},
                        New Object() {t, measured, "BOLUS"})
                    actual.Add(suffix, CallPublic(exportsByName, suffix, args))
                    Console.WriteLine(suffix & "=" & Convert.ToString(actual(suffix), CultureInfo.InvariantCulture))
                Next
                Dim rejected = NcaWorksheetUdfs.PKNCA(t, measured, 160.0R, "BOLUS")
                Dim stale = NcaWorksheetUdfs.PKPARAMS(previous)
                Console.WriteLine("NCA=" & ExcelResultKind(rejected) & "; previous=" & ExcelResultKind(stale))
                Assert.AreEqual(ExcelError.ExcelErrorNum, rejected)
                Assert.AreEqual(ExcelError.ExcelErrorNA, stale)
                Assert.AreEqual(ExcelError.ExcelErrorNum,
                    NcaWorksheetUdfs.PKNCA(t, measured, 160.0R, "BOLUS", ivOrigin:="SUPPLIED", suppliedC0:=16.0R))
                For Each result In independent
                    AssertNumber(result.Value, actual(result.Key), result.Key)
                Next
                AssertNumber(22.5R, NcaWorksheetUdfs.PKAUCt(t, restored, "BOLUS"), "restored default AUCt")
                AssertNumber(24.0R, NcaWorksheetUdfs.PKAUMCt(t, restored, "BOLUS"), "restored default AUMCt")
                AssertNumber(15.0R / Math.Log(2.0R), NcaWorksheetUdfs.PKAUCt(t, restored, "BOLUS", "LOG-LINEAR"), "restored log-linear AUCt")
                Dim fresh = NcaWorksheetUdfs.PKNCA(t, restored, 160.0R, "BOLUS", integration:="LOG-LINEAR")
                Assert.AreNotEqual(previous, fresh)
                Dim restoredSpill = DirectCast(NcaWorksheetUdfs.PKPARAMS(fresh), Object(,))
                AssertNumber(10.0R, SpillValue(restoredSpill, "Vd"), "restored Vz")
                AssertNumber(10.0R, SpillValue(restoredSpill, "vss-observed"), "restored Vss")
                Dim dependent = ScalarSuffixes.Where(Function(suffix) Not independent.ContainsKey(suffix)).ToArray()
                Assert.AreEqual(13, dependent.Length)
                Dim failed = dependent.Where(Function(suffix) Not Object.Equals(actual(suffix), ExcelError.ExcelErrorNum)).ToArray()
                Assert.AreEqual(0, failed.Length, "Origin must be usable for: " & String.Join(", ", failed))
            End Sub)
    End Sub

    <TestMethod>
    Public Sub WindowsRebindsCloseCancelledBeforeHandler()
        VerifyCancelledClose(initialCancel:=True)
    End Sub

    <TestMethod>
    Public Sub WindowsRebindsCloseCancelledAfterHandler()
        VerifyCancelledClose(initialCancel:=False)
    End Sub

    Private Shared Sub VerifyCancelledClose(initialCancel As Boolean)
        Dim excel = New FormulaExcelEvents()
        Dim first = New FormulaExcelBook("First")
        Dim second = New FormulaExcelBook("Second")
        excel.Books.AddRange({first, second})
        Dim scope = New WindowsNcaFormulaScope()
        Dim lifecycle = StartLifecycle(excel, scope)
        Dim active = Caller(11, 0, 4, "[First]PK")
        Dim t = Column(0, 1, 2, 3, 4)
        Dim c = Column(16, 8, 4, 2, 1)
        Try
            NcaWorksheetUdfs.WithTestHost(NewHost(scope, Function() active),
                Sub()
                    Dim old = NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS")
                    Assert.IsInstanceOfType(NcaWorksheetUdfs.PKPARAMS(old), GetType(Object(,)))
                    active = Caller(12, 0, 4, "[Second]PK")
                    Dim independent = NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS")
                    Assert.IsInstanceOfType(NcaWorksheetUdfs.PKPARAMS(independent), GetType(Object(,)))
                    Dim cancel = initialCancel
                    RaiseBeforeClose(lifecycle, first, cancel)
                    Assert.AreEqual(initialCancel, cancel, "the add-in leaves the close decision to Excel")
                    cancel = True ' A later handler or Excel's close decision may cancel after our handler.
                    active = Caller(11, 0, 4, "[First]PK")
                    Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(old))
                    Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS"))
                    first.Sheets.Add("[First]Current", "current-tab")
                    Dim ran = excel.RunNext()
                    Dim nextToken = NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS")
                    Dim linked = NcaWorksheetUdfs.PKPARAMS(nextToken)
                    active = Caller(12, 0, 4, "[Second]PK")
                    Dim otherSpill = NcaWorksheetUdfs.PKPARAMS(independent)
                    Console.WriteLine($"IncomingCancel={initialCancel}; FinalCancel={cancel}; Deferred={ran}; " &
                        $"Reentered={ExcelResultKind(nextToken)}; OtherBook={ExcelResultKind(otherSpill)}")
                    Assert.IsInstanceOfType(otherSpill, GetType(Object(,)))
                    Assert.IsInstanceOfType(nextToken, GetType(String),
                        "A producer must work after a cancelled close without activation, saving, or add-in restart.")
                    Assert.IsTrue(ran)
                    Assert.AreNotEqual(old, nextToken)
                    AssertNumber(22.5R, SpillValue(DirectCast(linked, Object(,)), "AUCt"), "recovered linked table")
                    active = Caller(11, 0, 4, "[First]PK")
                    Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(old))
                    active = Caller(13, 0, 4, "[First]Current")
                    Assert.IsInstanceOfType(NcaWorksheetUdfs.PKPARAMS(nextToken), GetType(Object(,)),
                        "The owner-thread recovery uses the surviving workbook's current sheets.")
                End Sub)
        Finally
            lifecycle.Close()
        End Try
    End Sub

    <TestMethod>
    Public Sub WindowsPendingCloseRechecksPhysicalBookAndSession()
        Dim excel = New FormulaExcelEvents()
        Dim first = New FormulaExcelBook("First")
        Dim second = New FormulaExcelBook("Second")
        Dim replacement = New FormulaExcelBook("First")
        excel.Books.AddRange({first, second})
        Dim scope = New WindowsNcaFormulaScope()
        Dim lifecycle = StartLifecycle(excel, scope)
        Dim active = Caller(11, 0, 4, "[First]PK")
        Dim t = Column(0, 1, 2, 3, 4)
        Dim c = Column(16, 8, 4, 2, 1)
        Try
            NcaWorksheetUdfs.WithTestHost(NewHost(scope, Function() active),
                Sub()
                    Dim old = NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS")
                    active = Caller(12, 0, 4, "[Second]PK")
                    Dim independent = NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS")
                    Dim canceled = False
                    RaiseBeforeClose(lifecycle, first, canceled)
                    RaiseBeforeClose(lifecycle, first, canceled)
                    Dim earlierRan = excel.RunNext()
                    active = Caller(11, 0, 4, "[First]PK")
                    Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS"))
                    excel.Books.Remove(first)
                    excel.Books.Add(replacement)
                    Dim laterRan = excel.RunNext()
                    active = Caller(21, 0, 4, "[First]PK")
                    Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(old))
                    Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS"),
                        "A delayed close callback cannot bind a replacement that only shares the original name.")
                    active = Caller(12, 0, 4, "[Second]PK")
                    Assert.IsInstanceOfType(NcaWorksheetUdfs.PKPARAMS(independent), GetType(Object(,)))
                    ObserveOpenedWorkbook(lifecycle, scope, replacement)
                    active = Caller(21, 0, 4, "[First]PK")
                    Dim reopen = NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS")
                    Assert.IsInstanceOfType(NcaWorksheetUdfs.PKPARAMS(reopen), GetType(Object(,)))
                    Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(old))
                    Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(independent))
                    RaiseBeforeClose(lifecycle, replacement, canceled)
                    Dim readCount = excel.RosterReads
                    lifecycle.Close()
                    Dim unloadedRan = excel.RunNext()
                    Assert.AreEqual(readCount, excel.RosterReads, "A delayed callback after unload must not consult Excel.")
                    Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(reopen))
                    Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKNCA(t, c, 160.0R, "BOLUS"))
                    Console.WriteLine($"DeferredRepeated={earlierRan}/{laterRan}; DeferredAfterUnload={unloadedRan}")
                    Assert.IsTrue(earlierRan AndAlso laterRan AndAlso unloadedRan)
                End Sub)
        Finally
            lifecycle.Close()
        End Try
    End Sub

    <TestMethod>
    Public Sub WindowsCloseRetriesFirstEnqueueFailure()
        CheckCloseRecovery(
            Sub(run)
                run.Excel.EnqueueFailures = 1
                run.BeginClose()
                run.Pending()
                Assert.AreEqual(0, run.Excel.RosterReads, "BeforeClose must leave the roster to a macro.")
                run.Excel.RunNext()
                run.Recovered()
                run.Counts(2, 1, 1, 1, 1, 1, 0)
            End Sub)
    End Sub

    <TestMethod>
    Public Sub WindowsCloseRetriesFirstRosterFailure()
        CheckCloseRecovery(
            Sub(run)
                run.Excel.RosterFailures = 1
                run.BeginClose()
                run.Pending()
                Assert.IsTrue(run.Excel.RunNext())
                run.Pending()
                run.Excel.RunNext()
                run.Recovered()
                run.Counts(2, 2, 2, 2, 1, 1, 0)
            End Sub)
    End Sub

    <TestMethod>
    Public Sub WindowsCloseRetriesFirstSheetFailureWithCurrentMap()
        CheckCloseRecovery(
            Sub(run)
                run.First.Sheets.Add("[First]Removed", "old-tab")
                run.Excel.SheetFailures = 1
                run.BeginClose()
                run.Pending()
                Assert.IsTrue(run.Excel.RunNext())
                run.Pending()
                run.UseCaller(13, "[First]Removed")
                Assert.AreEqual(ExcelError.ExcelErrorNA, run.Produce())
                run.First.Sheets.Remove("[First]Removed")
                run.First.Sheets.Add("[First]Current", "current-tab")
                run.Excel.RunNext()
                Dim fresh = run.Recovered()
                run.UseCaller(14, "[First]Current")
                AssertNumber(22.5R, SpillValue(DirectCast(NcaWorksheetUdfs.PKPARAMS(fresh), Object(,)), "AUCt"),
                    "the successful retry uses the current sheet roster")
                run.UseCaller(13, "[First]Removed")
                Assert.AreEqual(ExcelError.ExcelErrorNA, run.Produce())
                run.Counts(2, 2, 2, 2, 2, 1, 0)
            End Sub)
    End Sub

    <TestMethod>
    Public Sub WindowsCloseSharesBudgetAndRecoversOnActivation()
        CheckCloseRecovery(
            Sub(run)
                run.Excel.EnqueueFailures = 1
                run.Excel.IncompleteRoster = True
                run.Excel.SheetFailures = 1
                run.BeginClose()
                run.Pending()
                run.Counts(2, 1, 0, 0, 0, 0, 1)
                Assert.IsTrue(run.Excel.RunNext())
                run.Pending()
                run.Counts(3, 2, 1, 1, 0, 0, 1)
                run.Excel.IncompleteRoster = False
                Assert.IsTrue(run.Excel.RunNext())
                run.Pending()
                run.Counts(3, 2, 2, 2, 1, 0, 0)
                Assert.IsFalse(run.Excel.RunNext())

                run.RaiseBookEvent("AfterSave", run.First.Workbook, True)
                run.Excel.ReplayLast()
                run.Pending()
                run.Counts(3, 2, 2, 2, 1, 0, 0)

                run.RaiseBookEvent("WorkbookActivated", run.First.Workbook)
                run.RaiseBookEvent("WorkbookActivated", run.First.Workbook)
                run.Pending()
                run.Counts(4, 3, 2, 2, 1, 0, 1)
                Assert.IsTrue(run.Excel.RunNext())
                run.Recovered()
                run.Counts(4, 3, 3, 3, 2, 1, 0)
            End Sub)
    End Sub

    <TestMethod>
    Public Sub WindowsCloseRetryEndsForAbsentPhysicalBook()
        CheckCloseRecovery(
            Sub(run)
                run.Excel.RosterFailures = 1
                run.BeginClose()
                Assert.IsTrue(run.Excel.RunNext())
                run.Pending()
                run.Excel.Books.Remove(run.First)
                Dim replacement As New FormulaExcelBook("First")
                run.Excel.Books.Add(replacement)
                Assert.IsTrue(run.Excel.RunNext())
                run.Counts(2, 2, 2, 2, 0, 0, 0)
                run.Pending()
                run.UseCaller(21, "[First]PK")
                Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(run.Old))
                Assert.AreEqual(ExcelError.ExcelErrorNA, run.Produce())
                run.RaiseBookEvent("ObserveWorkbook", replacement.Workbook)
                Dim reopened = run.Produce()
                Assert.IsInstanceOfType(reopened, GetType(String))
                Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(run.Old))
                run.CheckOtherBook()
            End Sub)
    End Sub

    <TestMethod>
    Public Sub WindowsCloseRetryFencesReentryDuplicatesAndUnload()
        CheckCloseRecovery(
            Sub(run)
                run.Excel.ThrowAfterEnqueue = True
                run.Excel.RosterFailures = 1
                run.BeginClose()
                Assert.IsTrue(run.Excel.RunNext())
                run.Pending()
                run.Counts(2, 2, 1, 0, 0, 0, 1)
                Assert.IsTrue(run.Excel.RunNext())
                run.Pending()
                run.Counts(3, 3, 2, 1, 0, 0, 1)

                run.Excel.BeforeRosterReturn = AddressOf run.BeginClose
                Assert.IsTrue(run.Excel.RunNext())
                run.Excel.ReplayLast()
                run.Pending()
                run.Counts(4, 4, 3, 2, 0, 0, 1)
                Assert.IsTrue(run.Excel.RunNext())
                Dim fresh = run.Recovered()
                run.Excel.ReplayLast()
                run.Counts(4, 4, 4, 3, 1, 1, 0)

                run.Excel.RosterFailures = 1
                run.BeginClose()
                Assert.IsTrue(run.Excel.RunNext())
                run.Pending()
                Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKPARAMS(fresh))
                run.Lifecycle.Close()
                Assert.IsTrue(run.Excel.RunNext())
                run.Counts(6, 6, 6, 4, 1, 1, 0)
                Assert.AreEqual(ExcelError.ExcelErrorNA, run.Produce())
            End Sub)
    End Sub

    Private Shared Sub CheckCloseRecovery(check As Action(Of CloseRecoveryFixture))
        Dim run As New CloseRecoveryFixture()
        Try
            NcaWorksheetUdfs.WithTestHost(NewHost(run.Scope, Function() run.CallerCell),
                Sub()
                    run.InitializeTokens()
                    check(run)
                End Sub)
        Finally
            run.Lifecycle.Close()
        End Try
    End Sub

    Private NotInheritable Class CloseRecoveryFixture
        Friend ReadOnly Excel As New FormulaExcelEvents()
        Friend ReadOnly First As New FormulaExcelBook("First")
        Friend ReadOnly Second As New FormulaExcelBook("Second")
        Friend ReadOnly Scope As New WindowsNcaFormulaScope()
        Friend ReadOnly Lifecycle As WindowsNcaFormulaLifecycle
        Friend CallerCell As Tuple(Of ExcelReference, String)
        Friend Old As Object
        Private _independent As Object
        Private ReadOnly _time As Object(,) = Column(0, 1, 2, 3, 4)
        Private ReadOnly _concentration As Object(,) = Column(16, 8, 4, 2, 1)

        Friend Sub New()
            Excel.Books.AddRange({First, Second})
            Lifecycle = StartLifecycle(Excel, Scope)
        End Sub

        Friend Sub InitializeTokens()
            UseCaller(11, "[First]PK")
            Old = Produce()
            Assert.IsInstanceOfType(NcaWorksheetUdfs.PKPARAMS(Old), GetType(Object(,)))
            UseCaller(12, "[Second]PK")
            _independent = Produce()
            Assert.IsInstanceOfType(NcaWorksheetUdfs.PKPARAMS(_independent), GetType(Object(,)))
        End Sub

        Friend Sub BeginClose()
            Dim cancel = True
            RaiseBeforeClose(Lifecycle, First, cancel)
            Assert.IsTrue(cancel)
        End Sub

        Friend Sub RaiseBookEvent(name As String, ParamArray args As Object())
            GetType(WindowsNcaFormulaLifecycle).GetMethod(name, BindingFlags.Instance Or BindingFlags.NonPublic).
                Invoke(Lifecycle, args)
        End Sub

        Friend Sub UseCaller(sheet As Integer, name As String)
            CallerCell = Caller(sheet, 0, 4, name)
        End Sub

        Friend Function Produce() As Object
            Return NcaWorksheetUdfs.PKNCA(_time, _concentration, 160.0R, "BOLUS")
        End Function

        Friend Sub CheckOtherBook()
            Dim previous = CallerCell
            UseCaller(12, "[Second]PK")
            Dim spill = NcaWorksheetUdfs.PKPARAMS(_independent)
            Console.WriteLine($"Independent={ExcelResultKind(spill)}")
            Assert.IsInstanceOfType(spill, GetType(Object(,)))
            AssertNumber(22.5R, SpillValue(DirectCast(spill, Object(,)), "AUCt"), "independent table")
            CallerCell = previous
        End Sub

        Friend Sub Pending()
            UseCaller(11, "[First]PK")
            Dim producer = Produce()
            Dim stale = NcaWorksheetUdfs.PKPARAMS(Old)
            Console.WriteLine($"Pending producer={ExcelResultKind(producer)}; retired lookup={ExcelResultKind(stale)}; {Excel.Observation}")
            CheckOtherBook()
            Assert.AreEqual(ExcelError.ExcelErrorNA, stale)
            Assert.AreEqual(ExcelError.ExcelErrorNA, producer)
        End Sub

        Friend Function Recovered() As Object
            UseCaller(11, "[First]PK")
            Dim fresh = Produce()
            Dim stale = NcaWorksheetUdfs.PKPARAMS(Old)
            Console.WriteLine($"Recovery producer={ExcelResultKind(fresh)}; retired lookup={ExcelResultKind(stale)}; {Excel.Observation}")
            CheckOtherBook()
            Assert.AreEqual(ExcelError.ExcelErrorNA, stale)
            Assert.IsInstanceOfType(fresh, GetType(String), "The bounded deferred path must restore the surviving workbook.")
            Assert.IsFalse(Object.Equals(Old, fresh), "A fresh epoch must issue a different handle.")
            Dim spill = DirectCast(NcaWorksheetUdfs.PKPARAMS(fresh), Object(,))
            Dim auc = SpillValue(spill, "AUCt")
            AssertNumber(22.5R, auc, "recovered default-linear table")
            Console.WriteLine("Recovered PARAMS AUCt=22.5.")
            Return fresh
        End Function

        Friend Sub Counts(schedules As Integer, enqueues As Integer, callbacks As Integer, rosters As Integer, sheets As Integer,
                          successfulSheets As Integer, queued As Integer)
            Console.WriteLine(Excel.Observation)
            CollectionAssert.AreEqual({schedules, enqueues, callbacks, rosters, sheets, successfulSheets, queued},
                {Excel.ScheduleCalls, Excel.Enqueues, Excel.Callbacks, Excel.RosterReads, Excel.SheetReads,
                 Excel.SuccessfulSheetReads, Excel.QueueDepth})
        End Sub
    End Class

    Private Shared Function ExcelResultKind(result As Object) As String
        If TypeOf result Is ExcelError Then Return DirectCast(result, ExcelError).ToString()
        If TypeOf result Is String Then Return "handle"
        If TypeOf result Is Object(,) Then Return "spill"
        Return "unexpected"
    End Function

    Private Shared Function StartLifecycle(excel As FormulaExcelEvents, scope As WindowsNcaFormulaScope) As WindowsNcaFormulaLifecycle
        For Each book In excel.Books
            SeedWorkbook(scope, book)
        Next
        ' Both builds execute the private production BeforeClose handler. The sealed baseline needs
        ' only its existing scope and thread fields because it has no deferred workbook observation.
        Dim subject = GetType(WindowsNcaFormulaLifecycle)
        Dim flags = BindingFlags.Instance Or BindingFlags.NonPublic
        Dim overload = subject.GetConstructor(flags, Nothing, {GetType(WindowsNcaFormulaScope),
            GetType(Func(Of System.Collections.IEnumerable)),
            GetType(Func(Of InteropExcel.Workbook, IReadOnlyDictionary(Of String, String))),
            GetType(Action(Of Action))}, Nothing)
        If overload IsNot Nothing Then
            Return DirectCast(overload.Invoke({scope, New Func(Of System.Collections.IEnumerable)(AddressOf excel.ReadOpenBooks),
                New Func(Of InteropExcel.Workbook, IReadOnlyDictionary(Of String, String))(AddressOf excel.ReadCurrentSheets),
                New Action(Of Action)(AddressOf excel.Schedule)}), WindowsNcaFormulaLifecycle)
        End If
        Dim baseline = DirectCast(FormatterServices.GetUninitializedObject(subject), WindowsNcaFormulaLifecycle)
        subject.GetField("_scope", flags).SetValue(baseline, scope)
        subject.GetField("_thread", flags).SetValue(baseline, Environment.CurrentManagedThreadId)
        Return baseline
    End Function

    Private Shared Sub SeedWorkbook(scope As WindowsNcaFormulaScope, book As FormulaExcelBook)
        scope.ObserveWorkbook(ExcelDnaOutputTargetAdapter.TargetIdentity(book.Workbook), book.Sheets)
    End Sub

    Private Shared Sub ObserveOpenedWorkbook(lifecycle As WindowsNcaFormulaLifecycle, scope As WindowsNcaFormulaScope, book As FormulaExcelBook)
        Dim subject = GetType(WindowsNcaFormulaLifecycle)
        Dim flags = BindingFlags.Instance Or BindingFlags.NonPublic
        If subject.GetField("_currentSheets", flags) Is Nothing Then
            ' Baseline has no read seam. Model only a genuine open here, after the close-control assertions.
            SeedWorkbook(scope, book)
        Else
            subject.GetMethod("ObserveWorkbook", flags).Invoke(lifecycle, {book.Workbook})
        End If
    End Sub

    Private Shared Sub RaiseBeforeClose(lifecycle As WindowsNcaFormulaLifecycle, book As FormulaExcelBook, ByRef canceled As Boolean)
        Dim args As Object() = {book.Workbook, canceled}
        Dim handler = GetType(WindowsNcaFormulaLifecycle).GetMethod("BeforeClose", BindingFlags.Instance Or BindingFlags.NonPublic)
        handler.Invoke(lifecycle, args)
        canceled = CBool(args(1))
    End Sub

    Private NotInheritable Class FormulaExcelEvents
        Private ReadOnly _scheduled As New Queue(Of Action)
        Private _last As Action
        Friend ReadOnly Books As New List(Of FormulaExcelBook)
        Friend RosterReads As Integer
        Friend SheetReads As Integer
        Friend SuccessfulSheetReads As Integer
        Friend ScheduleCalls As Integer
        Friend Enqueues As Integer
        Friend Callbacks As Integer
        Friend EnqueueFailures As Integer
        Friend RosterFailures As Integer
        Friend SheetFailures As Integer
        Friend IncompleteRoster As Boolean
        Friend ThrowAfterEnqueue As Boolean
        Friend BeforeRosterReturn As Action

        Friend ReadOnly Property QueueDepth As Integer
            Get
                Return _scheduled.Count
            End Get
        End Property

        Friend ReadOnly Property Observation As String
            Get
                Return $"Schedule={ScheduleCalls}; enqueue={Enqueues}; callbacks={Callbacks}; roster={RosterReads}; " &
                    $"sheets={SheetReads}; successful-sheet-reads={SuccessfulSheetReads}; queued={QueueDepth}"
            End Get
        End Property

        Friend Function ReadOpenBooks() As System.Collections.IEnumerable
            RosterReads += 1
            If RosterFailures > 0 Then
                RosterFailures -= 1
                Throw New InvalidOperationException("Injected roster failure.")
            End If
            Dim roster = Books.Select(Function(book) book.Workbook).ToList()
            If IncompleteRoster Then roster.Add(Nothing)
            Dim reenter = BeforeRosterReturn
            BeforeRosterReturn = Nothing
            If reenter IsNot Nothing Then reenter()
            Return roster
        End Function

        Friend Function ReadCurrentSheets(workbook As InteropExcel.Workbook) As IReadOnlyDictionary(Of String, String)
            SheetReads += 1
            If SheetFailures > 0 Then
                SheetFailures -= 1
                Throw New InvalidOperationException("Injected sheet read failure.")
            End If
            Dim sheets = Books.Single(Function(book) Object.ReferenceEquals(book.Workbook, workbook)).Sheets
            SuccessfulSheetReads += 1
            Return sheets
        End Function

        Friend Sub Schedule(callback As Action)
            ScheduleCalls += 1
            If EnqueueFailures > 0 Then
                EnqueueFailures -= 1
                Throw New InvalidOperationException("Injected enqueue failure.")
            End If
            _scheduled.Enqueue(callback)
            Enqueues += 1
            If ThrowAfterEnqueue Then
                ThrowAfterEnqueue = False
                Throw New InvalidOperationException("Injected ambiguous enqueue failure.")
            End If
        End Sub

        Friend Function RunNext() As Boolean
            If _scheduled.Count = 0 Then Return False
            _last = _scheduled.Dequeue()
            Callbacks += 1
            _last.Invoke()
            Return True
        End Function

        Friend Sub ReplayLast()
            _last.Invoke()
        End Sub
    End Class

    Private NotInheritable Class FormulaExcelBook
        Friend ReadOnly Workbook As InteropExcel.Workbook
        Friend ReadOnly Sheets As Dictionary(Of String, String)

        Friend Sub New(name As String)
            Workbook = DirectCast(New FormulaExcelProxy().GetTransparentProxy(), InteropExcel.Workbook)
            Sheets = NcaFormulaWindowsTests.Sheets("[" & name & "]PK", "tab-" & name)
        End Sub
    End Class

    Private NotInheritable Class FormulaExcelProxy
        Inherits RealProxy
        Friend Sub New()
            MyBase.New(GetType(InteropExcel.Workbook))
        End Sub

        Public Overrides Function Invoke(message As IMessage) As IMessage
            Dim callInfo = DirectCast(message, IMethodCallMessage)
            Return New ReturnMessage(New InvalidOperationException(callInfo.MethodName), callInfo)
        End Function
    End Class

    <TestMethod>
    Public Sub WindowsUnqualifiedTerminalKeepsMixedSpill()
        Dim t = Column(0, 0.1, 0.2, 0.3, 0.4)
        Dim c = Column(0, 8, 1, 3, 1)
        Dim scope = New WindowsNcaFormulaScope()
        scope.ObserveWorkbook("book", Sheets("[Example]Data", "example-data"))
        Dim host = NewHost(scope, Caller(6, 0, 4, "[Example]Data"))
        NcaWorksheetUdfs.WithTestHost(host,
            Sub()
                AssertNumber(1.25, NcaWorksheetUdfs.PKAUCt(t, c), "observed AUCt")
                AssertNumber(0.21, NcaWorksheetUdfs.PKAUMCt(t, c), "observed AUMCt")
                Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKAUCi(t, c))
                Dim mask = Column(0, 0, 1, 1, 1)
                Assert.AreEqual(ExcelError.ExcelErrorNA, NcaWorksheetUdfs.PKAUCi(t, c, "EV", "LINEAR", mask))
                Dim token = NcaWorksheetUdfs.PKNCA(t, c, 40.0R, "EV", terminalMask:=mask)
                Dim spill = DirectCast(NcaWorksheetUdfs.PKPARAMS(token), Object(,))
                Assert.AreEqual(5, spill.GetLength(1))
                Dim tail = SpillRow(spill, "AUCi")
                Assert.AreEqual(String.Empty, spill(tail, 1))
                Assert.AreEqual("unresolved-terminal-decline", spill(tail, 3))
                Assert.AreEqual("observed", spill(tail, 4))
                AssertNumber(1.25, SpillValue(spill, "AUCt"), "spill observed AUCt")
                Assert.AreEqual(ExcelError.ExcelErrorValue, NcaWorksheetUdfs.PKPARAMS("LM:00000000000000000000000000000000"))
                Assert.AreEqual(ExcelError.ExcelErrorValue, NcaWorksheetUdfs.PKPARAMS("NCA:bad-token"))
            End Sub)
    End Sub

    <TestMethod>
    Public Sub Figure5PublicExportsMatchIndependentReference()
        Dim folder = Environment.GetEnvironmentVariable("BESH_NCA_PRIVATE_REFERENCE_DIR")
        Assert.IsFalse(String.IsNullOrWhiteSpace(folder), "The verified private fixture directory is required.")
        Dim observations = File.ReadAllLines(Path.Combine(folder, "figure5-profile.csv")).Select(Function(line) line.Split(","c)).ToArray()
        Assert.AreEqual(14, observations.Length)
        CollectionAssert.AreEqual(Enumerable.Range(2, 14).ToArray(),
            observations.Select(Function(row) Integer.Parse(row(0), CultureInfo.InvariantCulture)).ToArray())
        Dim t = Column(observations.Select(Function(row) CType(Double.Parse(row(1), CultureInfo.InvariantCulture), Object)).ToArray())
        Dim c = Column(observations.Select(Function(row) CType(Double.Parse(row(2), CultureInfo.InvariantCulture), Object)).ToArray())
        Dim mask = Column(observations.Select(Function(row) CType(Double.Parse(row(3), CultureInfo.InvariantCulture), Object)).ToArray())
        Dim expectations = File.ReadAllLines(Path.Combine(folder, "figure5-expected.csv")).Select(Function(line) line.Split(","c)).
            ToDictionary(Function(item) item(0), Function(item) Double.Parse(item(1), CultureInfo.InvariantCulture), StringComparer.Ordinal)
        Assert.AreEqual(20, expectations.Count)
        Dim exportsByName = Exports()
        Dim scope = New WindowsNcaFormulaScope()
        scope.ObserveWorkbook("book", Sheets("[Private]Figure5", "reference"))
        NcaWorksheetUdfs.WithTestHost(NewHost(scope, Caller(6, 0, 4, "[Private]Figure5")),
            Sub()
                Dim token = NcaWorksheetUdfs.PKNCA(t, c, 825.0R, "EV", "h", "mg/L", "mg", "LINEAR", mask)
                Dim spill = DirectCast(NcaWorksheetUdfs.PKPARAMS(token), Object(,))
                For Each suffix In ScalarSuffixes
                    Dim arguments As Object() = If(DoseScalars.Contains(suffix),
                        New Object() {t, c, 825.0R, "EV", "LINEAR", mask}, New Object() {t, c, "EV", "LINEAR", mask})
                    Dim expected = expectations("PK" & suffix.ToUpperInvariant())
                    Dim actual = CallPublic(exportsByName, suffix, arguments)
                    AssertNumber(expected, actual, suffix)
                    Dim label = If(suffix.StartsWith("CL", StringComparison.Ordinal), suffix.Insert(2, "/F"),
                        If(suffix.StartsWith("Vd", StringComparison.Ordinal), "Vz/F" & suffix.Substring(2), suffix))
                    Assert.AreEqual(CDbl(actual), CDbl(SpillValue(spill, label)), label)
                    Console.WriteLine(String.Format(CultureInfo.InvariantCulture, "Excel-DNA,{0},{1:R},{2:R},{3:R}",
                        suffix, expected, actual, Math.Abs(expected - CDbl(actual))))
                Next
                AssertNumber(expectations("PKAUCT"), NcaWorksheetUdfs.PKAUCt(t, c), "Figure 5 default AUCt")
                Assert.AreEqual(String.Empty, SpillValue(spill, "vss-observed"))
            End Sub)
    End Sub

    Private Shared Function CallPublic(exportsByName As Dictionary(Of String, MethodInfo), suffix As String, ParamArray supplied As Object()) As Object
        Dim method = exportsByName("BESH.PK." & suffix)
        Dim args = Enumerable.Range(0, method.GetParameters().Length).
            Select(Function(index) If(index < supplied.Length, supplied(index), ExcelMissing.Value)).ToArray()
        Return method.Invoke(Nothing, args)
    End Function

    Private Shared Function Column(ParamArray values As Object()) As Object(,)
        Dim result(values.Length - 1, 0) As Object
        For index = 0 To values.Length - 1
            result(index, 0) = values(index)
        Next
        Return result
    End Function

    Private Shared Function Sheets(name As String, tab As String) As Dictionary(Of String, String)
        Return New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase) From {{name, tab}}
    End Function

    Private Shared Function Caller(sheet As Integer, row As Integer, column As Integer, label As String) As Tuple(Of ExcelReference, String)
        Return Tuple.Create(New ExcelReference(row, row, column, column, New IntPtr(sheet)), label)
    End Function

    Private Shared Function NewHost(scope As WindowsNcaFormulaScope, caller As Tuple(Of ExcelReference, String)) As WindowsNcaFormulaHost
        Return NewHost(scope, Function() caller)
    End Function

    Private Shared Function NewHost(scope As WindowsNcaFormulaScope, caller As Func(Of Tuple(Of ExcelReference, String))) As WindowsNcaFormulaHost
        Return New WindowsNcaFormulaHost(scope, caller,
            Function(reference) As Object
                Assert.Fail("Unexpected native acquisition.")
                Return Nothing
            End Function,
            Function() Tuple.Create(Long.MaxValue, Long.MaxValue))
    End Function

    Private Shared Sub AssertNumber(expected As Double, actual As Object, context As String)
        Assert.IsInstanceOfType(actual, GetType(Double), context & " returned " & Convert.ToString(actual, CultureInfo.InvariantCulture))
        Assert.AreEqual(expected, CDbl(actual), 1.0E-12 + 1.0E-11 * Math.Abs(expected), context)
    End Sub

    Private Shared Function SpillRow(spill As Object(,), label As String) As Integer
        Dim matching = Enumerable.Range(1, spill.GetLength(0) - 1).Where(Function(row) CStr(spill(row, 0)) = label).ToArray()
        Assert.AreEqual(1, matching.Length, label)
        Return matching(0)
    End Function

    Private Shared Function SpillValue(spill As Object(,), label As String) As Object
        Return spill(SpillRow(spill, label), 1)
    End Function
End Class
