Option Strict On

Imports System
Imports System.Globalization
Imports System.Linq
Imports System.Threading.Tasks
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Excel.Common.Nca
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class NcaFormulaTests
    Public Property TestContext As TestContext
    Private Const Book As String = "test-workbook-epoch-1"
    Private Shared ReadOnly BolusTimes As Object(,) = Column(0.0, 1.0, 2.0, 3.0, 4.0)
    Private Shared ReadOnly BolusValues As Object(,) = Column(16.0, 8.0, 4.0, 2.0, 1.0)

    <TestMethod>
    Public Sub BolusUsesLinearDefaultsAndDoseFreeLogMoments()
        Dim store As New NcaFormulaStore()
        Dim linear = New Object() {BolusTimes, BolusValues, "BOLUS"}
        Near(22.5, store.Invoke("PKAUCT", linear))
        Near(24, store.Invoke("PKAUMCT", linear))
        Near(0, store.Invoke("PKTMAX", linear))
        ErrorIs("#VALUE!", store.Invoke("PKCL", linear))
        ErrorIs("#VALUE!", store.Invoke("PKCL", {BolusTimes, BolusValues}))

        Dim log = New Object() {BolusTimes, BolusValues, "BOLUS", "LOG-LINEAR"}
        Dim k = Math.Log(2)
        Near(15 / k, store.Invoke("PKAUCT", log))
        Near(15 / k ^ 2 - 4 / k, store.Invoke("PKAUMCT", log))
        Near(16 / k, store.Invoke("PKAUCI", log))
        Near(1 / k, store.Invoke("PKMRTI", log))
        Near(10, store.Invoke("PKVD", {BolusTimes, BolusValues, 160.0, "BOLUS", "LOG-LINEAR"}))

        Dim token = store.Invoke("PKNCA", {Column(0.0, 60.0, 120.0, 180.0, 240.0), Column(16000.0, 8000.0, 4000.0, 2000.0, 1000.0),
                                          0.16, "BOLUS", "min", "ng/mL", "g", "LOG-LINEAR"}, Book, "E2")
        Dim spill = Grid(store, token)
        Near(10, Value(spill, "vss-observed"))
        Near(0, Value(spill, "Tmax"))
        Near(16 / k, Value(spill, "AUCi"))
        Assert.AreEqual("mg*h/L", Cell(spill, "AUCi", 2))
        Assert.AreEqual("h", Cell(spill, "Tmax", 2))
    End Sub

    <TestMethod>
    Public Sub BolusZeroAtDoseTimeRejectsDependentScalarsAndRevokesHandle()
        Dim store As New NcaFormulaStore()
        Dim zeroOrigin = Column(0.0, 8.0, 4.0, 2.0, 1.0)
        Dim original = store.Invoke("PKNCA", {BolusTimes, BolusValues, 160.0, "BOLUS"}, Book, "E2")
        Near(22.5, Value(Grid(store, original), "AUCt"))
        Dim rejected = store.Invoke("PKNCA", {BolusTimes, zeroOrigin, 160.0, "BOLUS"}, Book, "E2")
        TestContext.WriteLine("NCA: " & TryCast(rejected, SpreadsheetExcelErrorValue)?.Code)
        ErrorIs("#NUM!", rejected)
        ErrorIs("#N/A", store.Invoke("PKPARAMS", {original}, Book))

        Dim independentIds = {"PKCMAX", "PKTMAX", "PKCLAST", "PKTLAST", "PKLAMBDAZ", "PKTHALF", "PKCLAST_PRE"}
        Dim independentValues = {8.0, 1.0, 1.0, 4.0, Math.Log(2), 1.0, 1.0}
        For index = 0 To independentIds.Length - 1
            Near(independentValues(index), store.Invoke(independentIds(index), {BolusTimes, zeroOrigin, "BOLUS"}))
        Next
        Dim dependentIds = {"PKAUCT", "PKAUMCT", "PKMRTT", "PKAUCI", "PKAUMCI", "PKMRTI", "PKCL", "PKVD",
                            "PKAUCI_PRE", "PKAUMCI_PRE", "PKMRTI_PRE", "PKCL_PRE", "PKVD_PRE"}
        Dim dependentResults = dependentIds.Select(
            Function(id)
                Dim descriptor = NcaFormulaCatalog.Scalars.Single(Function(item) item.Id = id)
                Dim result = If(descriptor.RequiresDose,
                                store.Invoke(id, {BolusTimes, zeroOrigin, 160.0, "BOLUS"}),
                                store.Invoke(id, {BolusTimes, zeroOrigin, "BOLUS"}))
                Dim fault = TryCast(result, SpreadsheetExcelErrorValue)
                TestContext.WriteLine(id & ": " & If(fault?.Code, Convert.ToString(result, CultureInfo.InvariantCulture)))
                Return result
            End Function).ToArray()
        For Each result In dependentResults
            ErrorIs("#NUM!", result)
        Next

        Dim blankOrigin = Column(Nothing, 8.0, 4.0, 2.0, 1.0)
        ErrorIs("#N/A", store.Invoke("PKAUCT", {BolusTimes, blankOrigin, "BOLUS"}))
        ErrorIs("#VALUE!", store.Invoke("PKNCA", {BolusTimes, blankOrigin, 160.0, "BOLUS"}, Book, "E2"))
        For Each origin In {"SUPPLIED", "FIRST-SAMPLE", "BACK-EXTRAPOLATE"}
            Dim supplied As Object = If(origin = "SUPPLIED", CType(16.0, Object), Nothing)
            ErrorIs("#NUM!", store.Invoke("PKNCA", {BolusTimes, zeroOrigin, 160.0, "BOLUS",
                                                   Nothing, Nothing, Nothing, Nothing, Nothing, Nothing, origin, supplied}, Book, "E2"))
        Next
        Dim restored = store.Invoke("PKNCA", {BolusTimes, BolusValues, 160.0, "BOLUS",
                                             Nothing, Nothing, Nothing, "LOG-LINEAR"}, Book, "E2")
        Assert.AreNotEqual(original, restored)
        Near(10, Value(Grid(store, restored), "vss-observed"))
        ErrorIs("#N/A", store.Invoke("PKPARAMS", {original}, Book))
        Near(14.5, store.Invoke("PKAUCT", {BolusTimes, zeroOrigin, "EV"}))
        Near(14.5, store.Invoke("PKAUCT", {BolusTimes, zeroOrigin, "INFUSION", "LINEAR", Nothing, 0.5}))
    End Sub

    <TestMethod>
    Public Sub MaskFollowsOriginalRowsAndTiedPeakIsEarliest()
        Dim store As New NcaFormulaStore()
        Dim time = Column(3.0, 1.0, 5.0, 0.0, 4.0, 2.0)
        Dim concentration = Column(4.0, 8.0, 1.0, 0.0, 2.0, 8.0)
        Dim mask = Column(True, 0.0, True, 0.0, 1.0, False)
        Near(1, store.Invoke("PKTMAX", {time, concentration}))
        Near(Math.Log(2), store.Invoke("PKLAMBDAZ", {time, concentration, Nothing, Nothing, mask}))
        Dim wrongOrder = Column(False, False, False, True, True, True)
        ErrorIs("#N/A", store.Invoke("PKLAMBDAZ", {time, concentration, Nothing, Nothing, wrongOrder}))
    End Sub

    <TestMethod>
    Public Sub InfusionSpillUsesAdjustedResidenceAndBoundaryMetrics()
        Dim store As New NcaFormulaStore()
        Dim time = Column(0.0, 1.0, 2.0, 3.0, 4.0, 5.0)
        Dim conc = Column(0.0, 8.0, 4.0, 2.0, 1.0, 0.5)
        Dim mask = Column(0.0, 0.0, True, True, True, True)
        Dim duration = 1.0
        Dim dose = 80.0
        Dim k = Math.Log(2)
        Dim expectedAuc = 4 + 8 / k
        Dim expectedAumc = 4 + 8 / k + 8 / k ^ 2
        Dim mrt = expectedAumc / expectedAuc - duration / 2
        Dim token = store.Invoke("PKNCA", {time, conc, dose, "INFUSION", Nothing, Nothing, Nothing,
                                          "LINEAR-UP/LOG-DOWN", mask, duration, Nothing, Nothing, Nothing, 5.0, 1.0, 3.0}, Book, "E2")
        Dim spill = Grid(store, token)
        Near(4 + 7.5 / k, Value(spill, "cutoff-auc"))
        Near(6 / k, Value(spill, "partial-auc"))
        Near(0.5 / k / expectedAuc, Value(spill, "auc-extrap-fraction-observed"))
        Near(expectedAuc, Value(spill, "AUCi"))
        Near(expectedAumc, Value(spill, "AUMCi"))
        Near(mrt, Value(spill, "MRTi"))
        Near(mrt, store.Invoke("PKMRTI", {time, conc, "INFUSION", "LINEAR-UP/LOG-DOWN", mask, duration}))
        Near(dose / expectedAuc * mrt, Value(spill, "vss-observed"))
        Near(dose / expectedAuc * mrt, Value(spill, "vss-fitted"))
        Assert.AreEqual("observed", Cell(spill, "AUCi", 4))
        Assert.AreEqual("fitted", Cell(spill, "AUCi_pre", 4))
    End Sub

    <TestMethod>
    Public Sub UnresolvedNca7FitKeepsObservedEndpointsAndEmptyTails()
        Dim store As New NcaFormulaStore()
        Dim times = Column(0.0, 0.1, 0.2, 0.3, 0.4)
        Dim concentrations = Column(0.0, 8.0, 1.0, 3.0, 1.0)
        For Each mask As Object In {Column("AUTO"), Column(False, False, True, True, True)}
            Near(1.25, store.Invoke("PKAUCT", {times, concentrations, Nothing, Nothing, mask}))
            Near(0.21, store.Invoke("PKAUMCT", {times, concentrations, Nothing, Nothing, mask}))
            ErrorIs("#N/A", store.Invoke("PKAUCI", {times, concentrations, Nothing, Nothing, mask}))
            Dim token = store.Invoke("PKNCA", {times, concentrations, 40.0, "EV", Nothing, Nothing, Nothing, Nothing, mask}, Book, "E2")
            Dim spill = Grid(store, token)
            Assert.AreEqual("unresolved-terminal-decline", Cell(spill, "Lambdaz", 3))
            Assert.AreEqual("route-not-applicable", Cell(spill, "vss-observed", 3))
            Assert.IsNull(Value(spill, "AUCi"))
            Assert.IsNull(Value(spill, "AUCi_pre"))
        Next
    End Sub

    <TestMethod>
    Public Sub WorksheetValuesPreserveGapsErrorsAndNumericalDomains()
        Dim store As New NcaFormulaStore()
        Dim empty = SpreadsheetCellValue.BlankCell()
        Dim time = Column(0.0, 1.0, 2.0)
        Near(2, store.Invoke("PKCMAX", {time, Column(2.0, empty, 1.0)}))
        ErrorIs("#N/A", store.Invoke("PKAUCT", {time, Column(2.0, empty, 1.0)}))
        Near(1.5, store.Invoke("PKAUCT", {time, Column(2.0, 0.0, 1.0)}))
        ErrorIs("#VALUE!", store.Invoke("PKAUCT", {time, Column(2.0, "", 1.0)}))
        ErrorIs("#VALUE!", store.Invoke("PKAUCT", {time, Column(2.0, "0", 1.0)}))
        ErrorIs("#VALUE!", store.Invoke("PKAUCT", {Column(0.0, empty, 2.0), Column(2.0, 0.0, 1.0)}))
        ErrorIs("#VALUE!", store.Invoke("PKAUCT", {time, Column(2.0, 1.0)}))
        ErrorIs("#VALUE!", store.Invoke("PKAUCT", {time, Column(2.0, 1.0, 1.0), Nothing, Nothing, 3.0}))
        ErrorIs("#VALUE!", store.Invoke("PKAUCT", {time, Column(2.0, 1.0, 1.0), Nothing, Nothing, Column(False, empty, True)}))

        Dim native As New SpreadsheetExcelErrorValue("#DIV/0!", "native-code")
        Assert.AreSame(native, store.Invoke("PKAUCT", {Column(0.0, native, 2.0), Column(New SpreadsheetExcelErrorValue("#REF!"), 1.0, 1.0)}))
        ErrorIs("#NUM!", store.Invoke("PKAUCT", {Column(0.0, 0.0, 2.0), Column(2.0, 1.0, 1.0)}))
        ErrorIs("#NUM!", store.Invoke("PKAUCT", {time, Column(2.0, Double.PositiveInfinity, 1.0)}))
        ErrorIs("#NUM!", store.Invoke("PKAUCT", {Column(0.0, 1.0E+200), Column(1.0E+200, 1.0E+200)}))
        ErrorIs("#NUM!", store.Invoke("PKAUCT", {time, Column(2.0, 1.0, 1.0)}, maxInputCells:=5))
        ErrorIs("#NUM!", store.Invoke("PKCL", {BolusTimes, BolusValues, 0.0, "BOLUS"}))
        ErrorIs("#VALUE!", store.Invoke("PKCL", {BolusTimes, BolusValues, 160.0, "IV"}))
        ErrorIs("#NUM!", store.Invoke("PKMRTI", {BolusTimes, BolusValues, "INFUSION"}))
        ErrorIs("#NUM!", store.Invoke("PKMRTI", {BolusTimes, BolusValues, "INFUSION", Nothing, Nothing, 0.0}))
        ErrorIs("#VALUE!", store.Invoke("PKNCA", {BolusTimes, BolusValues, 160.0, "BOLUS", "week"}, Book, "E2"))
        ErrorIs("#VALUE!", store.Invoke("PKNCA", {BolusTimes, BolusValues, 160.0, "BOLUS", Nothing, Nothing, Nothing, Nothing,
                                                Nothing, Nothing, "GUESS"}, Book, "E2"))
        ErrorIs("#NUM!", store.Invoke("PKNCA", {BolusTimes, BolusValues, 160.0, "BOLUS", Nothing, Nothing, Nothing, Nothing,
                                              Nothing, Nothing, Nothing, Nothing, Nothing, Nothing, 2.0, 1.0}, Book, "E2"))
        Dim lateTimes = Column(1.0, 2.0, 3.0, 4.0, 5.0)
        ErrorIs("#VALUE!", store.Invoke("PKNCA", {lateTimes, BolusValues, 160.0, "BOLUS"}, Book, "E2"))
        Dim explicitOrigin = Grid(store, store.Invoke("PKNCA", {lateTimes, BolusValues, 160.0, "BOLUS", Nothing, Nothing, Nothing,
                                                              "LINEAR", Nothing, Nothing, "SUPPLIED", 32.0}, Book, "E2"))
        Near(46.5, Value(explicitOrigin, "AUCt"))
    End Sub

    <TestMethod>
    Public Sub ProducerBindingsTrackEditsReuseLimitsAndWorkbookEpochs()
        Dim store As New NcaFormulaStore(3)
        Dim args = New Object() {BolusTimes, BolusValues, 160.0, "BOLUS"}
        Dim otherBook = "test-workbook-epoch-2"
        Dim tasks = {Task.Run(Function() store.Invoke("PKNCA", args, Book, "E2")),
                     Task.Run(Function() store.Invoke("PKNCA", args, otherBook, "E2"))}
        Task.WaitAll(tasks)
        Dim first = tasks(0).Result
        Dim foreign = tasks(1).Result
        Assert.AreNotEqual(first, foreign)
        Assert.AreEqual(first, store.Invoke("PKNCA", args, Book, "E2"))
        ErrorIs("#N/A", store.Invoke("PKPARAMS", {foreign}, Book))
        ErrorIs("#N/A", store.Invoke("PKPARAMS", {first}))
        ErrorIs("#VALUE!", store.Invoke("PKPARAMS", {"LM:" & Guid.NewGuid().ToString("N")}, Book))
        ErrorIs("#NUM!", store.Invoke("PKPARAMS", {first}, Book, maxOutputCells:=10))
        Dim spill = Grid(store, first)
        spill(1, 1) = 9000.0
        Near(16, Value(Grid(store, first), "Cmax"))

        Dim second = store.Invoke("PKNCA", args, Book, "E3")
        Assert.AreNotEqual(first, second)
        Dim edited As Object() = {BolusTimes, Column(18.0, 8.0, 4.0, 2.0, 1.0), 160.0, "BOLUS"}
        Dim changed = store.Invoke("PKNCA", edited, Book, "E2")
        Assert.AreNotEqual(first, changed)
        ErrorIs("#N/A", store.Invoke("PKPARAMS", {first}, Book))
        Near(16, Value(Grid(store, second), "Cmax"))
        Near(18, Value(Grid(store, changed), "Cmax"))
        Dim shiftedSource = store.Invoke("PKNCA", edited, Book, "E2", sourceIdentity:="new source coordinates")
        ErrorIs("#N/A", store.Invoke("PKPARAMS", {changed}, Book))
        Near(18, Value(Grid(store, shiftedSource), "Cmax"))
        edited(2) = 320.0
        Dim doubled = store.Invoke("PKNCA", edited, Book, "E2", sourceIdentity:="new source coordinates")
        ErrorIs("#N/A", store.Invoke("PKPARAMS", {shiftedSource}, Book))
        Near(320 / (23.5 + 1 / Math.Log(2)), Value(Grid(store, doubled), "CL"))
        edited(2) = -1.0
        ErrorIs("#NUM!", store.Invoke("PKNCA", edited, Book, "E2"))
        ErrorIs("#N/A", store.Invoke("PKPARAMS", {doubled}, Book))
        Dim recovered = store.Invoke("PKNCA", args, Book, "E2")
        Near(16, Value(Grid(store, recovered), "Cmax"))
        store.InvalidateProducer(Book, "E2")
        ErrorIs("#N/A", store.Invoke("PKPARAMS", {recovered}, Book))

        Dim newSingle = store.Invoke("PKNCA", args, Book, "E4")
        Dim newOther = store.Invoke("PKNCA", args, Book, "E5")
        Assert.IsInstanceOfType(newOther, GetType(String))
        ErrorIs("#N/A", store.Invoke("PKPARAMS", {foreign}, otherBook))
        store.InvalidateWorkbook(Book)
        ErrorIs("#N/A", store.Invoke("PKPARAMS", {newSingle}, Book))
        ErrorIs("#N/A", store.Invoke("PKPARAMS", {newOther}, "reopened-epoch"))
        Dim reopened = store.Invoke("PKNCA", args, "reopened-epoch", "E2")
        Assert.IsInstanceOfType(store.Invoke("PKPARAMS", {reopened}, "reopened-epoch"), GetType(Object(,)))
        store.Clear()
        ErrorIs("#N/A", store.Invoke("PKPARAMS", {reopened}, "reopened-epoch"))
        ErrorIs("#N/A", store.Invoke("PKNCA", args, producer:="E2"))
        Near(16, store.Invoke("PKCMAX", {BolusTimes, BolusValues}))
    End Sub

    Private Shared Function Column(ParamArray values As Object()) As Object(,)
        Dim result(values.Length - 1, 0) As Object
        For i = 0 To values.Length - 1
            result(i, 0) = values(i)
        Next
        Return result
    End Function

    Private Shared Function Grid(store As NcaFormulaStore, token As Object) As Object(,)
        Assert.IsInstanceOfType(token, GetType(String), TryCast(token, SpreadsheetExcelErrorValue)?.Code)
        Dim result = DirectCast(store.Invoke("PKPARAMS", {token}, Book), Object(,))
        Assert.AreEqual(5, result.GetLength(1))
        CollectionAssert.AreEqual({"Endpoint", "Value", "Unit", "Status", "Tail"},
                                 Enumerable.Range(0, 5).Select(Function(i) result(0, i)).ToArray())
        Return result
    End Function

    Private Shared Function Value(grid As Object(,), label As String) As Object
        Return Cell(grid, label, 1)
    End Function

    Private Shared Function Cell(grid As Object(,), label As String, column As Integer) As Object
        Dim row = Enumerable.Range(1, grid.GetLength(0) - 1).Single(Function(i) Object.Equals(grid(i, 0), label))
        Return grid(row, column)
    End Function

    Private Shared Sub Near(expected As Double, actual As Object)
        Assert.IsInstanceOfType(actual, GetType(Double), TryCast(actual, SpreadsheetExcelErrorValue)?.Code)
        Assert.AreEqual(expected, DirectCast(actual, Double), 1.0E-12 + 1.0E-11 * Math.Abs(expected))
    End Sub

    Private Shared Sub ErrorIs(expected As String, actual As Object)
        Assert.IsInstanceOfType(actual, GetType(SpreadsheetExcelErrorValue))
        Assert.AreEqual(expected, DirectCast(actual, SpreadsheetExcelErrorValue).Code)
    End Sub
End Class
