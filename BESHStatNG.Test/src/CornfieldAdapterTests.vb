Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.contingencytable
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports Udfs = BESHStatNG.WorksheetFunctions

<TestClass>
Public Class CornfieldAdapterTests
    <DataTestMethod><DataRow(0.05R)><DataRow(0.999999999999R)>
    Public Sub DialogWorksheetExportAndForestUseOneCorrectedInterval(alpha As Double)
        Dim options As New TwoByTwoReportOptions With {.Alpha = alpha, .OddsRatio = True}
        Dim imported As New DataObj
        imported.DataImportRawMatrix(New Object(,) {{12, 5}, {7, 16}}, {"first", "second"}, firstSourceRow:=20)
        Dim sheet = Ui82x2.PrepareRatioReport(imported, 0, 0, 0, 0, options, True)
        Dim dialog = Ui82x2.PrepareRatioReport(Nothing, 12, 5, 7, 16, options, False)
        Dim ci = sheet.Intervals.Single(Function(i) i.Id = "or.cornfield")
        Dim other = dialog.Intervals.Single(Function(i) i.Id = "or.cornfield")
        Assert.IsTrue(ci.LowerLimit < ci.UpperLimit)
        Assert.AreEqual(ci.LowerLimit, other.LowerLimit) : Assert.AreEqual(ci.UpperLimit, other.UpperLimit)
        Dim plot = Ui82x2.PrepareRatioPlots(sheet, options).Single()
        Dim line = plot.Series.Single(Function(s) s.Name = "Conditional mid-p (Cornfield) interval")
        Assert.AreEqual(ci.LowerLimit, line.XValues(0)) : Assert.AreEqual(ci.UpperLimit, line.XValues(3))
        Dim spill = DirectCast(Udfs.ContingencyTableUDFs.CT_ODDS_RATIO(New Object(,) {{12, 5}, {7, 16}}, alpha), Object(,))
        Dim core = ContingencyTable.OddsRatio(New Integer(,) {{12, 5}, {7, 16}}, alpha)
        Assert.AreEqual(core.Item2.strConfidenceInterval(CIformat.LL_to_UL), CStr(spill(3, 1)))
    End Sub
End Class
