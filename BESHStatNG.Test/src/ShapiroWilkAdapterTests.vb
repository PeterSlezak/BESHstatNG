Option Explicit On
Option Strict On
Imports System
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports Udfs = BESHStatNG.WorksheetFunctions

<TestClass><DoNotParallelize>
Public Class ShapiroWilkAdapterTests
    <TestMethod>
    Public Sub WindowsReportStoresNumericTailAndExportKeepsPresentationContract()
        Dim values = ShapiroWilkReportTests.RetainedSample()
        Dim data As New MultiGroupsUnpairedData With {.X = {values}, .varNames = {"retained"}}
        Dim prepared = WindowsAssumptionReportAdapter.Prepare(data, New AssumptionReportOptions(AssumptionReportKind.Normality, descriptive:=True))
        Dim model = prepared.Tables(0).ToOutputModel()
        ShapiroWilkReportTests.PositiveReference(CDbl(model.Values(3, 1)))
        ShapiroWilkReportTests.AssertDescriptiveTail(prepared.Tables.Last().ToOutputModel())
        Dim input(values.Length, 0) As Object
        input(0, 0) = "retained"
        For i = 0 To values.Length - 1 : input(i + 1, 0) = values(i) : Next
        Dim spill = DirectCast(Udfs.AssumptionsUDFs.SHAPIRO_WILK(input), Object(,))
        Dim expected = Global.BESHStatNG.Core.PValuePresentation.FormatForDisplay(CDbl(model.Values(3, 1)),
            Global.BESHStatNG.AppInfrastructure.AppGlobals.PValuePresentation)
        Assert.AreEqual(expected, Convert.ToString(spill(2, 1), CultureInfo.CurrentCulture))
        'Formatting is a display projection; the report's numeric value remains positive.
        ShapiroWilkReportTests.PositiveReference(CDbl(model.Values(3, 1)))
    End Sub
End Class
