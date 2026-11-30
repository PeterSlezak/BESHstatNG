Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.assumptions
Imports System
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.WorksheetFunctions
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class GrubbsConsumerTests
    <TestMethod>
    Public Sub CoreConsumerIncludesFirstObservation()
        Assert.AreEqual(1.785094858736063,Global.BESHStatNG.Core.assumptions.Grubbs({50.0,10,12,11,13}).TestStatistics2,2E-12)
    End Sub
    <TestMethod>
    Public Sub CommonReportIncludesFirstObservation()
        Dim result=AssumptionReportPolicy.Build(New AssumptionReportInput({New Double(){50,10,12,11,13}},{"synthetic"}),New AssumptionReportOptions(AssumptionReportKind.Outliers,outlierMethod:=AssumptionOutlierMethod.Grubbs))
        Assert.IsTrue(result.Success)
        Assert.AreEqual(1.785094858736063,CDbl(result.Tables(0).ToLegacyTable().returnSelf()(3,1)),2E-12)
    End Sub
    <TestMethod>
    Public Sub ExistingWorksheetFunctionIncludesFirstObservation()
        Dim table=DirectCast(AssumptionsUDFs.GRUBBS(New Object(,){{50.0},{10.0},{12.0},{11.0},{13.0}},0.05),Object(,))
        Assert.AreEqual(1.785094858736063,CDbl(table(3,1)),2E-12)
    End Sub
End Class
