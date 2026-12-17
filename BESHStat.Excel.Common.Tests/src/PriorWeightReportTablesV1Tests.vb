Option Explicit On
Option Strict On
Imports System
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Core.Reporting
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PriorWeightReportTablesV1Tests
    <TestMethod>
    Public Sub ReportIsAdditiveFixedSchemaAndUsesExplicitUnavailableStatus()
        Dim model As New GLM(New Poisson(), New Log()) With {.bHosmerLemeshow = False}
        model.data(New Double(,) {{1}, {2}, {3}, {4}}, Weights:=New Double() {0.5, 1, 1.5, 0})
        model.Fit(1)
        Dim legacyLabels = CType(model.results.ModelTableLabels.Clone(), String())
        Dim r = PriorWeightReportTablesV1.Build(model, WeightMeaningV1.PriorPower)
        Assert.AreEqual(23, r.GetLength(0))
        Assert.AreEqual(2, r.GetLength(1))
        Assert.AreEqual("BESH.PRIOR_WEIGHT_REPORT/1", CStr(r(1, 1)))
        Assert.AreEqual("UNAVAILABLE_SEE_STATUS", CStr(r(20, 1)))
        Assert.AreEqual("UNSUPPORTED_NONUNIT_PRIOR_WEIGHTS", CStr(r(21, 1)))
        Assert.AreEqual("UNAVAILABLE_SEE_STATUS", CStr(r(15, 1)))
        CollectionAssert.AreEqual(legacyLabels, model.results.ModelTableLabels)
    End Sub

    <TestMethod>
    Public Sub InferenceShapeDoesNotInventAlphaUncertaintyForNonNb()
        Dim model As New GLM(New Poisson(), New Log()) With {.bHosmerLemeshow = False}
        model.data(New Double(,) {{1}, {2}, {3}, {4}})
        model.Fit(1)
        Dim r = PriorWeightReportTablesV1.BuildInference(model)
        Assert.AreEqual(6, r.GetLength(0))
        Assert.AreEqual(4, r.GetLength(1))
        Assert.AreEqual("NOT_EXPOSED", CStr(r(2, 2)))
        Assert.AreEqual("NOT_APPLICABLE", CStr(r(2, 3)))
    End Sub
End Class
