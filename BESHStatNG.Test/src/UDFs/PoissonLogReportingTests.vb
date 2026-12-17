Option Strict On

Imports System
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports GlmUdf = BESHStatNG.WorksheetFunctions.GLMUDFs

<TestClass, DoNotParallelize>
Public Class PoissonLogReportingTests
    <TestMethod>
    Public Sub NativeSummaryAndWorksheetKeepNumericTailSeparateFromItsDisplay()
        Dim x As Object(,) = {{0.0R}, {0.0R}, {0.0R}, {1.0R}, {1.0R}, {1.0R}}
        Dim y As Object(,) = {{0.0R}, {1.0R}, {2.0R}, {90.0R}, {100.0R}, {110.0R}}
        Dim model As New GLM(New Poisson(), New Log())
        model.data(New Double(,) {{0, 0}, {1, 0}, {2, 0}, {90, 1}, {100, 1}, {110, 1}})
        model.settingInputs(0.05R, 50, 0.000001R)
        model.Fit(1)
        Dim native = model.wrapResults()(1).ToOutputModel()
        Dim probability = CDbl(native.Values(native.HeaderTopRows + 6, 3))
        Assert.AreEqual(model.DevianceG2pvalue, probability)
        Assert.IsTrue(probability > 0.0R AndAlso Math.Abs(probability / 5.065239437009418E-86R - 1.0R) < 3.0E-12R)
        Dim h = GlmUdf.GLM_FIT(y, x, "X", "poisson", "log", maxIter:=50, tol:=0.000001R)
        Assert.IsInstanceOfType(h, GetType(String))
        Try
            Dim tests = DirectCast(GlmUdf.GLM_TESTS(h), Object(,))
            Assert.AreEqual(model.DevianceG2chisq, CDbl(tests(7, 1)), 0.000000001R)
            StringAssert.StartsWith(CStr(tests(7, 3)), "<")
        Finally
            GlmUdf.GLM_DROP(h)
        End Try
    End Sub

    <TestMethod>
    Public Sub WorksheetUnitLeverageKeepsIndependentCellsAndBlankInfluence()
        Dim h = GlmUdf.GLM_FIT(New Object(,) {{1.0R}, {2.0R}, {4.0R}, {0.0R}, {3.0R}},
                            New Object(,) {{0.0R}, {0.0R}, {0.0R}, {0.0R}, {1.0R}}, "X", "poisson", "log")
        Assert.IsInstanceOfType(h, GetType(String))
        Try
            Dim residual = DirectCast(GlmUdf.GLM_RESID(h), Object(,))
            Assert.AreEqual(6, residual.GetLength(0))
            Assert.AreEqual(7, residual.GetLength(1))
            Assert.AreEqual(1.0R, CDbl(residual(5, 3)))
            Assert.IsInstanceOfType(residual(5, 0), GetType(Double))
            For j As Integer = 4 To 6 : Assert.AreEqual("", CStr(residual(5, j))) : Next
            Dim cook = DirectCast(GlmUdf.GLM_RESID(h, "cook", False), Object(,))
            Assert.AreEqual("", CStr(cook(4, 0)))
        Finally
            GlmUdf.GLM_DROP(h)
        End Try
    End Sub

    <TestMethod>
    Public Sub WorksheetWeightReportPreservesLabelsAndFixedSpills()
        Dim y As Object(,) = {{1.0R}, {4.0R}, {3.0R}, {7.0R}, {5.0R}, {4.0R}, {11.0R}, {8.0R}}
        Dim x As Object(,) = {{0.0R}, {1.0R}, {2.0R}, {3.0R}, {4.0R}, {5.0R}, {6.0R}, {7.0R}}
        Dim o As Object(,) = {{0.0R}, {Math.Log(2)}, {0.0R}, {Math.Log(4)}, {Math.Log(2)}, {0.0R}, {Math.Log(3)}, {Math.Log(2)}}
        Dim w As Object(,) = {{1.0R}, {2.0R}, {3.0R}, {4.0R}, {2.0R}, {1.0R}, {1.0R}, {3.0R}}
        Dim h = GlmUdf.GLM_FIT(y, x, "X", "poisson", "log", o, w)
        Assert.IsInstanceOfType(h, GetType(String))
        Try
            Dim tests = DirectCast(GlmUdf.GLM_TESTS(h), Object(,))
            Assert.AreEqual(19, tests.GetLength(0))
            Assert.AreEqual(4, tests.GetLength(1))
            StringAssert.Contains(CStr(tests(5, 0)), "descriptive unweighted")
            Assert.AreEqual(-14.3185870117268R, CDbl(tests(5, 1)), 3.0E-10R)
            For Each row In {7, 11, 12, 13} : Assert.AreEqual("", CStr(tests(row, 1))) : Next
            For Each row In {7, 8, 9} : Assert.AreEqual("", CStr(tests(row, 3))) : Next
            Dim opted = DirectCast(GlmUdf.GLM_REPORT_V1(h, "frequency"), Object(,))
            Assert.AreEqual(23, opted.GetLength(0))
            Assert.AreEqual("UNAVAILABLE_SEE_STATUS", CStr(opted(15, 1)))
            Assert.AreEqual("UNAVAILABLE_SEE_STATUS", CStr(opted(20, 1)))
        Finally
            GlmUdf.GLM_DROP(h)
        End Try
    End Sub
End Class
