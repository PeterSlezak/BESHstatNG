Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class FactorInputWindowsRouteTests
    <TestMethod>
    Public Sub CompiledRunFaValidatesOptionsBeforeCoreFitAndPreservesWorkbookOutput()
        Dim reader = GetType(MultivariateChartAdapterTests).GetMethod("Calls", BindingFlags.NonPublic Or BindingFlags.Static)
        Dim run = GetType(Ui11PCA).GetMethod("RunFA", BindingFlags.NonPublic Or BindingFlags.Instance)
        Dim calls = DirectCast(reader.Invoke(Nothing, New Object() {run}), List(Of MethodBase))

        Dim validate = calls.FindIndex(Function(method) method.DeclaringType Is GetType(FactorInputApplicationService) AndAlso
                                                        method.Name = "ValidateModelOptions")
        Dim fit = calls.FindIndex(Function(method) method.DeclaringType Is GetType(FactorAnalysis) AndAlso method.Name = "Calculate")
        Assert.IsTrue(validate >= 0 AndAlso fit > validate)
        For Each name In {"WriteFactorData", "ProjectReport", "PlanFactorDrawings", "CompleteWorkbook"}
            Assert.AreEqual(1, calls.Where(Function(method) method.Name = name).Count(), name)
            Assert.IsTrue(calls.FindIndex(Function(method) method.Name = name) > fit, name)
        Next
    End Sub
End Class
