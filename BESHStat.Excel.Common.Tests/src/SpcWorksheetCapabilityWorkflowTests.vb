Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core.StatisticalProcessControl
Imports BESHStatNG.Excel.Common

Public Partial Class SpcWorksheetWorkflowTests
    <TestMethod>
    Public Sub SpcWorksheetAttributePoolingAndCapability()
        Dim attributeOptions As New SpcWorksheetOptions With {.Chart = SpcChartType.PChart, .DenominatorColumn = 2, .IncludeCapability = True}
        Dim chart = SpcWorksheetApplicationService.Run(Range({{1.0, 10.0}, {3.0, 30.0}}), attributeOptions)
        CollectionAssert.AreEqual({0.1, 0.1}, Values(chart, "spc-panel-1", "centre"))
        Dim upper = Values(chart, "spc-panel-1", "ucl")
        Assert.AreEqual(0.384604989415, upper(0), 0.000000001)
        Assert.AreEqual(0.264316767252, upper(1), 0.000000001)
        Dim unequal = SpcWorksheetApplicationService.Run(Range({{2.0, 10.0}, {2.0, 30.0}}), attributeOptions)
        CollectionAssert.AreEqual({0.1, 0.1}, Values(unequal, "spc-panel-1", "centre"))
        Assert.AreEqual(0.1, NamedValue(Table(unequal, "spc-capability"), "Rate"), 0.000000001)

        Dim options As New SpcWorksheetOptions With {.Chart = SpcChartType.XBarS, .Estimator = SpcWithinSigmaEstimator.PooledStandardDeviation,
            .BiasCorrection = False, .IncludeCapability = True, .LowerSpecification = 4, .UpperSpecification = 16, .Target = 10,
            .LastPhaseIPoint = 3}
        Dim grouped = SpcWorksheetApplicationService.Run(Range({{9, 11, 13}, {9, 11, 13}, {9, 11, 13}, {90, 110, 130}}), options)
        Dim indices = Table(grouped, "spc-capability-indices")
        Assert.AreEqual(1.0, NamedValue(indices, "Cp", 2), 0.000000001)
        Assert.AreEqual(5.0 / 6, NamedValue(indices, "Cpk", 2), 0.000000001)
        Assert.AreEqual(1.154700538379, NamedValue(indices, "Pp", 2), 0.000000001)
        Assert.AreEqual(0.962250448649, NamedValue(indices, "Ppk", 2), 0.000000001)
        Dim fixed = SpcCapability.Analyze(New SpcContinuousCapabilityRequest({10.0, 11.0, 12.0},
            New SpcSpecificationLimits(lowerSpecificationLimit:=4, upperSpecificationLimit:=16), processMean:=11, withinProcessSigma:=2, overallProcessSigma:=2.5))
        Dim dictionary = fixed.Indices.ToDictionary(Function(index) index.Name, Function(index) index.Estimate)
        Assert.AreEqual(1.0, dictionary("Cp"), 0.000000001)
        Assert.AreEqual(5.0 / 6, dictionary("Cpk"), 0.000000001)
        Assert.AreEqual(0.8, dictionary("Pp"), 0.000000001)
        Assert.AreEqual(2.0 / 3, dictionary("Ppk"), 0.000000001)
    End Sub

    <TestMethod>
    Public Sub SpcWorksheetCapabilityMovingRangesRespectGapsAndStageBoundaries()
        Dim options As New SpcWorksheetOptions With {.IncludeCapability = True, .IncludePlot = False,
            .LowerSpecification = 0, .UpperSpecification = 20, .BiasCorrection = False, .ExclusionColumn = 2}
        Dim excluded = Range({{1, False}, {2, False}, {100, True}, {10, False}, {11, False}})
        Dim output = SpcWorksheetApplicationService.Run(excluded, options)
        Dim capability = Table(output, "spc-capability")
        ' The admitted measurement sequence has two runs: [1,2] and [10,11].
        ' With bias correction off the average range is the within sigma.
        Assert.AreEqual(1.0, NamedValue(capability, "Within sigma"), 0.000000001)
        Assert.AreEqual(4.0, NamedValue(capability, "Measurements"))
        Assert.AreEqual(Math.Sqrt(82.0 / 3), NamedValue(capability, "Overall sample sigma"), 0.000000001)

        options.ExclusionColumn = 0
        options.Missing = SpcMissingValuePolicy.OmitPoint
        Dim missing = Range({{1}, {2}, {Nothing}, {10}, {11}})
        Dim missingOutput = SpcWorksheetApplicationService.Run(missing, options)
        Assert.AreEqual(1.0, NamedValue(Table(missingOutput, "spc-capability"), "Within sigma"), 0.000000001)

        options.StageColumn = 2
        Dim staged = Range({{1, "A"}, {2, "A"}, {10, "B"}, {11, "B"}})
        Dim stagedOutput = SpcWorksheetApplicationService.Run(staged, options)
        Assert.AreEqual(1.0, NamedValue(Table(stagedOutput, "spc-capability"), "Within sigma"), 0.000000001)
    End Sub
End Class
