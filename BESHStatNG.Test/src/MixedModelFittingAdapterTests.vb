Option Explicit On
Option Strict On
Imports BESHStatNG.Core.AppInfrastructure
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.regression, BESHStatNG.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class MixedModelFittingAdapterTests
    Private NotInheritable Class LoggerProbe
        Implements Global.BESHStatNG.Core.AppInfrastructure.IAppLogger
        Public ReadOnly Messages As New List(Of String)
        Public Sub Message(value As String) Implements Global.BESHStatNG.Core.AppInfrastructure.IAppLogger.Info, Global.BESHStatNG.Core.AppInfrastructure.IAppLogger.Warn,
            Global.BESHStatNG.Core.AppInfrastructure.IAppLogger.Debug, Global.BESHStatNG.Core.AppInfrastructure.IAppLogger.Trace, Global.BESHStatNG.Core.AppInfrastructure.IAppLogger.WriteError, Global.BESHStatNG.Core.AppInfrastructure.IAppLogger.Error
            Messages.Add(value)
        End Sub
        Public Sub Failure(ex As Exception, Optional message As String = Nothing) Implements Global.BESHStatNG.Core.AppInfrastructure.IAppLogger.Error
            Messages.Add(If(message, "") & ex.GetType().Name)
        End Sub
        Public Sub WriteFailure(ex As Exception, message As String) Implements Global.BESHStatNG.Core.AppInfrastructure.IAppLogger.WriteError
            Messages.Add(If(message, "") & ex.GetType().Name)
        End Sub
        Public Sub Dispose() Implements IDisposable.Dispose
        End Sub
    End Class

    <TestMethod>
    Public Sub RealAdapterFactoriesPreserveExactlyOneOriginalFactorySideEffect()
        Dim saved = Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Logger, probe As New LoggerProbe
        Try
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Logger = probe
            For Each row In MixedModelFittingFittingTests.Aliases().Concat({New Object() {"R", "unknown"}, New Object() {"G", "unknown"}, New Object() {"R", Nothing}, New Object() {"G", Nothing}})
                Dim side = CStr(row(0)), token = CStr(row(1)), originalError As String = Nothing, currentError As String = Nothing
                Dim originalType As Type = Nothing, currentType As Type = Nothing
                probe.Messages.Clear()
                Try
                    originalType = If(side = "R", MixedModelRStructUtils.createMixedModelRStruct(token).GetType(), MixedModelGStructUtils.createMixedModelGStruct(token).GetType())
                Catch ex As ApplicationException
                    originalError = ex.Message
                End Try
                Dim expectedMessages = probe.Messages.ToArray()
                probe.Messages.Clear()
                Try
                    currentType = If(side = "R", Global.BESHStatNG.Excel.Common.MixedModelFittingOptions.CreateResidualStructure(token).GetType(), Global.BESHStatNG.Excel.Common.MixedModelFittingOptions.CreateRandomStructure(token).GetType())
                Catch ex As ApplicationException
                    currentError = ex.Message
                End Try
                Assert.AreEqual(originalError, currentError)
                Assert.AreEqual(originalType, currentType)
                CollectionAssert.AreEqual(expectedMessages, probe.Messages.ToArray())
                Assert.AreEqual(1, probe.Messages.Count)
            Next
            probe.Messages.Clear()
            Dim selection As New MixedModelFittingOptions(MixedModelWorkflowKind.LMM,
                New MixedModelWorkflowOptions With {.ResidualStructure = "unknown", .RandomStructure = "unknown", .Optimizer = "unknown"})
            selection.DesignDiagnostics(Nothing)
            Assert.AreEqual(0, probe.Messages.Count, "Selection and portable diagnostics must remain silent.")
        Finally
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Logger = saved
        End Try
    End Sub

    <DataTestMethod><DataRow("MMRM|AR1|Large-sample normal|REML|missing")><DataRow("LMM|Random Intercept|Large-sample normal|REML|novisit")><DataRow("LMM|Random Intercept + Slope|Satterthwaite|REML|sleep-unbalanced")>
    Public Sub ShippingCovarianceObjectsAreReusedThroughAcquiredRequest(key As String)
        Dim f = MixedModelWorkflowFixture.Load(key), original = MixedModelWorkflowFixture.LegacyRequest(key, f)
        Dim raw As New DataObj, values(f.Y.Length - 1, 0) As Object
        For i = 0 To f.Y.Length - 1
            values(i, 0) = f.Y(i)
        Next
        raw.DataImportRawMatrix(values, {"response"}, firstSourceRow:=101)
        ' Existing accepted capture entry uses actual Windows caption projection.
        Dim workflow = MixedModelWorkflowAdapterTests.Capture(key, f, original.Data, raw)
        Dim residual = Global.BESHStatNG.Excel.Common.MixedModelFittingOptions.CreateResidualStructure(workflow.Options.ResidualStructure)
        Dim random = If(workflow.Kind = MixedModelWorkflowKind.LMM, Global.BESHStatNG.Excel.Common.MixedModelFittingOptions.CreateRandomStructure(workflow.Options.RandomStructure), Nothing)
        Dim req = workflow.CreateAcquiredCoreRequest(residual, random)
        Assert.AreSame(residual, req.ResidualStruct)
        If random IsNot Nothing Then Assert.AreSame(random, req.RandomStruct)
        Assert.AreSame(original.Data, req.Data)
        CollectionAssert.AreEqual(original.Data.Blocks.SelectMany(Function(b) b.RowIndices).ToArray(), req.Data.Blocks.SelectMany(Function(b) b.RowIndices).ToArray())
        Dim report = MixedModelWorkflowFixture.Fit(key, req), expected = MixedModelWorkflowFixture.Fit(key, original)
        LinearBinomialRegressionFixture.AssertCapture(MixedModelWorkflowFixture.Capture(key, original, expected), MixedModelWorkflowFixture.Capture(key, req, report), key)
    End Sub
End Class
