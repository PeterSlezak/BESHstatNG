Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class GeeWeightedInitializationTests
    Private Shared Function Parse(text As String) As Double()
        Return text.Split(","c).Select(Function(value) Double.Parse(value, CultureInfo.InvariantCulture)).ToArray()
    End Function
    <DataTestMethod, DataRow(True, "AR1"), DataRow(False, "AR1"), DataRow(True, "Toeplitz"), DataRow(False, "Toeplitz"), DataRow(True, "Unstructured"), DataRow(False, "Unstructured")>
    Public Sub InvalidAuxiliaryBinomialIdentityUsesAnActualFamilyLinkSeedAndCleansCancelledTrials(intercept As Boolean, working As String)
        Dim folder As String = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "GeeWeightedReferences")
        Dim text() As String = File.ReadLines(Path.Combine(folder, "identity-initialization-inputs.tsv")).Single(Function(line) line.StartsWith(intercept.ToString() & Convert.ToChar(9), StringComparison.Ordinal)).Split(Convert.ToChar(9))(1).Split(";"c)
        Dim y() As Double = Parse(text(0)), x() As Double = Parse(text(1)), columns As Integer = If(intercept, 2, 3), data(y.Length - 1, columns) As Double
        For row As Integer = 0 To y.Length - 1
            data(row, 0) = y(row)
            For column As Integer = 0 To columns - 1 : data(row, column + 1) = x(row * columns + column) : Next
        Next
        Dim model As New GEE(New Binomial(), New Identity(), GEEcovStructUtils.createGEEcovMat(working))
        model.SetDataWithDesign(data, text(2).Split(","c).Cast(Of Object)().ToArray(), intercept, Parse(text(6)).Select(Function(value) CInt(value)).ToArray(), Parse(text(3)), Parse(text(4)), Parse(text(5)))
        model.setVarNames(New String() {"y"}.Concat(Enumerable.Range(1, columns).Select(Function(value) "x" & value)).ToArray(), "cluster", "offset", "case weights", "time")
        model.settingInputs(0.05, 1000, 0.0000000000001R, False)
        Dim oldCancel As Func(Of Boolean) = CoreServices.Regression.CancellationRequested, candidateMeans() As Double = Nothing, armed As Boolean = False
        Try
            CoreServices.Regression.CancellationRequested = Function()
                                                                If model.Diagnostics.Any(Function(value) value.Contains("Weighted Binomial Identity uses validated family/link seed candidate")) Then
                                                                    candidateMeans = model.PredictedResponsesInInputOrder : armed = True : Return True
                                                                End If
                                                                Return False
                                                            End Function
            Assert.ThrowsException(Of OperationCanceledException)(Sub() model.Fit(False))
        Finally
            CoreServices.Regression.CancellationRequested = oldCancel
        End Try
        Assert.IsTrue(armed, "The actual validated family/link candidate must progress to the ordinary reference cancellation boundary.")
        Assert.IsNotNull(candidateMeans) : Assert.AreEqual(y.Length, candidateMeans.Length)
        Assert.IsTrue(candidateMeans.All(Function(value) Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value) AndAlso value > 0.0 AndAlso value < 1.0), "A real finite differentiable Binomial mean seed, without a hidden intercept or logarithmic substitute.")
        Assert.IsNull(model.results.Coeffs_est) : Assert.IsNull(model.PredictedResponsesInInputOrder) : Assert.IsNull(model.LinearPredictors)
        Assert.IsNull(model.GetParameterCovarianceMatrix("Robust")) : Assert.IsNull(model.WorkingCorrelationMatrix)
        'A valid seed is not a stationary Independence root or completed full fit;
        'the normal existing reference score/rank/correction contract still applies.
    End Sub
End Class
