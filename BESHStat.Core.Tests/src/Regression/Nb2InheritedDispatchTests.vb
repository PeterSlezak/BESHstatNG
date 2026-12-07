Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class Nb2InheritedDispatchTests
    Private NotInheritable Class RequestInput
        Public Data As Double(,)
        Public Rows As Integer()
        Public Offsets As Double()
        Public Weights As Double()
        Public Names As String() = {"y", "x1", "x2"}
    End Class

    Private Shared Function Input() As RequestInput
        Dim directory As New DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory)
        While directory IsNot Nothing
            Dim path = IO.Path.Combine(directory.FullName, "BESHStat.Core.Tests", "TestData", "glm_nb2_full.csv")
            If File.Exists(path) Then
                Dim lines = File.ReadAllLines(path), value As New RequestInput
                Assert.AreEqual(81, lines.Length, "The original weighted-offset workflow uses all80 original observations.")
                ReDim value.Data(79, 2) : ReDim value.Rows(79) : ReDim value.Offsets(79) : ReDim value.Weights(79)
                For i = 0 To 79
                    Dim cells = lines(i + 1).Split(","c)
                    For j = 0 To 2 : value.Data(i, j) = Double.Parse(cells(j + 1), CultureInfo.InvariantCulture) : Next
                    value.Rows(i) = 7 + 3 * i
                    value.Offsets(i) = 0.03 * ((i + 1) Mod 3)
                    value.Weights(i) = 1.0 + ((i + 1) Mod 2)
                Next
                Return value
            End If
            directory = directory.Parent
        End While
        Throw New FileNotFoundException("Original glm_nb2_full.csv is required; no substitute reference is created.")
    End Function

    Private Shared Function NewModel() As GLM_NB
        Return New GLM_NB(New Log()) With {.bReturnCov = True, .bComputeResiduals = True, .bIterationDetails = True}
    End Function

    Private Shared Sub Request(fit As GLM_NB, value As RequestInput, throughBase As Boolean,
                               Optional offsetMode As String = "nonzero", Optional alpha As Double = 0.05,
                               Optional iterations As Integer = 200)
        Dim offset = If(offsetMode = "omitted", Nothing, If(offsetMode = "zero", New Double(79) {}, value.Offsets))
        If throughBase Then
            Dim inherited As GLM = fit
            inherited.data(value.Data, value.Rows, offset, value.Weights)
            inherited.setVarNames(value.Names)
            inherited.settingInputs(alpha, iterations, 0.000000000001)
        Else
            fit.data(value.Data, value.Rows, offset, value.Weights)
            fit.setVarNames(value.Names)
            fit.settingInputs(alpha, iterations, 0.000000000001)
        End If
    End Sub

    Private Shared Function Field(value As Object, name As String) As Object
        Dim owner = value.GetType()
        While owner IsNot Nothing
            Dim member = owner.GetField(name, BindingFlags.Instance Or BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.DeclaredOnly)
            If member IsNot Nothing Then Return member.GetValue(value)
            owner = owner.BaseType
        End While
        Throw New MissingFieldException(name)
    End Function

    Private Shared Function TypedQuery(fit As GLM_NB, name As String) As Object
        Select Case name
            Case "ObservedResponses" : Return fit.ObservedResponses
            Case "ObservationWeights" : Return fit.ObservationWeights
            Case "PredictedResponses" : Return fit.PredictedResponses
            Case "Xdata" : Return fit.Xdata
            Case "LinPred" : Return fit.LinPred
            Case "VarCovar" : Return fit.VarCovar
            Case "LogLikelihood" : Return fit.LogLikelihood
            Case "LogLikelihoodUnscaled" : Return fit.LogLikelihoodUnscaled
            Case "DFresid" : Return fit.DFresid
            Case "Converged" : Return fit.Converged
            Case Else : Throw New ArgumentException(name)
        End Select
    End Function

    Private Shared Function BaseQuery(fit As GLM, name As String) As Object
        Select Case name
            Case "ObservedResponses" : Return fit.ObservedResponses
            Case "ObservationWeights" : Return fit.ObservationWeights
            Case "PredictedResponses" : Return fit.PredictedResponses
            Case "Xdata" : Return fit.Xdata
            Case "LinPred" : Return fit.LinPred
            Case "VarCovar" : Return fit.VarCovar
            Case "LogLikelihood" : Return fit.LogLikelihood
            Case "LogLikelihoodUnscaled" : Return fit.LogLikelihoodUnscaled
            Case "DFresid" : Return fit.DFresid
            Case "Converged" : Return fit.Converged
            Case Else : Throw New ArgumentException(name)
        End Select
    End Function

    Private Shared ReadOnly QueryNames As String() = {"ObservedResponses", "ObservationWeights", "PredictedResponses", "Xdata", "LinPred", "VarCovar", "LogLikelihood", "LogLikelihoodUnscaled", "DFresid", "Converged"}

    Private Shared Sub SameValue(expected As Object, actual As Object, label As String)
        Assert.AreEqual(expected.GetType(), actual.GetType(), label & " type")
        If TypeOf expected Is Array Then
            Dim a = DirectCast(expected, Array), b = DirectCast(actual, Array)
            Assert.AreEqual(a.Rank, b.Rank, label & " rank")
            For dimension = 0 To a.Rank - 1
                Assert.AreEqual(a.GetLength(dimension), b.GetLength(dimension), label & " dimension")
            Next
            CollectionAssert.AreEqual(a, b, label & " values")
        Else
            Assert.AreEqual(expected, actual, label)
        End If
    End Sub

    Private Shared Sub AssertCompletedParity(fit As GLM_NB)
        Dim inherited As GLM = fit
        For Each name In QueryNames
            SameValue(TypedQuery(fit, name), BaseQuery(inherited, name), name)
        Next
        Assert.IsTrue(inherited.Converged)
        Assert.IsTrue(fit.GetCompletedConsumerCandidate().HasWeights)
        Assert.AreEqual(77, inherited.DFresid)
        Assert.IsTrue(Double.IsNaN(inherited.AIC))
        Assert.IsTrue(Double.IsNaN(inherited.BIC))
        Assert.IsTrue(Double.IsNaN(inherited.AICc))
        Assert.AreEqual("UNAVAILABLE_NULL_DISPERSION_NOT_REFITTED", fit.GetJointInferenceCandidate().LRStatus)
    End Sub

    Private Shared Sub AssertIndependentWeightedOffset(fit As GLM_NB)
        ' Immutable installed-R likelihood/score and conditional expected-information
        ' references from84; these original budgets precede this dispatch repair.
        Dim beta = {0.86025174210098521, 0.14098910618305707, 0.036571890533228325}
        Dim covariance As Double(,) = {{0.0136214212776408, -0.000389954851938175, -0.000450562511264347},
            {-0.000389954851938175, 0.0122936711328352, 0.0000304752630695381},
            {-0.000450562511264347, 0.000030475263069538, 0.0268874744242476}}
        Assert.AreEqual(1.2191078861768969, fit.NBalpha, 0.00000001 + 0.00000001 * 1.2191078861768969)
        Assert.AreEqual(-248.30135690014362, fit.LogLikelihood, 0.000000001 + 0.00000000001 * 248.30135690014362)
        For j = 0 To 2
            Assert.AreEqual(beta(j), fit.results.Coeffs_est(j), 0.00000001 + 0.00000001 * Math.Abs(beta(j)))
            For k = 0 To 2
                Assert.AreEqual(covariance(j, k), fit.VarCovar(j, k), 0.00000002 + 0.00000002 * Math.Abs(covariance(j, k)))
            Next
        Next
        Dim value = Input(), means = fit.PredictedResponses, predictor = fit.LinPred, residuals = fit.AllResiduals
        Assert.AreEqual(80, means.Length) : Assert.AreEqual(81, residuals.GetLength(0)) : Assert.AreEqual(7, residuals.GetLength(1))
        For i = 0 To 79
            Dim eta = beta(0) + beta(1) * value.Data(i, 1) + beta(2) * value.Data(i, 2) + value.Offsets(i)
            Assert.AreEqual(eta, predictor(i), 0.0000001 + 0.00000002 * Math.Abs(eta), "eta row " & value.Rows(i))
            Dim mean = Math.Exp(eta)
            Assert.AreEqual(mean, means(i), 0.0000001 + 0.00000002 * mean, "mean row " & value.Rows(i))
            Assert.AreEqual(value.Data(i, 0) - mean, CDbl(residuals(i + 1, 0)), 0.0000001 + 0.00000002 * Math.Abs(value.Data(i, 0) - mean))
        Next
        Dim meanFit = Field(fit, "pNBglm")
        CollectionAssert.AreEqual(value.Rows, DirectCast(Field(meanFit, "pRowNums"), Integer()), "Actual selected mean source rows")
        CollectionAssert.AreEqual(value.Offsets, DirectCast(Field(meanFit, "pOffset"), Double()), "Actual selected mean offset values")
        Assert.IsTrue(fit.GetCompletedConsumerCandidate().HasOffset)
        AssertCompletedParity(fit)
    End Sub

    Private Shared Sub AssertUnavailable(fit As GLM_NB, busy As Boolean)
        Dim inherited As GLM = fit
        Assert.IsFalse(fit.Converged) : Assert.IsFalse(inherited.Converged)
        For Each name In QueryNames.Where(Function(q) q <> "Converged")
            Dim typed = Assert.ThrowsException(Of InvalidOperationException)(Sub() GC.KeepAlive(TypedQuery(fit, name)), name & " typed")
            Dim viaBase = Assert.ThrowsException(Of InvalidOperationException)(Sub() GC.KeepAlive(BaseQuery(inherited, name)), name & " inherited")
            Assert.AreEqual(typed.Message, viaBase.Message, name)
            Assert.AreEqual(If(busy, "NB8 selected query unavailable while a fit is in progress.", "NB8 selected query requires a successfully published terminal fit."), viaBase.Message)
        Next
    End Sub

    <DataTestMethod, DataRow(False), DataRow(True)>
    Public Sub RequestDispatchRetainsWeightedOffsetIndependentRoot(throughBase As Boolean)
        Dim fit = NewModel() : Request(fit, Input(), throughBase)
        Dim inherited As GLM = fit
        inherited.Fit(1)
        AssertIndependentWeightedOffset(fit)
    End Sub

    <DataTestMethod, DataRow("ObservedResponses"), DataRow("ObservationWeights"), DataRow("PredictedResponses")>
    <DataRow("Xdata"), DataRow("LinPred"), DataRow("VarCovar"), DataRow("LogLikelihood"), DataRow("LogLikelihoodUnscaled"), DataRow("DFresid")>
    Public Sub InheritedQueriesRequireTheSameCompletedTerminal(name As String)
        Dim fit = NewModel() : Request(fit, Input(), False)
        Dim typed = Assert.ThrowsException(Of InvalidOperationException)(Sub() GC.KeepAlive(TypedQuery(fit, name)))
        Dim inherited = Assert.ThrowsException(Of InvalidOperationException)(Sub() GC.KeepAlive(BaseQuery(DirectCast(fit, GLM), name)))
        Assert.AreEqual(typed.Message, inherited.Message)
    End Sub

    <TestMethod>
    Public Sub CompletedInheritedQueriesHaveCurrentValuesAndDetachedCopies()
        Dim fit = NewModel() : Request(fit, Input(), False) : fit.Fit(1) : AssertIndependentWeightedOffset(fit)
        Dim inherited As GLM = fit
        For Each name In QueryNames.Take(6)
            Dim expected = DirectCast(TypedQuery(fit, name), Array), returned = DirectCast(BaseQuery(inherited, name), Array)
            If returned.Rank = 1 Then
                returned.SetValue(-999.0, 0)
            Else
                returned.SetValue(-999.0, 0, 0)
            End If
            SameValue(expected, BaseQuery(inherited, name), name & " repeated base getter")
            SameValue(expected, TypedQuery(fit, name), name & " typed getter")
        Next
    End Sub

    <DataTestMethod, DataRow(False), DataRow(True)>
    Public Sub BothRequestRoutesOwnCopiedDataRowsOffsetsWeightsAndNames(throughBase As Boolean)
        Dim value = Input(), expected = Input(), fit = NewModel()
        Request(fit, value, throughBase)
        value.Data(0, 0) = 1000 : value.Rows(0) = -99 : value.Offsets(0) = 99 : value.Weights(0) = 0 : value.Names(1) = "caller mutation"
        CollectionAssert.AreEqual(expected.Data, DirectCast(Field(fit, "pData"), Double(,)))
        CollectionAssert.AreEqual(expected.Rows, DirectCast(Field(fit, "pRowNums"), Integer()))
        CollectionAssert.AreEqual(expected.Offsets, DirectCast(Field(fit, "pOffset"), Double()))
        CollectionAssert.AreEqual(expected.Weights, DirectCast(Field(fit, "pWeights"), Double()))
        CollectionAssert.AreEqual(expected.Names, DirectCast(Field(fit, "pVarNames"), String()))
        fit.Fit(1) : AssertIndependentWeightedOffset(fit)
        ' The immutable packet stores predictor labels; the consumer adds its
        ' intercept label separately. Response y is not a parameter-name slot.
        CollectionAssert.AreEqual(expected.Names.Skip(1).ToArray(), fit.GetCompletedConsumerCandidate().ParameterNames)
    End Sub

    <DataTestMethod, DataRow(False), DataRow(True)>
    Public Sub RepeatedOffsetPresenceTransitionsPreserveExplicitZeroMetadata(throughBase As Boolean)
        Dim fit = NewModel(), value = Input()
        For Each mode In {"nonzero", "zero", "omitted", "nonzero", "omitted", "zero"}
            Request(fit, value, throughBase, mode) : fit.Fit(1)
            Assert.AreEqual(mode <> "omitted", fit.GetCompletedConsumerCandidate().HasOffset, mode)
            Dim expected = If(mode = "nonzero", value.Offsets, New Double(79) {})
            CollectionAssert.AreEqual(expected, DirectCast(Field(Field(fit, "pNBglm"), "pOffset"), Double()), mode)
            If mode = "nonzero" Then
                AssertIndependentWeightedOffset(fit)
            Else
                ' Independent zero-offset root diagnoses a different effective model;
                ' it is correct only when zero/omitted offset was actually requested.
                Assert.AreEqual(1.219960849040467, fit.NBalpha, 0.00000001 + 0.00000001 * 1.219960849040467)
                Assert.AreEqual(-248.32802838571311, fit.LogLikelihood, 0.000000001 + 0.00000000001 * 248.32802838571311)
                Assert.AreEqual(0.8908016984599002, fit.results.Coeffs_est(0), 0.00000001 + 0.00000001 * 0.8908016984599002)
                AssertCompletedParity(fit)
            End If
        Next
    End Sub

    Private NotInheritable Class FirstProfileProgress
        Implements IProgressReporter
        Public Callback As Action
        Public ReadOnly Messages As New List(Of String)
        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            Messages.Add(message)
            If Messages.Count = 1 AndAlso message = "NB9 bounded profile evaluation 1" Then Callback.Invoke()
        End Sub
    End Class

    <DataTestMethod, DataRow("data"), DataRow("controls"), DataRow("names")>
    Public Sub InheritedMutatorsCannotBypassBusyGuard(member As String)
        Dim fit = NewModel(), value = Input() : Request(fit, value, False) : fit.Fit(1)
        Dim inherited As GLM = fit, observed As Boolean = False
        Dim progress As New FirstProfileProgress With {.Callback = Sub()
            observed = True
            AssertUnavailable(fit, True)
            Dim operation As Action
            Select Case member
                Case "data" : operation = Sub() inherited.data(value.Data, value.Rows, value.Offsets, value.Weights)
                Case "controls" : operation = Sub() inherited.settingInputs(0.2, 7, 0.1)
                Case "names" : operation = Sub() inherited.setVarNames({"bad"})
                Case Else : Throw New ArgumentException(member)
            End Select
            Assert.AreEqual("NB8 request update rejected while a fit is in progress; active request unchanged.",
                            Assert.ThrowsException(Of InvalidOperationException)(Sub() operation.Invoke()).Message)
            Assert.AreEqual("NB8 overlapping or reentrant Fit rejected before mutation.",
                            Assert.ThrowsException(Of InvalidOperationException)(Sub() inherited.Fit(1)).Message)
        End Sub}
        inherited.Fit(1, progress:=progress)
        Assert.IsTrue(observed)
        AssertIndependentWeightedOffset(fit)
        Assert.AreEqual(0.05, fit.results.alpha, 0.0)
    End Sub

    <DataTestMethod, DataRow("interrupt"), DataRow("cancel"), DataRow("callback")>
    Public Sub InheritedQueriesWithholdFailedAdmittedFitAndRetry(kind As String)
        Dim fit = NewModel() : Request(fit, Input(), False) : fit.Fit(1)
        Dim inherited As GLM = fit, armed As Boolean = False
        Dim progress As New FirstProfileProgress With {.Callback = Sub()
            AssertUnavailable(fit, True)
            If kind = "callback" Then Throw New ApplicationException("deliberate inherited-contract callback failure")
            armed = True
        End Sub}
        Dim oldCancel = CoreServices.Regression.CancellationRequested, oldInterrupt = CoreServices.Regression.InterruptionRequested
        Try
            CoreServices.Regression.CancellationRequested = Function() kind = "cancel" AndAlso armed
            CoreServices.Regression.InterruptionRequested = Function() kind = "interrupt" AndAlso armed
            Select Case kind
                Case "cancel" : Assert.ThrowsException(Of OperationCanceledException)(Sub() inherited.Fit(1, progress:=progress))
                Case "interrupt" : Assert.AreEqual("NB9 profile interrupted; terminal result unavailable.", Assert.ThrowsException(Of InvalidOperationException)(Sub() inherited.Fit(1, progress:=progress)).Message)
                Case "callback" : Assert.AreEqual("deliberate inherited-contract callback failure", Assert.ThrowsException(Of ApplicationException)(Sub() inherited.Fit(1, progress:=progress)).Message)
            End Select
        Finally
            CoreServices.Regression.CancellationRequested = oldCancel : CoreServices.Regression.InterruptionRequested = oldInterrupt
        End Try
        AssertUnavailable(fit, False)
        Assert.IsNull(fit.results)
        Request(fit, Input(), True) : inherited.Fit(1) : AssertIndependentWeightedOffset(fit)
    End Sub

    <DataTestMethod, DataRow("offset-nan"), DataRow("offset-infinity"), DataRow("offset-size")>
    <DataRow("weight-negative"), DataRow("weight-nan"), DataRow("weight-size"), DataRow("one-row"), DataRow("controls")>
    Public Sub InvalidInheritedRequestsPreserveTheSamePriorTerminal(kind As String)
        For Each throughBase In {False, True}
            Dim fit = NewModel() : Request(fit, Input(), False) : fit.Fit(1)
            Dim before = fit.PredictedResponses, value = Input()
            Select Case kind
                Case "offset-nan" : value.Offsets(0) = Double.NaN
                Case "offset-infinity" : value.Offsets(0) = Double.PositiveInfinity
                Case "offset-size" : value.Offsets = {0.03}
                Case "weight-negative" : value.Weights(0) = -1
                Case "weight-nan" : value.Weights(0) = Double.NaN
                Case "weight-size" : value.Weights = {1}
                Case "one-row" : value.Data = New Double(,) {{2.0, 0.1, 0.2}} : value.Rows = {7} : value.Offsets = {0.03} : value.Weights = {1}
            End Select
            Request(fit, value, throughBase, iterations:=If(kind = "controls", 7, 200))
            Dim inherited As GLM = fit
            Assert.ThrowsException(Of InvalidOperationException)(Sub() inherited.Fit(1))
            AssertCompletedParity(fit)
            CollectionAssert.AreEqual(before, fit.PredictedResponses)
            CollectionAssert.AreEqual(before, inherited.PredictedResponses)
            Request(fit, Input(), throughBase) : inherited.Fit(1) : AssertIndependentWeightedOffset(fit)
        Next
    End Sub

    <TestMethod>
    Public Sub OrdinaryGlmKeepsItsExistingNonSnapshotRequestAndGetterBehavior()
        Dim value = Input(), fit As New GLM(New Gaussian(), New Identity()) With {.bReturnCov = True}
        fit.data(value.Data, value.Rows, value.Offsets, value.Weights)
        fit.setVarNames(value.Names) : fit.settingInputs(0.05, 200, 0.000000000001)
        Assert.AreSame(value.Data, Field(fit, "pData"))
        Assert.AreSame(value.Rows, Field(fit, "pRowNums"))
        Assert.AreSame(value.Offsets, Field(fit, "pOffset"))
        Assert.AreSame(value.Weights, Field(fit, "pWeights"))
        Assert.AreSame(value.Names, Field(fit, "pVarNames"))
        fit.Fit(1)
        Assert.IsTrue(fit.Converged)
        Assert.AreSame(fit.PredictedResponses, fit.PredictedResponses)
        Assert.AreSame(value.Weights, fit.ObservationWeights)
    End Sub
End Class
