Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core.AppInfrastructure

Namespace regression
    Public Enum LinearModelWeightMethod
        FromSelection
        Ordinary
        Supplied
        AbsoluteResidualSd
        SquaredResidualVariance
        LogVariance
        SquaredFittedResponse
        UclaSquaredResidual
        UclaLogSquaredResidual
    End Enum

    Public Enum LinearModelWeightScaling
        MethodDefault
        Original
        MeanOne
    End Enum

    Public Enum LinearModelCovariance
        ModelBased
        HC0
        HC1
        HC2
        HC3
    End Enum

    Public NotInheritable Class LinearModelWeightFit
        Friend Sub New(method As LinearModelWeightMethod, scaling As LinearModelWeightScaling,
                       applied As Double(), raw As Double(), logs As Double(), logDivisor As Double,
                       initial As LinearModel, auxiliary As LinearModel, auxiliaryFitted As Double(),
                       auxiliaryCoefficients As Double(), auxiliaryNames As String(), auxiliaryIntercept As Boolean)
            Me.Method = method
            Me.Scaling = scaling
            Me.AppliedWeights = View(applied)
            Me.RawWeights = View(raw)
            Me.LogRawWeights = View(logs)
            Me.LogDivisor = logDivisor
            Me.InitialFitted = View(initial?.Fitted)
            Me.InitialResiduals = View(initial?.Residuals)
            Me.AuxiliaryFitted = View(auxiliaryFitted)
            Me.AuxiliaryCoefficients = View(auxiliaryCoefficients)
            Me.AuxiliaryNames = View(auxiliaryNames)
            Me.AuxiliaryIntercept = If(auxiliary Is Nothing, Nothing, CType(auxiliaryIntercept, Boolean?))
        End Sub

        Private Shared Function View(Of T)(values As T()) As IReadOnlyList(Of T)
            Return If(values Is Nothing, Nothing, Array.AsReadOnly(values))
        End Function

        Public ReadOnly Property Method As LinearModelWeightMethod
        Public ReadOnly Property Scaling As LinearModelWeightScaling
        Public ReadOnly Property AppliedWeights As IReadOnlyList(Of Double)
        Public ReadOnly Property RawWeights As IReadOnlyList(Of Double)
        Public ReadOnly Property LogRawWeights As IReadOnlyList(Of Double)
        Public ReadOnly Property LogDivisor As Double
        Public ReadOnly Property InitialFitted As IReadOnlyList(Of Double)
        Public ReadOnly Property InitialResiduals As IReadOnlyList(Of Double)
        Public ReadOnly Property AuxiliaryFitted As IReadOnlyList(Of Double)
        Public ReadOnly Property AuxiliaryCoefficients As IReadOnlyList(Of Double)
        Public ReadOnly Property AuxiliaryNames As IReadOnlyList(Of String)
        Public ReadOnly Property AuxiliaryIntercept As Boolean?
    End Class

    Partial Public Class LinearModel
        Public Property CoefficientCovariance As LinearModelCovariance
        Public Property EnableCancellationCheckpoints As Boolean
        Public ReadOnly Property RobustInferenceDiagnostic As String
            Get
                Return robustDiagnostic
            End Get
        End Property
        Private robustDiagnostic As String

        Public Shared Function RequiresWeightPredictors(method As LinearModelWeightMethod) As Boolean
            Return method = LinearModelWeightMethod.AbsoluteResidualSd OrElse
                   method = LinearModelWeightMethod.SquaredResidualVariance OrElse method = LinearModelWeightMethod.LogVariance OrElse
                   method = LinearModelWeightMethod.UclaSquaredResidual OrElse method = LinearModelWeightMethod.UclaLogSquaredResidual
        End Function

        Public Shared Function PrepareWeights(data As Double(,), names As String(), rows As Integer(),
                                              intercept As Boolean, powers As IEnumerable(Of LinearModelPolynomialColumn),
                                              supplied As Double(), method As LinearModelWeightMethod, scaling As LinearModelWeightScaling,
                                              Optional auxiliaryDesign As Double(,) = Nothing, Optional auxiliaryNames As String() = Nothing,
                                              Optional auxiliaryIntercept As Boolean = True,
                                              Optional auxiliaryPowers As IEnumerable(Of LinearModelPolynomialColumn) = Nothing) As LinearModelWeightFit
            If Not [Enum].IsDefined(GetType(LinearModelWeightMethod), method) OrElse
               Not [Enum].IsDefined(GetType(LinearModelWeightScaling), scaling) Then
                Throw New ArgumentException("Choose a valid weighting method and normalization.")
            End If
            If method = LinearModelWeightMethod.FromSelection Then
                method = If(supplied Is Nothing, LinearModelWeightMethod.Ordinary, LinearModelWeightMethod.Supplied)
            End If
            Dim estimated = method >= LinearModelWeightMethod.AbsoluteResidualSd
            If scaling = LinearModelWeightScaling.MethodDefault Then
                scaling = If(estimated, LinearModelWeightScaling.MeanOne, LinearModelWeightScaling.Original)
            End If
            If (method = LinearModelWeightMethod.Supplied) <> (supplied IsNot Nothing) Then
                Throw New ArgumentException("The selected weighting method and supplied weight column do not agree.")
            End If
            If RequiresWeightPredictors(method) <> (auxiliaryDesign IsNot Nothing) OrElse
               (auxiliaryDesign Is Nothing AndAlso (Not auxiliaryIntercept OrElse auxiliaryNames IsNot Nothing OrElse auxiliaryPowers IsNot Nothing)) Then
                Throw New ArgumentException("The selected weighting method and auxiliary equation do not agree.")
            End If
            If method = LinearModelWeightMethod.Ordinary AndAlso scaling <> LinearModelWeightScaling.Original Then
                Throw New ArgumentException("Ordinary least squares uses unit weights.")
            End If

            Dim count = data.GetLength(0)
            If rows Is Nothing OrElse rows.Length <> count OrElse rows.Distinct().Count() <> count Then
                Throw New ArgumentException("The weighting sample requires unique, aligned source rows.")
            End If
            Dim logs(count - 1), raw(count - 1), applied(count - 1) As Double
            Dim initial As LinearModel = Nothing, auxiliary As LinearModel = Nothing
            Dim auxFitted As Double() = Nothing, auxCoefficients As Double() = Nothing
            If method = LinearModelWeightMethod.Supplied Then
                If supplied.Length <> count Then Throw New ArgumentException("The supplied weights do not align with the sample.")
                CheckWeightRows(rows, method, "requires strictly positive finite weights",
                    Function(i) Not PositiveFinite(supplied(i)))
                For i = 0 To count - 1
                    raw(i) = supplied(i)
                    logs(i) = Math.Log(raw(i))
                Next
            ElseIf estimated Then
                initial = FitWeightStage(data, names, rows, intercept, powers, "Initial mean model")
                Dim yScale = Enumerable.Range(0, count).Max(Function(i) Math.Abs(data(i, 0)))
                Dim resolution = yScale * 1.414213562373095E-14R
                If method = LinearModelWeightMethod.SquaredFittedResponse Then
                    CheckWeightRows(rows, method, "requires a numerically resolved nonzero fitted response",
                        Function(i) Not LinearModelWeightedDesign.Finite(initial.Fitted(i)) OrElse Math.Abs(initial.Fitted(i)) <= resolution)
                    For i = 0 To count - 1
                        logs(i) = -2.0R * Math.Log(Math.Abs(initial.Fitted(i)))
                    Next
                Else
                    Dim width = auxiliaryDesign.GetLength(1)
                    If width = 0 OrElse auxiliaryDesign.GetLength(0) <> count OrElse
                       auxiliaryNames Is Nothing OrElse auxiliaryNames.Length <> width Then
                        Throw New ArgumentException("Select at least one aligned numeric weighting predictor.")
                    End If
                    If Not auxiliaryIntercept Then
                        For j = 0 To width - 1
                            Dim column = j
                            If Enumerable.Range(1, count - 1).All(Function(i) auxiliaryDesign(i, column) = auxiliaryDesign(0, column)) Then
                                Throw New ArgumentException("The auxiliary predictor " & auxiliaryNames(j) &
                                    " is constant. Use the auxiliary intercept checkbox for a constant term.")
                            End If
                        Next
                    End If
                    Dim logVariance = method = LinearModelWeightMethod.LogVariance OrElse method = LinearModelWeightMethod.UclaLogSquaredResidual
                    Dim squared = method = LinearModelWeightMethod.SquaredResidualVariance OrElse method = LinearModelWeightMethod.UclaSquaredResidual
                    If logVariance Then CheckWeightRows(rows, method, "requires a numerically resolved nonzero initial residual",
                        Function(i) Not LinearModelWeightedDesign.Finite(initial.Residuals(i)) OrElse Math.Abs(initial.Residuals(i)) <= resolution)
                    Dim eScale = If(logVariance, 1.0R, initial.Residuals.Max(Function(e) Math.Abs(e)))
                    If Not PositiveFinite(eScale) OrElse (Not logVariance AndAlso eScale <= resolution) Then
                        CheckWeightRows(rows, method, "cannot estimate a residual scale from an effectively exact initial fit", Function(i) True)
                    End If
                    Dim stage(count - 1, width) As Double
                    For i = 0 To count - 1
                        Dim magnitude = Math.Abs(initial.Residuals(i))
                        Dim ratio = magnitude / eScale
                        stage(i, 0) = If(logVariance, 2.0R * Math.Log(magnitude), If(squared, ratio * ratio, ratio))
                        For j = 0 To width - 1
                            stage(i, j + 1) = auxiliaryDesign(i, j)
                        Next
                    Next
                    auxiliary = FitWeightStage(stage, {"Auxiliary response"}.Concat(auxiliaryNames).ToArray(),
                        rows, auxiliaryIntercept, auxiliaryPowers, WeightMethodLabel(method) & " auxiliary equation")
                    Dim auxiliaryLogScale = If(logVariance, 0.0R, If(squared, 2.0R, 1.0R) * Math.Log(eScale))
                    CheckWeightRows(rows, method, If(logVariance, "requires finite fitted log variances", "requires positive finite fitted auxiliary scales"),
                        Function(i) Not LinearModelWeightedDesign.Finite(auxiliary.Fitted(i)) OrElse
                            (Not logVariance AndAlso auxiliary.Fitted(i) <= 0))
                    If method = LinearModelWeightMethod.UclaLogSquaredResidual Then
                        Dim maxLogResidual As Double = 0.0R
                        For i = 0 To count - 1
                            maxLogResidual = Math.Max(maxLogResidual, Math.Abs(stage(i, 0)))
                        Next
                        CheckWeightRows(rows, method, "requires a numerically resolved nonzero fitted log variance",
                            Function(i) Math.Abs(auxiliary.Fitted(i)) <= maxLogResidual * 1.414213562373095E-14R)
                    End If
                    auxFitted = auxiliary.Fitted.Select(Function(value) RestoreAuxiliaryScale(value, auxiliaryLogScale)).ToArray()
                    CheckWeightRows(rows, method, "cannot represent its fitted auxiliary scale",
                        Function(i) Not LinearModelWeightedDesign.Finite(auxFitted(i)) OrElse (Not logVariance AndAlso auxFitted(i) <= 0))
                    auxCoefficients = auxiliary.fittedCoefficients.Select(
                        Function(value) RestoreAuxiliaryScale(value.Value, auxiliaryLogScale)).ToArray()
                    For i = 0 To count - 1
                        Dim estimate = auxiliary.Fitted(i)
                        Dim logScale = Math.Log(If(logVariance, 1.0R, estimate)) + auxiliaryLogScale
                        Select Case method
                            Case LinearModelWeightMethod.LogVariance : logs(i) = -estimate
                            Case LinearModelWeightMethod.UclaLogSquaredResidual : logs(i) = -2.0R * Math.Log(Math.Abs(estimate))
                            Case LinearModelWeightMethod.SquaredResidualVariance : logs(i) = -logScale
                            Case Else : logs(i) = -2.0R * logScale
                        End Select
                    Next
                End If
                For i = 0 To count - 1
                    raw(i) = Math.Exp(logs(i))
                    If Not PositiveFinite(raw(i)) Then raw(i) = Double.NaN
                Next
            Else
                For i = 0 To count - 1
                    raw(i) = 1.0R
                Next
            End If

            Dim divisor As Double = 0.0R
            If scaling = LinearModelWeightScaling.MeanOne Then
                Dim largest = logs.Max()
                Dim maxRaw = If(supplied Is Nothing, 0.0R, supplied.Max())
                Dim relative As New LinearModelNumber(0.0R)
                For i = 0 To count - 1
                    relative += If(supplied Is Nothing, Math.Exp(logs(i) - largest), supplied(i) / maxRaw)
                Next
                Dim relativeMean = relative.Value / count
                Dim logRelativeMean = Math.Log(relativeMean)
                divisor = largest + logRelativeMean
                For i = 0 To count - 1
                    Dim ratio = If(supplied Is Nothing, 0.0R, supplied(i) / maxRaw)
                    applied(i) = If(ratio > 0.0R, ratio / relativeMean, Math.Exp((logs(i) - largest) - logRelativeMean))
                Next
            Else
                Array.Copy(raw, applied, count)
            End If
            CheckWeightRows(rows, method, "cannot represent positive finite applied weights on the selected scale",
                Function(i) Not PositiveFinite(applied(i)))
            Return New LinearModelWeightFit(method, scaling, applied, raw, logs, divisor, initial, auxiliary,
                                            auxFitted, auxCoefficients, auxiliaryNames, auxiliaryIntercept)
        End Function

        Private Shared Function RestoreAuxiliaryScale(value As Double, logScale As Double) As Double
            If value = 0.0R OrElse logScale = 0.0R Then Return value
            Dim magnitude = Math.Exp(Math.Log(Math.Abs(value)) + logScale)
            Return If(PositiveFinite(magnitude), Math.Sign(value) * magnitude, Double.NaN)
        End Function

        Private Shared Function FitWeightStage(data As Double(,), names As String(), rows As Integer(), intercept As Boolean,
                                               powers As IEnumerable(Of LinearModelPolynomialColumn), stage As String) As LinearModel
            Dim model As New LinearModel
            model.Data(data, names, rows, Nothing, powers)
            Try
                CoreServices.Logger.Debug("LinearModel.PrepareWeights: " & stage)
                model.FitCore(intercept, Nothing, CType(0, TermSumOfSquaresType), pointsOnly:=True)
            Catch ex As InvalidOperationException
                Throw New ArgumentException(stage & ": " & ex.Message, ex)
            End Try
            Return model
        End Function

        Private Shared Function PositiveFinite(value As Double) As Boolean
            Return value > 0.0R AndAlso LinearModelWeightedDesign.Finite(value)
        End Function

        Private Shared Sub CheckWeightRows(rows As Integer(), method As LinearModelWeightMethod, reason As String,
                                           invalid As Func(Of Integer, Boolean))
            Dim affected As New List(Of Integer)
            For i = 0 To rows.Length - 1
                If i Mod 256 = 0 Then CoreServices.Regression.ThrowIfCancellationRequested()
                If invalid(i) Then affected.Add(rows(i))
            Next
            If affected.Count > 0 Then
                Dim listed = String.Join(", ", affected.Take(20))
                Dim remainder = If(affected.Count > 20, $" (and {affected.Count - 20} more)", "")
                Throw New ArgumentException($"{WeightMethodLabel(method)} {reason}. Source rows: {listed}{remainder}.")
            End If
        End Sub

        Public Shared Function WeightMethodLabel(method As LinearModelWeightMethod) As String
            Select Case method
                Case LinearModelWeightMethod.Ordinary : Return "Ordinary least squares"
                Case LinearModelWeightMethod.Supplied : Return "Supplied weights"
                Case LinearModelWeightMethod.AbsoluteResidualSd : Return "Estimated SD from absolute residuals"
                Case LinearModelWeightMethod.SquaredResidualVariance : Return "Estimated variance from squared residuals"
                Case LinearModelWeightMethod.LogVariance : Return "Estimated log variance"
                Case LinearModelWeightMethod.SquaredFittedResponse : Return "Variance proportional to squared fitted response"
                Case LinearModelWeightMethod.UclaSquaredResidual : Return "UCLA wls0 e2 transformation"
            Case LinearModelWeightMethod.UclaLogSquaredResidual : Return "UCLA wls0 loge2 transformation"
            Case Else : Throw New ArgumentOutOfRangeException(NameOf(method))
            End Select
        End Function
    End Class
End Namespace
