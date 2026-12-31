Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core.regression

Public NotInheritable Class LinearModelWeightOptions
    Public Sub New(Optional method As LinearModelWeightMethod = LinearModelWeightMethod.FromSelection,
                   Optional scaling As LinearModelWeightScaling = LinearModelWeightScaling.MethodDefault,
                   Optional predictors As IEnumerable(Of Integer) = Nothing, Optional includeAuxiliaryIntercept As Boolean = True)
        Me.Method = method
        Me.Scaling = scaling
        Me.Predictors = Array.AsReadOnly(If(predictors, Enumerable.Empty(Of Integer)()).ToArray())
        Me.IncludeAuxiliaryIntercept = includeAuxiliaryIntercept
    End Sub

    Public ReadOnly Property Method As LinearModelWeightMethod
    Public ReadOnly Property Scaling As LinearModelWeightScaling
    Public ReadOnly Property Predictors As IReadOnlyList(Of Integer)
    Public ReadOnly Property IncludeAuxiliaryIntercept As Boolean

    Friend Function ValidationMessage(weightColumn As Integer) As String
        If Not [Enum].IsDefined(GetType(LinearModelWeightMethod), Method) OrElse
           Not [Enum].IsDefined(GetType(LinearModelWeightScaling), Scaling) Then Return "Choose a valid weighting method and normalization."
        Dim resolved = If(Method = LinearModelWeightMethod.FromSelection,
            If(weightColumn >= 0, LinearModelWeightMethod.Supplied, LinearModelWeightMethod.Ordinary), Method)
        If (resolved = LinearModelWeightMethod.Supplied) <> (weightColumn >= 0) Then
            Return "Supplied weights require a weight column. Clear the supplied weight role to use another method."
        End If
        Dim needsPredictors = LinearModel.RequiresWeightPredictors(resolved)
        If needsPredictors <> (Predictors.Count > 0) OrElse (Not needsPredictors AndAlso Not IncludeAuxiliaryIntercept) Then
            Return "Select weighting predictors and an auxiliary intercept setting only for a method with an auxiliary equation."
        End If
        If resolved = LinearModelWeightMethod.Ordinary AndAlso Scaling = LinearModelWeightScaling.MeanOne Then Return "Ordinary least squares uses unit weights."
        Return Nothing
    End Function
End Class
