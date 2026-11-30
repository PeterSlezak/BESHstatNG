Option Explicit On
Option Strict On
Imports System
Imports BESHStatNG.Core.regression


    ' NONSHIPPING: one completed-fit packet; no model or host ownership authorization.
    Public NotInheritable Class NbConsumerStateCandidateV1
        Private ReadOnly pBeta As Double()
        Private ReadOnly pSE As Double()
        Private ReadOnly pNames As String()
        Private ReadOnly pLabels As String()
        Private ReadOnly pValues As Object(,)
        Private ReadOnly pResidual As Object(,)
        Private ReadOnly pInverse As Func(Of Double, Double)
        Private ReadOnly pPrior As Func(Of Global.BESHStatNG.Core.Reporting.WeightMeaningV1, Global.BESHStatNG.Core.Reporting.PriorWeightReportV1)
        Private ReadOnly pBoundary As Func(Of Global.BESHStatNG.Core.Reporting.BoundaryInferenceV1)
        Private ReadOnly pJoint As Func(Of Nb2InferenceCandidateV1)
        Public ReadOnly Property IncludeIntercept As Boolean
        Public ReadOnly Property HasOffset As Boolean
        Public ReadOnly Property HasWeights As Boolean
        Public ReadOnly Property Alpha As Double
        Public ReadOnly Property ConfidenceAlpha As Double
        Public ReadOnly Property ComputationalSeconds As Double
        Public ReadOnly Property Warnings As String
        Public ReadOnly Property SampleRows As Integer

        Friend Sub New(worker As GLM_NB, Optional residualTable As Object(,) = Nothing)
            If worker Is Nothing OrElse worker.results Is Nothing OrElse Not worker.Converged Then
                Throw New InvalidOperationException("NB consumer packet requires a completed private worker.")
            End If
            pBeta = DirectCast(worker.results.Coeffs_est.Clone(), Double())
            pSE = DirectCast(worker.results.Coeffs_SEs.Clone(), Double())
            pNames = If(worker.results.varNames Is Nothing, New String() {}, DirectCast(worker.results.varNames.Clone(), String()))
            pLabels = If(worker.results.ModelTableLabels Is Nothing, Nothing, DirectCast(worker.results.ModelTableLabels.Clone(), String()))
            pValues = CloneTable(worker.results.ModelTableVals)
            pResidual = CloneTable(If(residualTable, worker.AllResiduals))
            IncludeIntercept = worker.results.bIntercept : HasOffset = worker.RequestedOffsetPresentCandidate : HasWeights = worker.pbWeigts
            Alpha = worker.NBalpha : ConfidenceAlpha = worker.results.alpha
            ComputationalSeconds = worker.CompTime : Warnings = worker.strError : SampleRows = worker.n
            ' The exact built-in link belongs only to the private worker. It is never returned.
            pInverse = AddressOf worker.pLink.inverse
            ' Both existing factories create fresh detached reports and reuse existing mathematics.
            ' Completed worker/covariance state is private and precomputed before publication.
            pPrior = AddressOf worker.GetPriorWeightReportV1
            pBoundary = AddressOf worker.GetBoundaryInferenceV1
            pJoint = AddressOf worker.GetJointInferenceCandidate
        End Sub

        Private Shared Function CloneTable(value As Object(,)) As Object(,)
            If value Is Nothing Then Return Nothing
            Dim result = DirectCast(value.Clone(), Object(,))
            For Each cell As Object In result
                If cell IsNot Nothing AndAlso cell.GetType().IsArray Then Throw New NotSupportedException("Mutable nested arrays are not supported in a consumer packet.")
            Next
            Return result
        End Function
        Public ReadOnly Property Coefficients As Double()
            Get
                Return DirectCast(pBeta.Clone(), Double())
            End Get
        End Property
        Public ReadOnly Property StandardErrors As Double()
            Get
                Return DirectCast(pSE.Clone(), Double())
            End Get
        End Property
        Public ReadOnly Property ParameterNames As String()
            Get
                Return DirectCast(pNames.Clone(), String())
            End Get
        End Property
        Public ReadOnly Property ModelLabels As String()
            Get
                Return If(pLabels Is Nothing, Nothing, DirectCast(pLabels.Clone(), String()))
            End Get
        End Property
        Public ReadOnly Property ModelValues As Object(,)
            Get
                Return CloneTable(pValues)
            End Get
        End Property
        Public ReadOnly Property ResidualValues As Object(,)
            Get
                Return CloneTable(pResidual)
            End Get
        End Property
        Public Function InverseLink(eta As Double) As Double
            Return pInverse(eta)
        End Function
        Public Function CreatePriorWeightReport(meaning As Global.BESHStatNG.Core.Reporting.WeightMeaningV1) As Global.BESHStatNG.Core.Reporting.PriorWeightReportV1
            Return pPrior(meaning)
        End Function
        Public Function CreateBoundaryInferenceReport() As Global.BESHStatNG.Core.Reporting.BoundaryInferenceV1
            Return pBoundary()
        End Function
        Public Function CreateJointInferenceReport() As Nb2InferenceCandidateV1
            Return pJoint()
        End Function
        Public Sub ValidateCachedSchema(names As String(), intercept As Boolean, hasOffset As Boolean, hasWeights As Boolean)
            If intercept <> IncludeIntercept OrElse hasOffset <> Me.HasOffset OrElse hasWeights <> Me.HasWeights OrElse
               names Is Nothing OrElse names.Length <> pNames.Length Then
                Throw New InvalidOperationException("NB cached design metadata differs from the completed packet; query unavailable.")
            End If
            For i As Integer = 0 To names.Length - 1
                If Not String.Equals(names(i), pNames(i), StringComparison.Ordinal) Then Throw New InvalidOperationException("NB cached parameter names differ from the completed packet; query unavailable.")
            Next
        End Sub
    End Class

    Partial Public Class GLM_NB
        Public Function GetCompletedConsumerCandidate() As NbConsumerStateCandidateV1
            ' Capture one generation, then allow that packet to survive later refits.
            Return ReadTerminalCandidate().ConsumerState
        End Function
    End Class
