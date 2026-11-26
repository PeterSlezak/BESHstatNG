Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic

Namespace regression
    ''' <summary>NONSHIPPING bounded opt-in whole producer. Fits once using the
    ''' unchanged existing engine, then evaluates three matched workspaces.
    ''' The fresh request is owned exclusively by this invocation; no concurrent
    ''' request mutation or native lifetime contract is implied.</summary>
    Public NotInheritable Class CsWholeInferenceProducerC8
        Private Sub New()
        End Sub

        Public Shared Function TryFit(request As MixedModelFitRequest,
                                      y As Double(), x As Double(,), subjects As Integer(), sourceRows As Integer(),
                                      ByRef fit As MixedModelResult,
                                      ByRef policies As List(Of CsWholeInferencePolicyC8),
                                      ByRef diagnostic As String) As Boolean
            fit = Nothing : policies = Nothing : diagnostic = String.Empty
            If request Is Nothing OrElse request.Data Is Nothing OrElse
               request.FitMethod <> MixedModelFitMethod.REML OrElse
               Not TypeOf request.ResidualStruct Is CompoundSymmetryR OrElse request.Data.Q <> 0 OrElse
               request.Data.UniqueVisitValues.Length <> 3 OrElse request.Data.Nobs <> If(y Is Nothing, -1, y.Length) OrElse
               y Is Nothing OrElse x Is Nothing OrElse subjects Is Nothing OrElse sourceRows Is Nothing OrElse
               y.Length < 7 OrElse y.Length > 128 OrElse x.GetLength(0) <> y.Length OrElse
               x.GetLength(1) <> 6 OrElse subjects.Length <> y.Length OrElse sourceRows.Length <> y.Length Then
                diagnostic = "Only bounded six-column, three-visit residual-CS REML requests are supported."
                Return False
            End If
            ' Verify the exact supplied arrays against the actual engine block data.
            Dim seen(y.Length - 1) As Boolean
            Dim rowMap As New Dictionary(Of Integer, Integer)()
            For i As Integer = 0 To sourceRows.Length - 1
                If rowMap.ContainsKey(sourceRows(i)) Then diagnostic = "Duplicate source row identifier." : Return False
                rowMap.Add(sourceRows(i), i)
            Next
            Dim groupSubjects As New HashSet(Of Integer)()
            For Each block As MixedModelSubjectBlock In request.Data.Blocks
                If block Is Nothing Then diagnostic = "Missing engine block." : Return False
                Dim indices As Integer() = block.RowIndices
                Dim by As Double() = block.Y, bx As Double(,) = block.X
                If indices Is Nothing OrElse indices.Length < 1 OrElse indices.Length > 3 OrElse
                   by Is Nothing OrElse bx Is Nothing OrElse by.Length <> indices.Length OrElse
                   bx.GetLength(0) <> indices.Length OrElse bx.GetLength(1) <> 6 Then
                    diagnostic = "Malformed engine block dimensions." : Return False
                End If
                For Each label As Integer In indices
                    If Not rowMap.ContainsKey(label) Then diagnostic = "Engine source row identifier is not in the supplied mapping." : Return False
                Next
                Dim sid As Integer = subjects(rowMap(indices(0)))
                If Not groupSubjects.Add(sid) Then diagnostic = "Subject mapping is not one-to-one." : Return False
                For i As Integer = 0 To indices.Length - 1
                    Dim row As Integer = rowMap(indices(i))
                    If row < 0 OrElse row >= y.Length OrElse seen(row) OrElse subjects(row) <> sid OrElse
                        BitConverter.DoubleToInt64Bits(by(i)) <> BitConverter.DoubleToInt64Bits(y(row)) Then
                        diagnostic = "Engine response/subject row identity mismatch." : Return False
                    End If
                    seen(row) = True
                    For j As Integer = 0 To 5
                        If BitConverter.DoubleToInt64Bits(bx(i, j)) <> BitConverter.DoubleToInt64Bits(x(row, j)) Then
                            diagnostic = "Engine fixed-design row identity mismatch." : Return False
                        End If
                    Next
                Next
            Next
            For Each value As Boolean In seen
                If Not value Then diagnostic = "Engine row population mismatch." : Return False
            Next
            Try
                Dim completed As MixedModelResult = New MixedModelEngine(request).Fit()
                If completed Is Nothing OrElse Not completed.Converged OrElse completed.Beta Is Nothing OrElse
                   completed.ResidualCovarianceUserScale Is Nothing OrElse completed.ResidualCovarianceUserScale.GetLength(0) <> 3 Then
                    diagnostic = "Existing REML fit or three-visit covariance unavailable."
                    Return False
                End If
                Dim covariance As Double(,) = completed.ResidualCovarianceUserScale
                Dim v As Double = covariance(0, 0), c As Double = covariance(0, 1)
                For i As Integer = 0 To 2
                    For j As Integer = 0 To 2
                        If Math.Abs(covariance(i, j) - If(i = j, v, c)) > 1.0E-12R * Math.Max(v, Math.Abs(c)) Then
                            diagnostic = "Actual fitted covariance is not the supported CS chart." : Return False
                        End If
                    Next
                Next
                Dim answer As New List(Of CsWholeInferencePolicyC8)()
                Dim names As String() = {"OBSERVED_NONLINEAR_CONTROL", "EXPECTED_NONLINEAR_CONTROL", "EXPECTED_AFFINE_CANDIDATE"}
                For mode As Integer = 0 To 2
                    Dim ws As MixedModelKrWorkspace = Nothing, beta As Double() = Nothing, information As Double(,) = Nothing, msg As String = Nothing
                    If Not CsInferenceWorkspaceC8.TryBuild(y, x, subjects, {v, c}, mode <> 0, mode = 2, ws, beta, information, msg) Then
                        diagnostic = names(mode) & ": " & msg : Return False
                    End If
                    Dim delta As Double = 0.0R
                    For j As Integer = 0 To beta.Length - 1
                        delta = Math.Max(delta, Math.Abs(beta(j) - completed.Beta(j)))
                    Next
                    If delta > 1.0E-8R * (1.0R + Math.Abs(completed.Beta(0))) Then
                        diagnostic = "Actual engine beta differs from frozen CS GLS reconstruction." : Return False
                    End If
                    ' New detached inference result; the original engine result is not mutated.
                    Dim inference As New MixedModelResult With {
                        .Beta = DirectCast(completed.Beta.Clone(), Double()),
                        .VarBeta = DirectCast(ws.VarBeta.Clone(), Double(,)),
                        .FixedInferenceMethod = MixedModelFixedInferenceMethod.KenwardRoger,
                        .KenwardRogerWorkspace = ws,
                        .KenwardRogerAdjustedVarBeta = DirectCast(ws.AdjustedVarBeta.Clone(), Double(,))}
                    answer.Add(New CsWholeInferencePolicyC8 With {.Name = names(mode), .Information = information,
                               .Workspace = ws, .Inference = inference, .BetaReconstructionMaxAbs = delta})
                Next
                fit = completed : policies = answer
                diagnostic = "Existing REML fit unchanged; expected affine inference is prospective only."
                Return True
            Catch ex As Exception
                diagnostic = ex.GetType().FullName & ": " & ex.Message
                Return False
            End Try
        End Function
    End Class

    Public NotInheritable Class CsWholeInferencePolicyC8
        Public Property Name As String
        Public Property Information As Double(,)
        Public Property Workspace As MixedModelKrWorkspace
        Public Property Inference As MixedModelResult
        Public Property BetaReconstructionMaxAbs As Double
    End Class
End Namespace
