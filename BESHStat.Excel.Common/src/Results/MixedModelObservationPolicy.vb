Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core.regression

''' <summary>Detached, completely validated Data-sheet output in acquisition order.</summary>
Public NotInheritable Class MixedModelObservationSheet
    Private ReadOnly pHeaders As String()
    Private ReadOnly pValues As Object(,)
    Friend Sub New(headers() As String, values(,) As Object, issues As IEnumerable(Of RegressionDiagnostic))
        pHeaders = DirectCast(headers.Clone(), String())
        pValues = values
        Diagnostics = New List(Of RegressionDiagnostic)(issues).AsReadOnly()
    End Sub
    Public ReadOnly Property Available As Boolean
        Get
            Return pValues IsNot Nothing AndAlso Not Diagnostics.Any(Function(d) d.Blocking)
        End Get
    End Property
    Public ReadOnly Property Headers As String()
        Get
            Return DirectCast(pHeaders.Clone(), String())
        End Get
    End Property
    Public ReadOnly Property Values As Object(,)
        Get
            Return If(pValues Is Nothing, Nothing, DirectCast(pValues.Clone(), Object(,)))
        End Get
    End Property
    Public ReadOnly Property Diagnostics As IReadOnlyList(Of RegressionDiagnostic)
End Class

''' <summary>Joins the actual produced vector axis to the captured acquisition snapshot.
''' No sorting, refitting, model mutation or inference/convergence policy is performed.</summary>
Public NotInheritable Class MixedModelObservationPolicy
    Private Sub New()
    End Sub
    Private Shared Function Failed(issues As List(Of RegressionDiagnostic), field As String, message As String) As MixedModelObservationSheet
        MixedModelWorkflowPolicy.Issue(issues, "output." & field, message)
        Return New MixedModelObservationSheet(Array.Empty(Of String)(), Nothing, issues)
    End Function
    Public Shared Function Prepare(request As MixedModelWorkflowRequest, result As MixedModelResult,
                                   residuals As Boolean) As MixedModelObservationSheet
        Dim issues As New List(Of RegressionDiagnostic)
        If request Is Nothing OrElse request.Data Is Nothing OrElse request.Data.CoreData Is Nothing Then
            Return Failed(issues, "request", "The captured mixed-model observation snapshot is unavailable.")
        End If
        issues.AddRange(request.Data.Diagnostics)
        If issues.Any(Function(d) d.Blocking) Then Return New MixedModelObservationSheet(Array.Empty(Of String)(), Nothing, issues)
        If result Is Nothing Then Return Failed(issues, "result", "The current mixed-model result is unavailable.")
        Dim data = request.Data.CoreData, rows = request.Data.InputRowIds, subjects = request.Data.SubjectIds
        Dim n = data.Nobs, fixedNames = request.FixedNames, randomNames = request.RandomNames
        If n <= 0 OrElse rows Is Nothing OrElse rows.Length <> n OrElse subjects Is Nothing OrElse subjects.Length <> n Then
            Return Failed(issues, "shape", "Captured observations, source IDs and subjects must have the same nonempty row axis.")
        End If
        If fixedNames Is Nothing OrElse fixedNames.Length <> data.P OrElse
            (request.Kind = MixedModelWorkflowKind.LMM AndAlso (randomNames Is Nothing OrElse randomNames.Length <> data.Q)) Then
            Return Failed(issues, "columns", "Captured fixed/random column names must match the immutable design.")
        End If
        ' Preserve the existing header-identity diagnostics; unrelated option
        ' diagnostics remain observational for an already acquired Core fit.
        issues.AddRange(request.Validation.Diagnostics.Where(Function(d) d.Code = "mixed.fixed.names" OrElse d.Code = "mixed.random.names"))
        If issues.Any(Function(d) d.Blocking) Then Return New MixedModelObservationSheet(Array.Empty(Of String)(), Nothing, issues)
        Dim inputPositions As New Dictionary(Of Integer, Integer)
        For i = 0 To n - 1
            If inputPositions.ContainsKey(rows(i)) Then Return Failed(issues, "duplicate", "Captured source row IDs must be unique.")
            inputPositions.Add(rows(i), i)
        Next
        Dim blockRows = request.Data.BlockRowIds, blockToInput = request.Data.BlockToInputIndices
        If blockRows.Length <> n OrElse blockToInput.Length <> n OrElse blockRows.Distinct().Count() <> n OrElse
            blockRows.Any(Function(id) Not inputPositions.ContainsKey(id)) OrElse blockToInput.Distinct().Count() <> n OrElse
            blockToInput.Any(Function(i) i < 0 OrElse i >= n) Then
            Return Failed(issues, "mapping", "Core block rows must form an exact bijection with captured acquisition rows.")
        End If
        Dim fitted = result.FittedMarginal, rawResidual = result.ResidualRaw
        Dim hasFitted = fitted IsNot Nothing AndAlso fitted.Length > 0
        Dim hasResidual = residuals AndAlso rawResidual IsNot Nothing AndAlso rawResidual.Length > 0
        Dim vectorPositions As Dictionary(Of Integer, Integer) = Nothing
        If hasFitted OrElse hasResidual Then
            Dim axis = result.ObservationRowIds
            If Not result.ObservationRowsBelongTo(data) OrElse axis.Length <> n OrElse axis.Distinct().Count() <> n OrElse
                axis.Any(Function(id) Not inputPositions.ContainsKey(id)) OrElse result.Nobs <> n OrElse
                (hasFitted AndAlso fitted.Length <> n) OrElse (hasResidual AndAlso rawResidual.Length <> n) Then
                Return Failed(issues, "axis", "Current fitted/residual values cannot be authenticated against the captured observation axis.")
            End If
            vectorPositions = New Dictionary(Of Integer, Integer)
            For i = 0 To n - 1 : vectorPositions.Add(axis(i), i) : Next
        End If
        If Not hasFitted Then MixedModelWorkflowPolicy.Issue(issues, "output.fitted", "The current result has no marginal fitted vector; that column is absent.", False)
        If residuals AndAlso Not hasResidual Then MixedModelWorkflowPolicy.Issue(issues, "output.residual", "The current result has no raw marginal residual vector; that column is absent.", False)
        Dim headers As New List(Of String) From {"Row ID", request.ResponseKey}
        headers.AddRange(fixedNames)
        If request.Kind = MixedModelWorkflowKind.LMM Then headers.AddRange(randomNames.Select(Function(name) "Z: " & name))
        headers.Add(request.SubjectKey)
        If data.HasVisit Then headers.Add(request.VisitKey)
        If hasFitted Then headers.Add("Fitted marginal")
        If hasResidual Then headers.Add("Residual")
        Dim values(n - 1, headers.Count - 1) As Object, seen(n - 1) As Boolean
        For Each block In data.Blocks
            Dim ids = block.RowIndices, y = block.Y, x = block.X, z = block.Z, visits = block.Visit
            If ids.Length <> y.Length OrElse x.GetLength(0) <> y.Length OrElse x.GetLength(1) <> data.P OrElse
                (request.Kind = MixedModelWorkflowKind.LMM AndAlso (z Is Nothing OrElse z.GetLength(0) <> y.Length OrElse z.GetLength(1) <> data.Q)) OrElse
                (data.HasVisit AndAlso (visits Is Nothing OrElse visits.Length <> y.Length)) Then
                Return Failed(issues, "block", "Immutable subject-block row/column axes do not match the captured output.")
            End If
            For i = 0 To ids.Length - 1
                Dim target = inputPositions(ids(i))
                If seen(target) OrElse Not String.Equals(Convert.ToString(subjects(target), CultureInfo.InvariantCulture), block.SubjectKey, StringComparison.Ordinal) Then
                    Return Failed(issues, "subject", "Subject blocks do not match captured source-row identities.")
                End If
                seen(target) = True
                values(target, 0) = rows(target) : values(target, 1) = y(i)
                Dim column = 2
                For j = 0 To data.P - 1 : values(target, column) = x(i, j) : column += 1 : Next
                If request.Kind = MixedModelWorkflowKind.LMM Then
                    For j = 0 To data.Q - 1 : values(target, column) = z(i, j) : column += 1 : Next
                End If
                values(target, column) = subjects(target) : column += 1
                If data.HasVisit Then values(target, column) = visits(i) : column += 1
                If hasFitted Then values(target, column) = fitted(vectorPositions(ids(i))) : column += 1
                If hasResidual Then values(target, column) = rawResidual(vectorPositions(ids(i)))
            Next
        Next
        If seen.Any(Function(value) Not value) Then Return Failed(issues, "coverage", "Every captured source row must occur exactly once in the Data sheet.")
        Return New MixedModelObservationSheet(headers.ToArray(), values, issues)
    End Function
End Class
