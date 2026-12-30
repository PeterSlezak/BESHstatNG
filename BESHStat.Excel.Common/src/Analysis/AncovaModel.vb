Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.regression

Friend NotInheritable Class AncovaTerm
    Friend Sub New(factors As Integer, covariate As Integer, caption As String, start As Integer, width As Integer)
        Me.Factors = factors
        Me.Covariate = covariate
        Me.Caption = caption
        Columns = Enumerable.Range(start, width).ToArray()
    End Sub

    ' Bit 1 identifies A, bit 2 identifies B. -1 denotes a factor-only term.
    Friend ReadOnly Factors As Integer
    Friend ReadOnly Covariate As Integer
    Friend ReadOnly Caption As String
    Friend ReadOnly Columns As Integer()

    Friend Function IsStrictSubsetOf(other As AncovaTerm) As Boolean
        Return (Factors And other.Factors) = Factors AndAlso (Covariate = -1 OrElse Covariate = other.Covariate) AndAlso
            (Factors <> other.Factors OrElse Covariate <> other.Covariate)
    End Function
End Class

Friend NotInheritable Class AncovaModel
    Friend ReadOnly Input As AncovaInput
    Friend ReadOnly Options As AncovaOptions
    Friend ReadOnly Terms As New List(Of AncovaTerm)
    Friend ReadOnly SelectedTerms As AncovaTerm()
    Friend ReadOnly Projection As LinearModelProjection
    Friend ReadOnly CommonFit As LinearModelProjectionFit
    Friend ReadOnly VaryingFit As LinearModelProjectionFit
    Friend ReadOnly Fit As LinearModelProjectionFit
    Friend ReadOnly SlopeUnavailable As String
    Friend ReadOnly CommonWidth As Integer
    Friend ReadOnly VaryingWidth As Long
    Friend ReadOnly ReportBudget As Decimal
    Friend ReadOnly HasCellGrid As Boolean
    Private ReadOnly fitOrigin As Double()
    Private ReadOnly referenceOffset As Double()
    Private width As Integer = 1

    Friend Sub New(input As AncovaInput, options As AncovaOptions, token As CancellationToken, budget As Long)
        Me.Input = input
        Me.Options = options
        fitOrigin = input.PooledReference
        referenceOffset = input.Reference.Select(Function(value, k) value - fitOrigin(k)).ToArray()
        If referenceOffset.Any(Function(value) Not AncovaInput.Finite(value)) Then
            input.AddIssue("scale", Input.Language.Text("The adjustment reference is outside the numeric range of the fitted design. Change the reference or units."))
            Return
        End If
        Dim ab = CLng(input.A.Count - 1) * (input.B.Count - 1)
        Dim commonSize = 1L + input.Reference.Length + input.A.Count - 1 + input.B.Count - 1 +
            If(options.Design = AncovaDesign.Crossed, ab, 0)
        VaryingWidth = commonSize + (commonSize - 1 - input.Reference.Length) * input.Reference.Length
        If commonSize >= input.Rows.Count OrElse (options.Heterogeneous AndAlso VaryingWidth >= input.Rows.Count) Then
            input.AddIssue("residual-df", Input.Language.Text("The requested model has too many coefficients for positive residual degrees of freedom."))
            Return
        End If
        Dim selectedWidth = If(options.Heterogeneous, VaryingWidth, commonSize)
        Dim primaryBytes = AncovaCapacity.ProjectionBytes(input.Rows.Count, commonSize, selectedWidth)
        If primaryBytes > budget Then
            input.AddIssue("capacity", Input.Language.Text("The requested model ({0} rows and {1} coefficients) exceeds the analytical workspace available on this host.", input.Rows.Count, selectedWidth))
            Return
        End If
        Dim largerBytes = If(VaryingWidth < input.Rows.Count,
            AncovaCapacity.ProjectionBytes(input.Rows.Count, commonSize, VaryingWidth), CDec(budget) + 1)
        Dim buildLarger = VaryingWidth < input.Rows.Count AndAlso largerBytes <= budget
        ReportBudget = budget - If(buildLarger, largerBytes, primaryBytes)
        Dim cells = CLng(input.A.Count) * input.B.Count
        Dim gridBytes = AncovaCapacity.GridBytes(cells, selectedWidth, input.Reference.Length)
        HasCellGrid = cells <= SpreadsheetRangeAddress.ExcelMaxRows - 3 AndAlso gridBytes <= ReportBudget
        If HasCellGrid Then
            ReportBudget -= gridBytes
        Else
            input.AddIssue("grid-capacity", Input.Language.Text("The complete {0}-cell grid exceeds the available report capacity. Adjusted means, group slopes and their comparisons are unavailable.", cells), True)
        End If
        For x = 0 To input.Reference.Length - 1
            AddTerm(0, x)
        Next
        AddTerm(1, -1)
        If options.Design <> AncovaDesign.OneWay Then AddTerm(2, -1)
        If options.Design = AncovaDesign.Crossed Then AddTerm(3, -1)
        CommonWidth = width
        If buildLarger Then
            For factors = 1 To If(options.Design = AncovaDesign.Crossed, 3, If(options.Design = AncovaDesign.Additive, 2, 1))
                For x = 0 To input.Reference.Length - 1
                    AddTerm(factors, x)
                Next
            Next
        ElseIf VaryingWidth >= input.Rows.Count Then
            SlopeUnavailable = Input.Language.Text("The larger model has too many coefficients for positive residual degrees of freedom.")
        Else
            SlopeUnavailable = Input.Language.Text("The larger slope model ({0} coefficients) exceeds the analytical workspace available on this host.", VaryingWidth)
        End If
        SelectedTerms = Terms.Where(Function(t) options.Heterogeneous OrElse t.Columns(0) < CommonWidth).ToArray()
        Dim matrix(input.Rows.Count - 1, width - 1) As Double
        For i = 0 To input.Rows.Count - 1
            token.ThrowIfCancellationRequested()
            Dim observation = input.Rows(i)
            Dim z = observation.X.Select(Function(value, k) value - fitOrigin(k)).ToArray()
            Dim row = DesignRow(observation.A, observation.B, z, width)
            If row.Any(Function(value) Not AncovaInput.Finite(value)) Then
                input.AddIssue("scale", Input.Language.Text("Centering produced a value outside the numeric range. Rescale the covariates."))
                Return
            End If
            For j = 0 To width - 1
                matrix(i, j) = row(j)
            Next
        Next
        Projection = New LinearModelProjection(matrix, input.Rows.Select(Function(r) r.Y).ToArray(), token)
        Try
            CommonFit = Projection.FitPrefix(CommonWidth)
        Catch ex As InvalidOperationException
            input.AddIssue("rank", Input.Language.Text("The common-slope design is rank deficient. Check for confounded factors or dependent covariates."))
            Return
        End Try
        If width > CommonWidth Then
            Try
                VaryingFit = Projection.FitPrefix(width)
            Catch ex As InvalidOperationException
                SlopeUnavailable = Input.Language.Text("The larger model is rank deficient. Check for dependent covariates and variation within groups.")
            End Try
        End If
        Fit = If(options.Heterogeneous, VaryingFit, CommonFit)
        If Fit Is Nothing Then
            input.AddIssue("slope-rank", SlopeUnavailable)
            Return
        End If
        If Not AncovaInput.Finite(Fit.SSE) OrElse Not AncovaInput.Finite(Fit.TotalSS) Then
            input.AddIssue("response-scale", Input.Language.Text("Response sums of squares exceed the numeric range. Rescale the response."))
            Return
        End If
        If Not Fit.HasErrorVariance Then input.AddIssue("variance", Input.Language.Text("Residual variance is zero or unresolved at working precision. Inferential statistics are unavailable."), True)
        If Fit.RelativeDiagonal < 0.00000001 Then input.AddIssue("precision", Input.Language.Text("The design is close to rank deficiency. Check the numerical stability of the results."), True)
    End Sub

    Friend ReadOnly Property Formula As String
        Get
            Return Input.ColumnNames(Options.Response) & " ~ 1 + " & String.Join(" + ", SelectedTerms.Select(Function(t) t.Caption))
        End Get
    End Property

    Private Sub AddTerm(factors As Integer, x As Integer)
        Dim a = (factors And 1) <> 0, b = (factors And 2) <> 0
        Dim count = If(a, Input.A.Count - 1, 1) * If(b, Input.B.Count - 1, 1)
        Dim labels As New List(Of String)
        If a Then labels.Add(Input.ColumnNames(Options.FactorA))
        If b Then labels.Add(Input.ColumnNames(Options.FactorB))
        If x >= 0 Then labels.Add(Input.Language.Text("centered ") & Input.ColumnNames(Options.Covariates(x)))
        Terms.Add(New AncovaTerm(factors, x, String.Join(" × ", labels), width, count))
        width += count
    End Sub

    Friend Function Grid(a As Integer, b As Integer) As Double()
        Return DesignRow(a, b, referenceOffset, Fit.Rank)
    End Function

    Friend Function GridAt(a As Integer, b As Integer, covariate As Integer, value As Double) As Double()
        Dim z = DirectCast(referenceOffset.Clone(), Double())
        z(covariate) = value - fitOrigin(covariate)
        Return DesignRow(a, b, z, Fit.Rank)
    End Function

    Friend Function Slope(a As Integer, b As Integer, covariate As Integer, Optional scale As Double = 1) As Double()
        Return DesignRow(a, b, Nothing, Fit.Rank, covariate, scale)
    End Function

    Private Function DesignRow(a As Integer, b As Integer, z As Double(), columns As Integer,
                               Optional derivative As Integer = -1, Optional scale As Double = 1) As Double()
        Dim values(columns - 1) As Double
        If derivative < 0 Then values(0) = 1
        For Each term In Terms
            If term.Columns(0) >= columns Then Exit For
            If derivative >= 0 AndAlso term.Covariate <> derivative Then Continue For
            Dim hasA = (term.Factors And 1) <> 0, hasB = (term.Factors And 2) <> 0
            Dim index = term.Columns(0)
            Dim x = If(derivative >= 0, scale, If(term.Covariate < 0, 1.0, z(term.Covariate)))
            For i = 0 To If(hasA, Input.A.Count - 2, 0)
                Dim av = If(Not hasA, 1, If(a = Input.A.Count - 1, -1, If(a = i, 1, 0)))
                For j = 0 To If(hasB, Input.B.Count - 2, 0)
                    Dim bv = If(Not hasB, 1, If(b = Input.B.Count - 1, -1, If(b = j, 1, 0)))
                    values(index) = av * bv * x
                    index += 1
                Next
            Next
        Next
        Return values
    End Function

    Friend Shared Function Difference(left As Double(), right As Double()) As Double()
        Return left.Select(Function(value, i) value - right(i)).ToArray()
    End Function

    Friend Shared Function Unit(width As Integer, index As Integer) As Double()
        Dim row(width - 1) As Double
        row(index) = 1
        Return row
    End Function

    ' A factor coefficient is its fitted coefficient plus the matching slope
    ' coefficients evaluated at the user's adjustment vector.
    Friend Function CoefficientContrast(column As Integer, term As AncovaTerm) As Double()
        Dim row = Unit(Fit.Rank, column)
        If term IsNot Nothing AndAlso term.Covariate >= 0 Then Return row
        Dim factors = If(term Is Nothing, 0, term.Factors)
        Dim offset = If(term Is Nothing, 0, column - term.Columns(0))
        For Each slopeTerm In SelectedTerms
            If slopeTerm.Covariate >= 0 AndAlso slopeTerm.Factors = factors Then
                row(slopeTerm.Columns(offset)) = referenceOffset(slopeTerm.Covariate)
            End If
        Next
        Return row
    End Function

    Friend Function TermSS(term As AncovaTerm) As Double
        Select Case Options.SS
            Case LinearModelSumOfSquares.TypeI
                Dim large = Enumerable.Range(0, term.Columns.Last() + 1).ToArray()
                Return Projection.Increment(Enumerable.Range(0, term.Columns(0)).ToArray(), large,
                    If(large.Length = Fit.Rank, Fit, Nothing))
            Case LinearModelSumOfSquares.TypeII
                Dim large = {0}.Concat(SelectedTerms.Where(Function(t) Not term.IsStrictSubsetOf(t)).
                    SelectMany(Function(t) t.Columns)).ToArray()
                Return Projection.Increment(large.Except(term.Columns).ToArray(), large, If(large.Length = Fit.Rank, Fit, Nothing))
            Case Else
                Return Fit.HypothesisSumOfSquares(term.Columns.Select(Function(col) CoefficientContrast(col, term)).ToArray())
        End Select
    End Function
End Class
