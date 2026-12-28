Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Agreement
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.Matrix

Namespace Multivariate
    '''''' <summary>Immutable centered PCA fit with coefficient loadings and reduced data scores.</summary>
    Public NotInheritable Class PcaFitResult
        Private Const MachineEpsilon As Double = 2.2204460492503131E-16R
        Private ReadOnly _matrix(,) As Double
        Private ReadOnly _eigenvectors(,) As Double
        Private ReadOnly _scores(,) As Double

        Private Sub New(correlation As Boolean, extraction As String, coefficient As Double, rank As Integer,
                        means() As Double, sampleScales() As Double, spectrum() As Double, explained() As Double,
                        cumulative() As Double, matrix(,) As Double, eigenvectors(,) As Double, scores(,) As Double)
            Me.Correlation = correlation
            Me.Extraction = extraction
            Me.ExtractionValue = coefficient
            Me.NumericalRank = rank
            Me.Means = Array.AsReadOnly(means)
            Me.SampleScales = Array.AsReadOnly(sampleScales)
            Me.Eigenvalues = Array.AsReadOnly(spectrum)
            Me.ExplainedPercent = Array.AsReadOnly(explained)
            Me.CumulativePercent = Array.AsReadOnly(cumulative)
            _matrix = matrix
            _eigenvectors = eigenvectors
            _scores = scores
        End Sub

        Public ReadOnly Property Correlation As Boolean
        Public ReadOnly Property Extraction As String
        Public ReadOnly Property ExtractionValue As Double
        Public ReadOnly Property NumericalRank As Integer
        Public ReadOnly Property Means As IReadOnlyList(Of Double)
        Public ReadOnly Property SampleScales As IReadOnlyList(Of Double)
        Public ReadOnly Property Eigenvalues As IReadOnlyList(Of Double)
        Public ReadOnly Property ExplainedPercent As IReadOnlyList(Of Double)
        Public ReadOnly Property CumulativePercent As IReadOnlyList(Of Double)
        Public ReadOnly Property RetainedCount As Integer
            Get
                Return _scores.GetLength(1)
            End Get
        End Property
        Public ReadOnly Property ObservationCount As Integer
            Get
                Return _scores.GetLength(0)
            End Get
        End Property
        Public ReadOnly Property VariableCount As Integer
            Get
                Return Means.Count
            End Get
        End Property

        Public Function MatrixEntry(variable As Integer, otherVariable As Integer) As Double
            Return _matrix(variable, otherVariable)
        End Function

        Public Function Coefficient(variable As Integer, component As Integer) As Double
            Return _eigenvectors(variable, component)
        End Function

        Public Function Score(observation As Integer, component As Integer) As Double
            Return _scores(observation, component)
        End Function

        '''''' <summary>Missing for constant variables or numerically unresolved components.</summary>
        Public Function VariableComponentCorrelation(variable As Integer, component As Integer) As Double?
            Dim loading = Coefficient(variable, component)
            If component >= NumericalRank OrElse SampleScales(variable) = 0.0R Then Return Nothing
            Dim deviation = Math.Sqrt(Eigenvalues(component))
            Return If(Correlation, loading * deviation, loading * deviation / SampleScales(variable))
        End Function

        Friend Shared Function Compute(data(,) As Double, correlation As Boolean, extraction As String, coefficient As Double,
                                       cancellation As CancellationToken) As PcaFitResult
            Dim unused(,) As Double = Nothing
            Return ComputeWithStandardizedData(data, correlation, extraction, coefficient, cancellation, unused)
        End Function

        ' The Windows Data sheet also needs the standardized observations. Reuse the
        ' finite working buffer, consulting the exact column mask before publication.
        Friend Shared Function ComputeWithStandardizedData(data(,) As Double, correlation As Boolean, extraction As String,
                                                            coefficient As Double, cancellation As CancellationToken,
                                                            ByRef standardizedData(,) As Double) As PcaFitResult
            If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
            Dim count = data.GetLength(0)
            Dim variables = data.GetLength(1)
            If count < 2 OrElse variables < 1 Then Throw New ArgumentException("PCA requires at least two observations and one variable.", NameOf(data))
            If Not DemingPrincipalDirection.Finite(coefficient) OrElse
                Not (extraction = "Eigenvalue" AndAlso coefficient >= 0.0R OrElse
                     extraction = "Fixed" AndAlso coefficient >= 1.0R AndAlso coefficient <= Integer.MaxValue OrElse
                     extraction = "Variance" AndAlso coefficient > 0.0R AndAlso coefficient <= 100.0R) Then
                Throw New ArgumentException("Invalid PCA component selection.", NameOf(coefficient))
            End If

            Dim means(variables - 1) As Double
            Dim scales(variables - 1) As Double
            Dim standardized(count - 1, variables - 1) As Double
            Dim raw(count - 1) As Double
            For variable = 0 To variables - 1
                cancellation.ThrowIfCancellationRequested()
                For row = 0 To count - 1
                    raw(row) = data(row, variable)
                    If Not DemingPrincipalDirection.Finite(raw(row)) Then Throw New ArgumentException("PCA requires finite observations.", NameOf(data))
                Next
                Dim centered = DemingPrincipalDirection.CenteredAxis(raw, True)
                means(variable) = centered.Mean
                Dim normalizedSd = Math.Sqrt(centered.Values.Sum(Function(value) value * value) / (count - 1))
                scales(variable) = centered.Scale * normalizedSd
                If normalizedSd = 0.0R Then
                    If correlation Then Throw New ArgumentException("Correlation PCA requires nonconstant variables.", NameOf(data))
                    Continue For
                End If
                If Not DemingPrincipalDirection.Finite(centered.Mean) OrElse
                   Not DemingPrincipalDirection.Finite(scales(variable)) OrElse scales(variable) = 0.0R Then
                    Throw New ArgumentException("A variable's mean or sample scale is outside the representable range.", NameOf(data))
                End If
                For row = 0 To count - 1
                    standardized(row, variable) = centered.Values(row) / normalizedSd
                Next
            Next

            Dim fitScale = If(correlation, 1.0R, scales.Max())
            If fitScale = 0.0R Then Throw New ArgumentException("Covariance PCA requires positive total variance.", NameOf(data))

            ' The existing SVD accepts a tall or square matrix. Zero padding gives wide data a full
            ' right basis without adding any observations to the sample covariance or the scores.
            Dim working(Math.Max(count, variables) - 1, variables - 1) As Double
            Dim relative = scales.Select(Function(scale) If(correlation, 1.0R, scale / fitScale)).ToArray()
            For row = 0 To count - 1
                cancellation.ThrowIfCancellationRequested()
                For variable = 0 To variables - 1
                    working(row, variable) = standardized(row, variable) * relative(variable)
                Next
            Next
            Dim decomposition = MatrixDecompositionCore.DecomposeSvd(working)
            cancellation.ThrowIfCancellationRequested()
            Dim ordered = MatrixStatisticsCore.SortEigenpairsDescending(decomposition.SingularValues, decomposition.V)
            Dim singularValues = ordered.Item1
            Dim basis = ordered.Item2
            Dim maximum = singularValues(0)
            If maximum <= 0.0R OrElse singularValues.Any(Function(value) value < 0.0R OrElse Not DemingPrincipalDirection.Finite(value)) Then
                Throw New ArgumentException("The PCA spectrum could not be resolved.", NameOf(data))
            End If

            Dim normalizedSpectrum(variables - 1) As Double
            Dim spectrum(variables - 1) As Double
            Dim explained(variables - 1) As Double
            Dim cumulative(variables - 1) As Double
            Dim divisor = Math.Sqrt(count - 1)
            Dim rankTolerance = MachineEpsilon * Math.Max(count, variables) * maximum
            Dim rank = Math.Min(count - 1, singularValues.Count(Function(value) value > rankTolerance))
            For component = 0 To variables - 1
                Dim root = singularValues(component) / divisor
                Dim scaledRoot = root * fitScale
                normalizedSpectrum(component) = root * root
                spectrum(component) = scaledRoot * scaledRoot
                If Not DemingPrincipalDirection.Finite(spectrum(component)) OrElse component < rank AndAlso spectrum(component) = 0.0R Then
                    Throw New ArgumentException("PCA eigenvalues are outside the representable range.", NameOf(data))
                End If
                Dim direction = ArrayUtilities.GetColumn(basis, component)
                Dim minimum = direction.Min()
                Dim max = direction.Max()
                Dim flip = If(Math.Abs(minimum) > Math.Abs(max), minimum < 0.0R, max < 0.0R)
                If Not flip Then Continue For
                For variable = 0 To variables - 1
                    basis(variable, component) = -basis(variable, component)
                Next
            Next
            Dim total = normalizedSpectrum.Sum()
            Dim running As Double = 0.0R
            For component = 0 To variables - 1
                explained(component) = 100.0R * normalizedSpectrum(component) / total
                running += explained(component)
                cumulative(component) = running
            Next

            Dim matrix = MatrixStatisticsCore.SampleCovariance(standardized)
            VerifyBasis(matrix, relative, basis, normalizedSpectrum, count, cancellation)
            If Not correlation Then
                For i = 0 To variables - 1
                    cancellation.ThrowIfCancellationRequested()
                    For j = 0 To variables - 1
                        matrix(i, j) = (matrix(i, j) * Math.Max(scales(i), scales(j))) * Math.Min(scales(i), scales(j))
                        If Not DemingPrincipalDirection.Finite(matrix(i, j)) OrElse
                           i = j AndAlso scales(i) > 0.0R AndAlso matrix(i, j) = 0.0R Then
                            Throw New ArgumentException("The sample covariance matrix is outside the representable range.", NameOf(data))
                        End If
                    Next
                Next
            End If

            Dim retained = PCA.SelectRetention(spectrum, cumulative, extraction, coefficient)
            Dim scores(count - 1, retained - 1) As Double
            For row = 0 To count - 1
                cancellation.ThrowIfCancellationRequested()
                For component = 0 To retained - 1
                    Dim score As Double = 0.0R
                    For variable = 0 To variables - 1
                        score += working(row, variable) * basis(variable, component)
                    Next
                    scores(row, component) = score * fitScale
                    If Not DemingPrincipalDirection.Finite(scores(row, component)) Then
                        Throw New ArgumentException("PCA scores are outside the representable range.", NameOf(data))
                    End If
                Next
            Next
            standardizedData = standardized
            Return New PcaFitResult(correlation, extraction, coefficient, rank, means, scales, spectrum, explained, cumulative, matrix, basis, scores)
        End Function

        Private Shared Sub VerifyBasis(standardizedCovariance(,) As Double, relative() As Double, basis(,) As Double,
                                       spectrum() As Double, observations As Integer, cancellation As CancellationToken)
            Dim variables = relative.Length
            Dim tolerance = 32.0R * MachineEpsilon * Math.Max(observations, variables)
            Dim residualTolerance = tolerance * Math.Max(1.0R, spectrum(0))
            For component = 0 To variables - 1
                cancellation.ThrowIfCancellationRequested()
                For variable = 0 To variables - 1
                    Dim dot As Double = 0.0R
                    Dim product As Double = 0.0R
                    For i = 0 To variables - 1
                        dot += basis(i, component) * basis(i, variable)
                        product += standardizedCovariance(variable, i) * relative(variable) * relative(i) * basis(i, component)
                    Next
                    If Not DemingPrincipalDirection.Finite(dot) OrElse Not DemingPrincipalDirection.Finite(product) OrElse
                        Math.Abs(dot - If(variable = component, 1.0R, 0.0R)) > tolerance OrElse
                        Math.Abs(product - spectrum(component) * basis(variable, component)) > residualTolerance Then
                        Throw New ArgumentException("The PCA decomposition did not provide a verified orthonormal basis.")
                    End If
                Next
            Next
        End Sub
    End Class
End Namespace
