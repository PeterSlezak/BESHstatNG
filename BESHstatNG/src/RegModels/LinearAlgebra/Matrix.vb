Option Explicit On
Imports BESHStatNG.Core.Matrix

Imports System.Numerics
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core.DataManagement

Namespace Matrix


    Public Module Matrix

        Public Class LUdecompOutput
            Public LUdecomp(,) As Double ' LU decomposition matrix
            Public LUindex() As Double 'is an output vector that pRecords the row permutation effected by the partial pivoting
        End Class

        ''' <summary>
        ''' Performs LU decomposition with partial pivoting on a square matrix.
        ''' Produces matrices L and U stored together in a single array, plus a permutation index vector.
        ''' Implements Crout’s algorithm with implicit scaling (Numerical Recipes).
        ''' </summary>
        ''' <param name="mat">
        ''' The input square matrix to be decomposed.  
        ''' The returned LU matrix overwrites this matrix inside the output object.
        ''' </param>
        ''' <param name="d">
        ''' Output parameter.  
        ''' Set to +1 or −1 depending on whether the number of row interchanges is even or odd.
        ''' </param>
        ''' <param name="iErr">
        ''' Output parameter.  
        ''' Returns:
        ''' <list type="bullet">
        '''   <item><description>0 — success</description></item>
        '''   <item><description>2 — singular matrix detected</description></item>
        ''' </list>
        ''' </param>
        ''' <returns>
        ''' An <see cref="LUdecompOutput"/> object containing:
        ''' <list type="bullet">
        '''   <item><description><c>LUdecomp</c> — the combined LU matrix</description></item>
        '''   <item><description><c>LUindex</c> — permutation vector recording pivot row swaps</description></item>
        ''' </list>
        ''' </returns>
        ''' <exception cref="ApplicationException">
        ''' Thrown when the input matrix is not square, or when a singular pivot is encountered.
        ''' </exception>
        ''' <remarks>
        ''' <para>
        ''' This implementation follows the LU decomposition method described in  
        ''' <i>Numerical Recipes</i> (Press et al.). 
        ''' </para>
        ''' 
        ''' <para>
        ''' The algorithm computes:
        ''' </para>
        ''' <code>
        ''' P·A = L·U
        ''' </code>
        ''' <para>
        ''' where P is a permutation matrix constructed from <c>LUindex</c>.
        ''' </para>
        ''' 
        ''' <para>
        ''' Row scaling via <c>VV()</c> improves numerical stability by choosing the pivot based on
        ''' <c>|A(i,j)| × VV(i)</c>.
        ''' </para>
        ''' 
        ''' <para>
        ''' If a diagonal pivot element becomes zero (within machine precision), the routine substitutes a tiny value
        ''' and sets <paramref name="iErr"/> = 2 to indicate that the matrix is effectively singular.
        ''' </para>
        ''' </remarks>
        Function LUdecomp(mat(,) As Double, ByRef d As Double, ByRef Optional iErr As Integer = 0) As LUdecompOutput
            Dim coreResult As MatrixFactorizationCore.LUDecompositionResult = MatrixFactorizationCore.LUDecompose(mat, d, iErr)
            Return New LUdecompOutput With {
                    .LUdecomp = coreResult.Factors,
                    .LUindex = coreResult.PivotIndices
                }
        End Function

        ''' <summary>
        ''' Solves the linear system A·x = b using an LU decomposition previously computed by <see cref="LUdecomp"/>.
        ''' Supports a single right-hand-side vector.
        ''' </summary>
        ''' <param name="LU">
        ''' An <see cref="LUdecompOutput"/> structure containing:
        ''' <list type="bullet">
        '''   <item><description><c>LUdecomp</c> — the combined L and U matrices (Crout form)</description></item>
        '''   <item><description><c>LUindex</c> — the permutation vector resulting from partial pivoting</description></item>
        ''' </list>
        ''' </param>
        ''' <param name="RighthandSideVector">
        ''' The right-hand-side vector b in the equation A·x = b.  
        ''' Must have the same dimension as the LU decomposition.
        ''' </param>
        ''' <returns>
        ''' A 1-dimensional array representing the solution vector x.
        ''' </returns>
        ''' <exception cref="ApplicationException">
        ''' Thrown when the dimensions of <paramref name="RighthandSideVector"/> do not match the LU decomposition.
        ''' </exception>
        ''' <remarks>
        ''' <para>
        ''' This routine follows the method described in <i>Numerical Recipes</i> (Press et al.), performing:
        ''' </para>
        ''' 
        ''' <list type="number">
        '''   <item><description>
        '''     **Forward substitution** on L with permutation:  
        '''     <code>L · pY = P · b</code>
        '''   </description></item>
        ''' 
        '''   <item><description>
        '''     **Backward substitution** on U:  
        '''     <code>U · x = pY</code>
        '''   </description></item>
        ''' </list>
        ''' 
        ''' <para>
        ''' The vector <paramref name="RighthandSideVector"/> is internally reordered using the permutation vector
        ''' from <paramref name="LU"/> before forward substitution.
        ''' </para>
        '''
        ''' <para>
        ''' The input LU matrix must represent a valid LU decomposition with partial pivoting.
        ''' Incorrect LU structures may result in undefined behavior.
        ''' </para>
        ''' </remarks>
        Function LUbacksub(LU As LUdecompOutput, RighthandSideVector() As Double) As Double()
            Dim coreResult As New MatrixFactorizationCore.LUDecompositionResult With {
                     .Factors = LU.LUdecomp,
                     .PivotIndices = LU.LUindex
                }
            Return MatrixFactorizationCore.LUSolve(coreResult, RighthandSideVector)
        End Function


        Public Class SVDoutput
            'Given a matrix a(1:m,1:n), this routine computes its singular value decomposition, A = U * W * V ^t .
            Public U(,) As Double
            Public Wvect() As Double 'The diagonal matrix of singular values W as a vector w(0:n-1).
            Public Wmat(,) As Double 'The diagonal matrix of singular values W as matrix
            Public V(,) As Double
        End Class

        ''' <summary>
        ''' Computes the Singular Value Decomposition (SVD) of a real matrix using the classic
        ''' Golub–Reinsch / Numerical Recipes algorithm.
        ''' </summary>
        ''' <param name="matrix">
        ''' Input matrix <c>A</c> as a 2D <see cref="Double"/> array.
        ''' The array is expected to be indexed from 0 and have bounds <c>(0..m, 0..n)</c>
        ''' (i.e., <c>UBound(mat,1)=m</c> and <c>UBound(mat,2)=n</c>).
        ''' </param>
        ''' <returns>
        ''' An <see cref="SVDoutput"/> instance containing matrices <c>U</c>, <c>V</c>, and the singular values <c>W</c>
        ''' such that <c>A = U · W · Vᵀ</c>.
        ''' <list type="bullet">
        '''   <item><description><see cref="SVDoutput.U"/>: the left singular vectors (stored in the working copy of <paramref name="matrix"/>).</description></item>
        '''   <item><description><see cref="SVDoutput.Wvect"/>: singular values as a vector.</description></item>
        '''   <item><description><see cref="SVDoutput.Wmat"/>: singular values as a diagonal matrix.</description></item>
        '''   <item><description><see cref="SVDoutput.V"/>: the right singular vectors (not transposed).</description></item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' This routine follows the Numerical Recipes implementation: it performs a Householder reduction
        ''' to bidiagonal form, accumulates left/right transformations, and then diagonalizes the bidiagonal
        ''' matrix via QR iterations.
        ''' </para>
        ''' <para>
        ''' The singular values are returned in <see cref="SVDoutput.Wvect"/> and the diagonal matrix form in
        ''' <see cref="SVDoutput.Wmat"/>. The returned <see cref="SVDoutput.V"/> is <c>V</c> (not <c>Vᵀ</c>).
        ''' </para>
        ''' <para>
        ''' Convergence: the diagonalization phase performs up to 30 QR iterations per singular value; if it
        ''' does not converge within that limit, an exception is thrown.
        ''' </para>
        ''' <para>
        ''' Note on dimensions: this implementation sizes arrays using <c>UBound</c> and assumes 0-based bounds.
        ''' If you pass arrays with non-zero lower bounds, results may be incorrect unless the code is adapted
        ''' to use <c>GetLowerBound</c>/<c>GetUpperBound</c> everywhere.
        ''' </para>
        ''' </remarks>
        ''' <exception cref="ArgumentNullException">
        ''' Thrown if <paramref name="matrix"/> is <c>Nothing</c>.
        ''' </exception>
        ''' <exception cref="ApplicationException">
        ''' Thrown when the QR iteration fails to converge (message: <c>"SVD: No convergence!"</c>).
        ''' </exception>
        Function SVD_decomp(ByVal matrix(,) As Double) As SVDoutput
            Dim coreResult As MatrixDecompositionCore.SvdResult = MatrixDecompositionCore.DecomposeSvd(matrix)
            Return New SVDoutput With {
                    .U = coreResult.U,
                    .Wvect = coreResult.SingularValues,
                    .Wmat = coreResult.SingularValueMatrix,
                    .V = coreResult.V
                }
        End Function


        ''' <summary>
        ''' Creates a square diagonal matrix from a 1-dimensional vector.
        ''' </summary>
        ''' <param name="v">
        ''' A 1-dimensional array whose elements will populate the diagonal of the resulting matrix.
        ''' </param>
        ''' <returns>
        ''' A 2-dimensional square matrix of size (n × n), where n = UBound(v) + 1, containing:
        ''' <code>
        ''' result(i, j) = v(i)   if i = j  
        ''' result(i, j) = 0      otherwise
        ''' </code>
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' Off-diagonal elements are initialized to zero by the <c>ReDim</c> statement.
        ''' </para>
        ''' 
        ''' <para>
        ''' Example:
        ''' </para>
        ''' <code>
        ''' v = {3, 4, 5}
        ''' DiagMatFromVector(v) →
        '''     {{3, 0, 0},
        '''      {0, 4, 0},
        '''      {0, 0, 5}}
        ''' </code>
        ''' </remarks>
        Function DiagMatFromVector(v() As Double) As Double(,)
            Dim out(v.GetUpperBound(0), v.GetUpperBound(0)) As Double
            For i = 0 To v.GetUpperBound(0)
                out(i, i) = v(i)
            Next
            Return out
        End Function

        ''' <summary>
        ''' Computes √(x² + pY²) in a way that avoids destructive overflow or underflow.
        ''' </summary>
        ''' <param name="x">
        ''' The first value.
        ''' </param>
        ''' <param name="y">
        ''' The second value.
        ''' </param>
        ''' <returns>
        ''' The value √(x² + pY²), computed using a numerically stable method.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' This function implements the classic “Pythagorean addition” used in
        ''' numerical linear algebra routines (e.g., singular value decomposition).
        ''' </para>
        ''' 
        ''' <para>
        ''' Instead of computing:
        ''' </para>
        ''' <code>
        ''' Math.Sqrt(x*x + pY*pY)
        ''' </code>
        ''' <para>
        ''' which may overflow when x or pY is large (or underflow when very small),
        ''' this routine rescales the computation using:
        ''' </para>
        ''' 
        ''' <code>
        ''' max(a,b) * sqrt(1 + (min(a,b)/max(a,b))²)
        ''' </code>
        ''' 
        ''' <para>
        ''' ensuring numerical safety and stability.
        ''' </para>
        '''
        ''' <para>
        ''' This function is used by SVD decomposition routines where stable hypotenuse
        ''' calculations are essential.
        ''' </para>
        ''' </remarks>
        Function Pythag(x As Double, y As Double) As Double
            Dim absa As Double = Math.Abs(x)
            Dim absb As Double = Math.Abs(y)
            If absa > absb Then
                Return absa * Math.Sqrt(1.0 + (absb / absa) ^ 2)
            Else
                If absb = 0.0 Then
                    Return 0.0
                Else
                    Return absb * Math.Sqrt(1.0 + (absa / absb) ^ 2)
                End If
            End If
        End Function

        ''' <summary>
        ''' Extracts a single row from a 2-dimensional matrix and returns it as a 1-dimensional vector.
        ''' </summary>
        ''' <param name="mat">
        ''' A 2-dimensional array from which a row will be extracted.
        ''' </param>
        ''' <param name="row">
        ''' The zero-based index of the row to extract.  
        ''' Must satisfy <c>0 ≤ row ≤ UBound(mat, 1)</c>.
        ''' </param>
        ''' <returns>
        ''' A 1-dimensional array containing all elements from <paramref name="row"/> of <paramref name="mat"/>.
        ''' </returns>
        ''' <exception cref="IndexOutOfRangeException">
        ''' Thrown when <paramref name="row"/> is outside the valid row index range.
        ''' </exception>
        ''' <remarks>
        ''' <para>
        ''' If <paramref name="mat"/> has dimensions (n × m), the returned vector has length m.
        ''' </para>
        ''' 
        ''' <para>
        ''' Example:
        ''' </para>
        ''' <code>
        ''' mat = {{1,2,3}, {4,5,6}}
        ''' rowFromArray(mat, 1) → {4,5,6}
        ''' </code>
        ''' </remarks>
        Public Function rowFromArray(mat(,) As Double, row As Integer) As Double()
            Dim out(mat.GetUpperBound(1)) As Double
            For i = 0 To mat.GetUpperBound(1)
                out(i) = mat(row, i)
            Next
            Return out
        End Function

        ''' <summary>
        ''' Extracts a single row from a 2-dimensional matrix and returns it as a 2-dimensional
        ''' column vector (m × 1).
        ''' </summary>
        ''' <param name="mat">
        ''' A 2-dimensional array from which the row will be extracted.
        ''' </param>
        ''' <param name="row">
        ''' The zero-based index of the row to extract.  
        ''' Must satisfy <c>0 ≤ row ≤ UBound(mat, 1)</c>.
        ''' </param>
        ''' <param name="bOutput2D">
        ''' Ignored parameter; present only to distinguish this overload.  
        ''' The output is always a 2D column vector.
        ''' </param>
        ''' <returns>
        ''' A 2-dimensional array of size (m × 1), where m = number of columns in <paramref name="mat"/>,
        ''' containing the elements of the selected row as a vertical column.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' If the input matrix has dimensions (n × m), the returned array has dimensions (m × 1):
        ''' </para>
        ''' 
        ''' <code>
        ''' result(i, 0) = mat(row, i)
        ''' </code>
        ''' 
        ''' <para>
        ''' This form is useful when multiplying a row vector as a column (e.g., in regression or matrix algebra routines).
        ''' </para>
        ''' 
        ''' <para>
        ''' Example:
        ''' </para>
        ''' <code>
        ''' mat = {{1,2,3}, {4,5,6}}
        ''' rowFromArray(mat, 1, True) →
        '''     {{4},
        '''      {5},
        '''      {6}}
        ''' </code>
        ''' </remarks>
        Function rowFromArray(mat(,) As Double, row As Integer, bOutput2D As Boolean) As Double(,)
            Dim out(,) As Double
            ReDim out(mat.GetUpperBound(1), 0)
            For i As Integer = 0 To mat.GetUpperBound(1)
                out(i, 0) = mat(row, i)
            Next
            Return out
        End Function

        Public Function CloneMatrix(Of T)(mat(,) As T) As T(,)
            If mat Is Nothing Then Return Nothing
            Return CType(mat.Clone(), T(,))
        End Function

        ''' <summary>
        ''' Stores the result of a QR decomposition.
        ''' </summary>
        ''' <remarks>
        ''' For an input matrix A of size m x n with m >= n:
        ''' <list type="bullet">
        ''' <item><description><c>Q</c> is the thin/economy orthogonal factor of size m x n.</description></item>
        ''' <item><description><c>R</c> is the upper-triangular factor of size n x n.</description></item>
        ''' </list>
        ''' For square inputs, Q and R are both n x n.
        ''' </remarks>
        Public Class QRout
            'QR decomposition output
            Public R(,) As Double
            Public Q(,) As Double
        End Class

        ''' <summary>
        ''' Solves a linear system or least-squares problem from a QR decomposition.
        ''' </summary>
        ''' <param name="qr">
        ''' QR decomposition returned by <see cref="QRdecomp(Double(,), Double)"/>.
        ''' </param>
        ''' <param name="b">
        ''' Right-hand-side matrix of size m x k for a system based on A of size m x n.
        ''' </param>
        ''' <returns>
        ''' Solution matrix x of size n x k.
        ''' </returns>
        ''' <remarks>
        ''' This routine supports:
        ''' <list type="bullet">
        ''' <item>
        ''' <description>
        ''' square full-rank systems, where A is n x n and the solution is exact;
        ''' </description>
        ''' </item>
        ''' <item>
        ''' <description>
        ''' tall full-column-rank systems, where A is m x n with m >= n, producing the
        ''' ordinary least-squares solution that minimizes ||A*x - b||_2.
        ''' </description>
        ''' </item>
        ''' </list>
        ''' 
        ''' It solves:
        ''' <code>
        ''' x = R^(-1) * Q^T * b
        ''' </code>
        ''' </remarks>
        Function QRsolve(qr As QRout, b(,) As Double) As Double(,)
            Dim coreQr As New MatrixDecompositionCore.QrResult With {
                 .Q = qr.Q,
                 .R = qr.R
                }
            Return MatrixDecompositionCore.SolveQr(coreQr, b)
        End Function

        ''' <summary>
        ''' Computes a Householder QR decomposition for a real matrix with rows >= columns.
        ''' </summary>
        ''' <param name="mat">
        ''' Input matrix A of size m x n, with m >= n.
        ''' </param>
        ''' <param name="prec">
        ''' Small positive threshold used to treat a reflector norm or denominator as numerically zero.
        ''' </param>
        ''' <returns>
        ''' A <see cref="QRout"/> object containing:
        ''' <list type="bullet">
        ''' <item>
        ''' <description>
        ''' <c>Q</c>: the thin/economy orthogonal factor of size m x n.
        ''' For square input matrices, Q is n x n.
        ''' </description>
        ''' </item>
        ''' <item>
        ''' <description>
        ''' <c>R</c>: the upper-triangular factor of size n x n.
        ''' </description>
        ''' </item>
        ''' </list>
        ''' The decomposition satisfies:
        ''' <code>
        ''' A = Q * R
        ''' </code>
        ''' with Q having orthonormal columns.
        ''' </returns>
        ''' <remarks>
        ''' This routine supports both:
        ''' <list type="bullet">
        ''' <item><description>square matrices (n x n)</description></item>
        ''' <item><description>tall matrices (m x n, with m > n)</description></item>
        ''' </list>
        ''' It does not support wide matrices with fewer rows than columns.
        ''' 
        ''' For tall matrices, the returned Q is the thin/economy Q, not the full m x m orthogonal matrix.
        ''' This is the preferred form for least-squares problems and for QR-preconditioning in SVD-based solvers.
        ''' </remarks>
        ''' <exception cref="System.ArgumentNullException">
        ''' Thrown when <paramref name="mat"/> is Nothing.
        ''' </exception>
        ''' <exception cref="System.ArgumentException">
        ''' Thrown when the input matrix is empty or has fewer rows than columns.
        ''' </exception>
        Function QRdecomp(mat(,) As Double, Optional prec As Double = 0.000000000001) As QRout
            Dim coreResult As MatrixDecompositionCore.QrResult = MatrixDecompositionCore.DecomposeQr(mat, prec)
            Return New QRout With {
                    .Q = coreResult.Q,
                    .R = coreResult.R
                }
        End Function

        ''' <summary>
        ''' Converts a two-dimensional array into a string representation similar to Python's print format.
        ''' </summary>
        ''' <typeparam name="T">
        ''' The element type of the array (e.g., Double, Integer, String, Object).
        ''' </typeparam>
        ''' <param name="ar">
        ''' A two-dimensional array of type <typeparamref name="T"/> to be converted.
        ''' </param>
        ''' <returns>
        ''' A string representation of the array, with rows enclosed in brackets and separated by semicolons.
        ''' </returns>
        ''' <remarks>
        ''' - Each row is printed as <c>[value1, value2, ...]</c>.  
        ''' - Rows are separated by <c>; </c>.  
        ''' - The entire array is enclosed in outer brackets <c>[ ... ]</c>.  
        ''' - Useful for debugging and quick visualization of array contents.  
        ''' </remarks>
        ''' <example>
        ''' ' Example: print a 2D array of doubles
        ''' Dim mat(,) As Double = {
        '''     {1.1, 2.2, 3.3},
        '''     {4.4, 5.5, 6.6}
        ''' }
        ''' Dim s As String = array2str(Of Double)(mat)
        ''' ' Output: [[1.1, 2.2, 3.3]; [4.4, 5.5, 6.6]]
        ''' Console.WriteLine(s)
        ''' </example>
        Public Function array2str(Of T)(ByVal ar(,) As T) As String
            Dim str As String = "["
            For i = 0 To ar.GetUpperBound(0)
                str &= "["
                For j = 0 To ar.GetUpperBound(1)
                    If j < ar.GetUpperBound(1) Then
                        If ar(i, j) Is Nothing Then
                            str &= "<nothing>, "
                        Else
                            str &= ar(i, j).ToString() & ", "
                        End If

                    Else
                        If ar(i, j) Is Nothing Then
                            str &= "<nothing>"
                        Else
                            str &= ar(i, j).ToString()
                        End If

                    End If
                Next
                str &= "]"
                If i < ar.GetUpperBound(0) Then str &= "; "
            Next i
            str &= "]"
            Return str
        End Function


        ''' <summary>
        ''' Converts a one-dimensional array into a string representation similar to Python's print format.
        ''' </summary>
        ''' <typeparam name="T">
        ''' The element type of the array (e.g., Double, Integer, String, Object).
        ''' </typeparam>
        ''' <param name="ar">
        ''' A one-dimensional array of type <typeparamref name="T"/> to be converted.
        ''' </param>
        ''' <returns>
        ''' A string representation of the array, with elements separated by commas and enclosed in brackets.
        ''' </returns>
        ''' <remarks>
        ''' - Each element is converted using <c>.ToString()</c>.  
        ''' - The output format is <c>[value1, value2, ...]</c>.  
        ''' - Useful for debugging and quick visualization of array contents.  
        ''' </remarks>
        ''' <example>
        ''' ' Example: print a 1D array of integers
        ''' Dim arr() As Integer = {10, 20, 30, 40}
        ''' Dim s As String = array2str(Of Integer)(arr)
        ''' ' Output: [10, 20, 30, 40]
        ''' Console.WriteLine(s)
        ''' </example>
        Public Function array2str(Of T)(ByVal ar() As T) As String
            Dim str As String = "["
            For i = 0 To ar.GetUpperBound(0)
                If i < ar.GetUpperBound(0) Then
                    str &= ar(i).ToString() & ", "
                Else
                    str &= ar(i).ToString()
                End If
            Next
            str &= "]"
            Return str
        End Function

        ''' <summary>
        ''' Computes the eigenvalues and eigenvectors of a real symmetric
        ''' positive‑definite matrix using the JK Method (Kaiser, 1972).
        ''' </summary>
        ''' <param name="m">
        ''' A real symmetric positive‑definite square matrix of size (p+1)×(p+1).
        ''' Passed <c>ByRef</c>, although the algorithm operates on an internal copy.
        ''' </param>
        ''' <param name="maxiter">
        ''' Maximum number of JK orthogonalization iterations (default = 20).
        ''' If convergence is not reached, the best approximation is returned.
        ''' </param>
        ''' <param name="eps">
        ''' Convergence tolerance for detecting when all column pairs are sufficiently
        ''' orthogonalized (default = 1e‑10).
        ''' </param>
        ''' <returns>
        ''' A tuple containing:
        ''' <list type="bullet">
        '''   <item>
        '''     <description>
        '''     <b>Item1 — Double()</b>:  
        '''     A length‑(p+1) vector of eigenvalues λ₀ … λₚ, where each eigenvalue is
        '''     the Euclidean norm of the corresponding orthogonalized column.
        '''     </description>
        '''   </item>
        '''   <item>
        '''     <description>
        '''     <b>Item2 — Double(,)</b>:  
        '''     A (p+1)×(p+1) matrix of normalized eigenvectors.  
        '''     Column <c>j</c> contains the eigenvector associated with eigenvalue λⱼ.
        '''     </description>
        '''   </item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' This routine implements the iterative “JK Method” described in:
        ''' Kaiser, H. F. (1972). "The JK Method: A procedure for finding the eigenvalues
        ''' of a real symmetric matrix." The Computer Journal, 15, 271–273.
        ''' </para>
        ''' 
        ''' <h4>Algorithm Summary</h4>
        ''' <para>
        ''' The JK method iteratively orthogonalizes all column pairs (j, k) using
        ''' Givens‑type plane rotations. For each pair:
        ''' </para>
        ''' <list type="bullet">
        '''   <item><description><c>Num = 2 Σ a(i,j)·a(i,k)</c> — rotation numerator</description></item>
        '''   <item><description><c>Den = Σ (a(i,j)+a(i,k))·(a(i,j)-a(i,k))</c> — rotation denominator</description></item>
        ''' </list>
        ''' <para>
        ''' Rotation parameters (Cos₂, Sin₂) are computed from these quantities and
        ''' applied to columns j and k. After convergence, eigenvalues are computed as
        ''' column norms and eigenvectors are normalized accordingly.
        ''' </para>
        ''' 
        ''' <h4>Convergence</h4>
        ''' <para>
        ''' Convergence is assessed using the maximum absolute rotation numerator:
        ''' </para>
        ''' <code>
        ''' maxAbsNum = max over all (j,k) of |Num(j,k)|
        ''' </code>
        ''' <para>
        ''' The algorithm terminates early when:
        ''' </para>
        ''' <code>
        ''' maxAbsNum &lt; eps  AND  Iter &gt; 1
        ''' </code>
        ''' <para>
        ''' This criterion directly measures the remaining off‑diagonal interaction
        ''' between columns, ensuring that all column pairs are nearly orthogonal.
        ''' </para>
        ''' 
        ''' <h4>Mathematical Appendix: Why This Convergence Rule Is Superior</h4>
        ''' <para>
        ''' The JK method seeks to make all columns mutually orthogonal. For each pair
        ''' of columns j and k, the numerator:
        ''' </para>
        ''' <code>
        ''' Num(j,k) = 2 Σ a(i,j)·a(i,k)
        ''' </code>
        ''' <para>
        ''' is proportional to their inner product. Thus:
        ''' </para>
        ''' <code>
        ''' Num(j,k) = 0  ⇔  columns j and k are orthogonal.
        ''' </code>
        ''' <para>
        ''' Monitoring <c>maxAbsNum</c> therefore measures exactly what the algorithm
        ''' attempts to eliminate: residual column‑to‑column coupling. When all
        ''' |Num(j,k)| values are below <c>eps</c>, every column pair is nearly
        ''' orthogonal, and the matrix is effectively diagonalized.
        ''' </para>
        ''' 
        ''' <para>
        ''' The previous convergence rule used the change in the Frobenius norm
        ''' <c>SumSq(a)</c>, but this norm is theoretically invariant under the
        ''' orthogonal rotations applied by the JK method. Its changes were dominated
        ''' by floating‑point noise and did not reliably indicate whether the columns
        ''' had become orthogonal. In contrast, <c>maxAbsNum</c> provides a direct,
        ''' interpretable, and numerically stable measure of convergence.
        ''' </para>
        ''' 
        ''' <h4>Requirements</h4>
        ''' <list type="bullet">
        '''   <item><description>The input matrix must be real, symmetric, and positive‑definite.</description></item>
        '''   <item><description>Non‑symmetric matrices may yield inaccurate eigenpairs or fail to converge.</description></item>
        ''' </list>
        ''' 
        ''' <h4>Output Layout</h4>
        ''' <code>
        ''' Dim (eigvals, eigvecs) = EIGEN_JK(A)
        ''' eigvals(j)      = eigenvalue_j
        ''' eigvecs(i, j)   = eigenvector_j(i)
        ''' </code>
        ''' 
        ''' <h4>Example</h4>
        ''' <code>
        ''' Dim A(1,1) As Double
        ''' A(0,0) = 2 : A(0,1) = 1
        ''' A(1,0) = 1 : A(1,1) = 2
        ''' 
        ''' Dim result = EIGEN_JK(A)
        ''' Dim eigenvalues = result.Item1
        ''' Dim eigenvectors = result.Item2
        ''' </code>
        ''' </remarks>
        Function EIGEN_JK(ByVal m(,) As Double, Optional maxiter As Integer = 20, Optional eps As Double = 0.0000000001) As (Double(), Double(,))
            Dim result As MatrixStatisticsCore.EigenResult = MatrixStatisticsCore.EigenJk(m, maxiter, eps)
            Return (result.Eigenvalues, result.Eigenvectors)
        End Function

    End Module

End Namespace
