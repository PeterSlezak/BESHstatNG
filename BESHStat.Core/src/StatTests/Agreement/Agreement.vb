Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core.AppInfrastructure


Namespace Agreement

    Public Module Agreement

        Private Function IsFiniteAgreementValue(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function

        Private Function AgreementReportNumber(value As Double) As Object
            Return If(IsFiniteAgreementValue(value), CObj(value), "Unavailable for this design")
        End Function

        Private Function AgreementReportInterval(result As ConfidenceIntervalResult) As String
            If Double.IsNaN(result.LowerLimit) OrElse Double.IsNaN(result.UpperLimit) OrElse
                result.LowerLimit > result.UpperLimit Then Return "Unavailable for this confidence interval and design"
            If Double.IsNegativeInfinity(result.LowerLimit) AndAlso Double.IsPositiveInfinity(result.UpperLimit) Then Return "Unbounded at both ends"
            If Double.IsNegativeInfinity(result.LowerLimit) Then Return $"Unbounded below to {result.UpperLimit:G7}"
            If Double.IsPositiveInfinity(result.UpperLimit) Then Return $"{result.LowerLimit:G7} to unbounded above"
            If Not IsFiniteAgreementValue(result.LowerLimit) OrElse Not IsFiniteAgreementValue(result.UpperLimit) Then Return "Unavailable for this confidence interval and design"
            Return FormatAgreementLimitPair(result)
        End Function

        Friend Function FormatAgreementLimitPair(result As ConfidenceIntervalResult) As String
            If NeedsDoubleLimitText(result.LowerLimit) OrElse NeedsDoubleLimitText(result.UpperLimit) Then
                Return $"{result.LowerLimit:G7} to {result.UpperLimit:G7}"
            End If
            Return result.strConfidenceInterval(CIformat.LL_to_UL)
        End Function

        Private Function NeedsDoubleLimitText(value As Double) As Boolean
            Const smallestNormalSingle As Double = 1.1754943508222875E-38R
            Dim magnitude = Math.Abs(value)
            Return magnitude > Single.MaxValue OrElse (magnitude > 0.0R AndAlso magnitude < smallestNormalSingle)
        End Function

        ''' <summary>
        ''' Passing–Bablok regression with asymptotic confidence intervals for slope and intercept.
        ''' </summary>
        ''' <remarks>
        ''' <para>
        ''' Passing–Bablok regression is designed for <b>method comparison</b> (agreement) problems where <c>x</c> and <c>y</c>
        ''' are two measurement procedures applied to the same samples, and both are subject to random measurement error.
        ''' </para>
        '''
        ''' <para>
        ''' The estimated relationship is:
        ''' </para>
        ''' <para>
        ''' <c>y = a + b x</c>
        ''' </para>
        '''
        ''' <h3>Estimator definition (slope and intercept)</h3>
        ''' <para>
        ''' For all pairs <c>i &lt; j</c>, define the pairwise slopes:
        ''' </para>
        ''' <para>
        ''' <c>sᵢⱼ = (yᵢ − yⱼ) / (xᵢ − xⱼ)</c>.
        ''' </para>
        '''
        ''' <para>
        ''' This implementation follows the common Passing–Bablok construction:
        ''' </para>
        ''' <list type="bullet">
        '''   <item>
        '''     <description>
        '''       Pairs with identical points (<c>xᵢ=xⱼ</c> and <c>yᵢ=yⱼ</c>) are ignored.
        '''     </description>
        '''   </item>
        '''   <item>
        '''     <description>
        '''       Pairs with <c>xᵢ=xⱼ</c> but <c>yᵢ≠yⱼ</c> contribute one vertical slope of <c>+∞</c> irrespective of row order.
        '''     </description>
        '''   </item>
        '''   <item>
        '''     <description>
        '''       Pairwise slopes exactly equal to <c>−1</c> are excluded (as in the classic Passing–Bablok algorithmic form).
        '''     </description>
        '''   </item>
        ''' </list>
        '''
        ''' <para>
        ''' Let <c>S</c> be the sorted list of all retained slopes and let <c>N</c> be its length. Let
        ''' <c>K</c> be the number of slopes with <c>s &lt; −1</c>. The slope estimate <c>b</c> is computed as a
        ''' <b>shifted median</b>:
        ''' </para>
        ''' <list type="bullet">
        '''   <item>
        '''     <description>
        '''       If <c>N</c> is odd: <c>b = S[((N+1)/2) + K]</c> (1-based indexing; shifted by <c>K</c>).
        '''     </description>
        '''   </item>
        '''   <item>
        '''     <description>
        '''       If <c>N</c> is even: <c>b = ( S[(N/2)+K] + S[(N/2)+K+1] ) / 2</c> (1-based indexing).
        '''     </description>
        '''   </item>
        ''' </list>
        '''
        ''' <para>
        ''' After estimating <c>b</c>, the intercept is:
        ''' </para>
        ''' <para>
        ''' <c>a = median( yᵢ − b xᵢ )</c>.
        ''' </para>
        '''
        ''' <h3>Asymptotic confidence intervals</h3>
        ''' <para>
        ''' The CI construction implemented here is the rank-based asymptotic approach traditionally associated with Passing–Bablok.
        ''' Let <c>z = Φ⁻¹(1 − α/2)</c> be the standard normal quantile (computed by <c>NormSInv</c>), and define:
        ''' </para>
        ''' <para>
        ''' <c>σ = sqrt( n(n−1)(2n+5) / 18 )</c>,
        ''' </para>
        ''' <para>
        ''' where <c>n</c> is the number of observations (not the number of slopes).
        ''' Then <c>Cγ = z·σ</c>.
        ''' </para>
        '''
        ''' <para>
        ''' Let <c>M1 = round( (N − Cγ) / 2 )</c> and <c>M2 = N − M1 + 1</c>.
        ''' (This code uses banker's rounding: <c>MidpointRounding.ToEven</c>, matching NumPy's default <c>round</c> behavior.)
        ''' The slope CI is taken from the ordered slopes:
        ''' </para>
        ''' <para>
        ''' <c>b_L = S[M1 + K]</c>, <c>b_U = S[M2 + K]</c> (conceptually 1-based; see code for 0-based index adjustment).
        ''' </para>
        '''
        ''' <para>
        ''' Where X has one sign, the median residual is monotone and can be evaluated at the slope endpoints.
        ''' </para>
        ''' <para>
        ''' For nonnegative X, the upper slope gives the lower intercept limit. For nonpositive X the order is reversed.
        ''' Mixed-sign X requires a separate confidence construction, so nondegenerate limits are unavailable.
        ''' </para>
        '''
        ''' <h3>Interpretation in method comparison</h3>
        ''' <para>
        ''' In typical method-comparison interpretation:
        ''' </para>
        ''' <list type="bullet">
        '''   <item><description>If <c>0</c> lies in the CI for <c>a</c>, there is no evidence of a constant (systematic) bias.</description></item>
        '''   <item><description>If <c>1</c> lies in the CI for <c>b</c>, there is no evidence of a proportional bias.</description></item>
        ''' </list>
        '''
        ''' <h3>References</h3>
        ''' <list type="bullet">
        '''   <item><description>Passing &amp; Bablok (1983), Part I (definition, estimation, CI concept).</description></item>
        '''   <item><description>Passing &amp; Bablok (1984), Part II (properties and comparisons; sample-size considerations).</description></item>
        '''   <item><description>Bilić-Zulle (2011) (practical guide and interpretation).</description></item>
        '''   <item><description>CLSI EP09-A3 (2013) (method-comparison practice guidance; interpretation context).</description></item>
        ''' </list>
        ''' </remarks>
        Public Class PassinbBablok

            ''' <summary>
            ''' X measurements (method/procedure 1).
            ''' </summary>
            ''' <remarks>
            ''' Must have the same length as <see cref="y"/>. Both variables are treated as measured with error.
            ''' </remarks>
            Private x As Double()

            ''' <summary>
            ''' Y measurements (method/procedure 2).
            ''' </summary>
            ''' <remarks>
            ''' Must have the same length as <see cref="x"/>. Both variables are treated as measured with error.
            ''' </remarks>
            Private y As Double()

            Private groups As Object() = Nothing
            Private pCompletedFit As CompletedFit
            Private pVarX As String
            Private pVarY As String
            Private pVarGrp As String = String.Empty

            ''' <summary>
            ''' Two-sided significance level used to construct the reported confidence intervals.
            ''' </summary>
            ''' <remarks>
            ''' The reported interval level is <c>100 × (1 − alpha)%</c>.
            ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
            ''' </remarks>
            Public alpha As Double = 0.05

            ''' <summary>
            ''' Initializes a Passing–Bablok regression instance using paired measurement vectors.
            ''' </summary>
            ''' <param name="dataX">X measurement vector (method 1).</param>
            ''' <param name="dataY">Y measurement vector (method 2).</param>
            ''' <exception cref="ArgumentNullException">Thrown if <paramref name="dataX"/> or <paramref name="dataY"/> is <c>Nothing</c>.</exception>
            ''' <exception cref="ArgumentException">Thrown if lengths differ or fewer than 2 observations are provided.</exception>
            ''' <remarks>
            ''' The constructor validates that <paramref name="dataX"/> and <paramref name="dataY"/> are non-null, same length,
            ''' and contain at least two paired observations.
            ''' </remarks>
            Public Sub New(dataX() As Double, dataY() As Double, varX As String, varY As String,
                           Optional dataGroups As Object() = Nothing, Optional varGrp As String = "")
                Me.x = dataX
                Me.y = dataY
                Me.pVarX = varX
                Me.pVarY = varY
                Me.pVarGrp = varGrp
                Me.groups = dataGroups
                Me.ValidateXY(x, y)
                If dataGroups IsNot Nothing Then
                    If groups.Length <> x.Length Then Throw New ArgumentException("groups must have the same length as x and y.", NameOf(groups))
                End If
            End Sub

            Public Function wrapResults() As List(Of ResultTable)
                Return GetCompletedFit().Tables()
            End Function

            Private Shared Function BuildTables(referenceName As String, testName As String, sampleSize As Integer,
                                                intercept As ConfidenceIntervalResult, slope As ConfidenceIntervalResult,
                                                showGroups As Boolean, groupName As String, groupCount As Integer,
                                                minimumGroupSize As Integer, maximumGroupSize As Integer, meanGroupSize As Double) As List(Of ResultTable)
                Dim out = New List(Of ResultTable)
                Dim t = New ResultTable
                t.SetBody({{"Test method", testName},
                           {"Reference method", referenceName},
                           {"Sample size", sampleSize}})
                t.AddTitle("Method Comparison Regression")
                out.Add(t)


                t = New ResultTable
                t.AddTitle("Passing-Bablok")
                t.SetBody({{AgreementReportNumber(slope.Estimate), AgreementReportInterval(slope), "Proportional differences"},
                           {AgreementReportNumber(intercept.Estimate), AgreementReportInterval(intercept), "Systematic differences"}})
                t.AddHeaderLeftRow({"Slope", "Intercept"})
                t.AddHeaderTopRow({"Estimate", slope.CIlabel, "Meaning"})
                If showGroups Then t.AddFootnote($"Group var = {groupName}")
                out.Add(t)

                If showGroups Then
                    t = New ResultTable
                    t.AddTitle("Groups Information")
                    t.SetBody({{"Number of Groups", groupCount},
                               {"Min Group Size", minimumGroupSize},
                               {"Max Group Size", maximumGroupSize},
                               {"Mean Group Size", meanGroupSize}})
                    out.Add(t)
                End If

                Return out
            End Function

            ''' <summary>
            ''' Computes Passing–Bablok point estimates and asymptotic confidence intervals for intercept and slope.
            ''' </summary>
            ''' <returns>
            ''' A tuple <c>(InterceptCI, SlopeCI)</c> where:
            ''' <list type="bullet">
            '''   <item><description><c>InterceptCI</c> contains <c>a</c>, <c>a_L</c>, <c>a_U</c></description></item>
            '''   <item><description><c>SlopeCI</c> contains <c>b</c>, <c>b_L</c>, <c>b_U</c></description></item>
            ''' </list>
            ''' </returns>
            ''' <exception cref="InvalidOperationException">Thrown if no valid pairwise slopes can be computed.</exception>
            ''' <remarks>
            ''' <para>
            ''' This is the ungrouped Passing–Bablok procedure (all pairs <c>i&lt;j</c> are eligible).
            ''' See the class-level remarks for the full mathematical definition and CI construction.
            ''' </para>
            ''' <para>
            ''' Numerical notes:
            ''' </para>
            ''' <list type="bullet">
            '''   <item><description>Slopes are stored in a list and sorted; complexity is <c>O(n² log n)</c> in this straightforward implementation.</description></item>
            '''   <item><description>Equal X values at distinct points contribute vertical slopes, ordered above the finite slopes.</description></item>
            '''   <item><description>The CI index calculations use banker's rounding to match NumPy’s default rounding behavior.</description></item>
            ''' </list>
            ''' </remarks>
            Public Function PassingBablokCI() As (InterceptCI As ConfidenceIntervalResult, SlopeCI As ConfidenceIntervalResult)
                pCompletedFit = Nothing
                Return Fit(Nothing)
            End Function

            ''' <summary>
            ''' Computes grouped (block) Passing–Bablok asymptotic confidence intervals by excluding within-group pairs.
            ''' </summary>
            ''' <returns>
            ''' A tuple <c>(InterceptCI, SlopeCI)</c> where:
            ''' <list type="bullet">
            '''   <item><description><c>InterceptCI</c> contains <c>a</c>, <c>a_L</c>, <c>a_U</c></description></item>
            '''   <item><description><c>SlopeCI</c> contains <c>b</c>, <c>b_L</c>, <c>b_U</c></description></item>
            ''' </list>
            ''' </returns>
            ''' <exception cref="ArgumentNullException">Thrown if groups is <c>Nothing</c>.</exception>
            ''' <exception cref="InvalidOperationException">Thrown if no valid cross-group slopes can be computed.</exception>
            ''' <remarks>
            ''' <para>
            ''' This method implements a <b>block/grouped</b> variant by computing pairwise slopes only between observations belonging to
            ''' <b>different</b> groups (e.g., repeated measurements per patient/sample). This is motivated by the grouped-data setting where
            ''' within-group pairs can introduce bias if both variables are noisy and the repeated measurements are not independent.
            ''' </para>
            '''
            ''' <para>
            ''' The slope and intercept estimators are computed exactly as in the ungrouped case, but with the slope set restricted to
            ''' cross-group pairs. The confidence interval construction in this implementation mirrors the same rank-based asymptotic CI structure
            ''' used in the ungrouped procedure (see <see cref="PassingBablokCI"/>).
            ''' </para>
            '''
            ''' <h3>Reference</h3>
            ''' <para>
            ''' For the grouped-data theory and the term <i>Block–Passing–Bablok</i>, see:
            ''' </para>
            ''' <para>
            ''' Baumdicker, F. et al. (2020) / preprint (2019), <i>Passing–Bablok regression for grouped data with errors in both variables</i>.
            ''' </para>
            ''' </remarks>
            Public Function GroupedBlockPassingBablok() As (InterceptCI As ConfidenceIntervalResult, SlopeCI As ConfidenceIntervalResult)
                pCompletedFit = Nothing
                If groups Is Nothing Then Throw New ArgumentNullException(NameOf(groups))
                Return Fit(DirectCast(groups.Clone(), Object()))
            End Function

            Private Function Fit(fitGroups As Object()) As (InterceptCI As ConfidenceIntervalResult, SlopeCI As ConfidenceIntervalResult)
                Dim fitX = DirectCast(x.Clone(), Double())
                Dim fitY = DirectCast(y.Clone(), Double())
                Dim fitAlpha = alpha
                If Not (fitAlpha > 0.0R AndAlso fitAlpha < 1.0R) Then Throw New ArgumentOutOfRangeException(NameOf(alpha))
                Dim grouped = fitGroups IsNot Nothing
                Dim slopes = BuildSlopes(fitX, fitY, fitGroups, useGroups:=grouped)
                Dim count = slopes.Count
                If count = 0 Then Throw New InvalidOperationException(If(grouped,
                    "No valid cross-group pairwise slopes could be computed.", "No valid pairwise slopes could be computed."))

                slopes.Sort()
                Dim shift = 0
                While shift < count AndAlso slopes(shift) < -1.0R
                    shift += 1
                End While

                ' Preserve the classical raw ranks (one-based in the reference), without wrapping.
                Dim middleLower = (CLng(count) - 1L) \ 2L + shift
                Dim middleUpper = CLng(count) \ 2L + shift
                If middleUpper >= count OrElse Not IsFiniteAgreementValue(slopes(CInt(middleUpper))) Then
                    Throw New InvalidOperationException("The shifted median does not identify a finite Passing-Bablok slope.")
                End If
                Dim slope = AgreementMidpoint(slopes(CInt(middleLower)), slopes(CInt(middleUpper)))
                Dim intercept = MedianOfResiduals(fitY, fitX, slope)
                If Not IsFiniteAgreementValue(intercept) Then
                    Throw New InvalidOperationException("The fit does not identify a finite Passing-Bablok intercept.")
                End If

                Dim groupCounts As Integer() = If(grouped, fitGroups.GroupBy(Function(key) key).Select(Function(group) group.Count()).ToArray(), Nothing)
                Dim variance = RankVarianceTerm(fitX.Length)
                If grouped Then variance -= groupCounts.Sum(Function(size) RankVarianceTerm(size))
                Dim width = Global.BESHStatNG.Core.distributions.NormSInv(1.0R - fitAlpha / 2.0R) * Math.Sqrt(Math.Max(0.0R, variance) / 18.0R)

                ' Confidence ranks can be out of range even when both median ranks exist.
                Dim firstRank = Math.Round((count - width) / 2.0R, MidpointRounding.ToEven)
                Dim lowerIndex = firstRank + shift - 1.0R
                Dim upperIndex = count - firstRank + shift
                Dim slopeLower = Double.NaN, slopeUpper = Double.NaN
                Dim interceptLower = Double.NaN, interceptUpper = Double.NaN
                If lowerIndex >= 0.0R AndAlso upperIndex >= lowerIndex AndAlso upperIndex < count Then
                    slopeLower = slopes(CInt(lowerIndex))
                    slopeUpper = slopes(CInt(upperIndex))
                    Dim nonnegativeX = fitX.All(Function(value) value >= 0.0R)
                    Dim nonpositiveX = fitX.All(Function(value) value <= 0.0R)
                    ' A median of affine residuals is monotone when all X values have the same sign.
                    ' Mixed-sign residuals may cross inside the slope interval. Keep the point in that case.
                    If nonnegativeX OrElse nonpositiveX OrElse slopeLower = slopeUpper Then
                        interceptLower = MedianOfResiduals(fitY, fitX, If(nonpositiveX, slopeLower, slopeUpper))
                        interceptUpper = MedianOfResiduals(fitY, fitX, If(nonpositiveX, slopeUpper, slopeLower))
                    End If
                End If

                Dim interceptInterval As New ConfidenceIntervalResult With {
                    .Estimate = intercept, .alpha = fitAlpha, .LowerLimit = interceptLower, .UpperLimit = interceptUpper}
                Dim slopeInterval As New ConfidenceIntervalResult With {
                    .Estimate = slope, .alpha = fitAlpha, .LowerLimit = slopeLower, .UpperLimit = slopeUpper}
                pCompletedFit = New CompletedFit(fitX, fitY, pVarX, pVarY, fitGroups, If(grouped, pVarGrp, Nothing),
                    interceptInterval, slopeInterval, groupCounts)
                Return (interceptInterval, slopeInterval)
            End Function

            Private Shared Function RankVarianceTerm(count As Integer) As Double
                ' The grouped approximation subtracts the same term for every removed within-group block.
                Return count * (count - 1.0R) * (2.0R * count + 5.0R)
            End Function

            Private Shared Function AgreementMidpoint(lower As Double, upper As Double) As Double
                If Double.IsInfinity(lower) OrElse Double.IsInfinity(upper) Then Return lower + upper
                Dim sum = lower + upper
                If Double.IsInfinity(sum) Then Return lower * 0.5R + upper * 0.5R
                Return sum * 0.5R
            End Function

            Friend Function GetPlotData() As PassingBablokPlotData
                Return GetCompletedFit().PlotData()
            End Function

            Friend Function GetCompletedFit() As CompletedFit
                Dim completed = pCompletedFit
                If completed Is Nothing Then Throw New InvalidOperationException("Passing-Bablok has not completed.")
                Return completed
            End Function

            Private Shared Function BuildPlotData(x As Double(), y As Double(), referenceName As String, testName As String,
                                                  intercept As Double, slope As Double) As PassingBablokPlotData
                Return New PassingBablokPlotData With {
                    .XValues = DirectCast(x.Clone(), Double()),
                    .YValues = DirectCast(y.Clone(), Double()),
                    .XName = referenceName,
                    .YName = testName,
                    .Title = "Passing-Bablok Regression",
                    .MinX = x.Min(),
                    .MaxX = x.Max(),
                    .Intercept = intercept,
                    .Slope = slope
                }
            End Function

            ' These inputs are copied before fitting. Only the detached completion is used by new report consumers.
            Friend NotInheritable Class CompletedFit
                Private ReadOnly x As Double()
                Private ReadOnly y As Double()
                Private ReadOnly referenceName As String
                Private ReadOnly testName As String
                Private ReadOnly groups As Object()
                Private ReadOnly groupName As String
                Private ReadOnly groupSizes As Integer()
                Private ReadOnly intercept As ConfidenceIntervalResult
                Private ReadOnly slope As ConfidenceIntervalResult

                Friend Sub New(x As Double(), y As Double(), referenceName As String, testName As String, groups As Object(),
                               groupName As String, intercept As ConfidenceIntervalResult, slope As ConfidenceIntervalResult,
                               Optional groupSizes As Integer() = Nothing)
                    Me.x = x
                    Me.y = y
                    Me.referenceName = referenceName
                    Me.testName = testName
                    Me.groups = groups
                    Me.groupName = groupName
                    Me.groupSizes = groupSizes
                    Me.intercept = CopyInterval(intercept)
                    Me.slope = CopyInterval(slope)
                    Alpha = slope.alpha
                End Sub

                Friend ReadOnly Property Alpha As Double
                Friend ReadOnly Property GroupLabel As String
                    Get
                        Return groupName
                    End Get
                End Property
                Friend ReadOnly Property Grouped As Boolean
                    Get
                        Return groups IsNot Nothing
                    End Get
                End Property

                Friend Function CopyGroupKeys() As Object()
                    Return If(groups Is Nothing, Nothing, DirectCast(groups.Clone(), Object()))
                End Function

                Friend Function CopyIntervals() As (InterceptCI As ConfidenceIntervalResult, SlopeCI As ConfidenceIntervalResult)
                    Return (CopyInterval(intercept), CopyInterval(slope))
                End Function

                Friend Function PlotData() As PassingBablokPlotData
                    Return BuildPlotData(x, y, referenceName, testName, intercept.Estimate, slope.Estimate)
                End Function

                Friend Function Tables() As List(Of ResultTable)
                    Dim ci = CopyIntervals()
                    Return BuildTables(referenceName, testName, x.Length, ci.InterceptCI, ci.SlopeCI,
                        Grouped, groupName, If(Grouped, groupSizes.Length, 0), If(Grouped, groupSizes.Min(), 0),
                        If(Grouped, groupSizes.Max(), 0), If(Grouped, groupSizes.Average(), 0.0))
                End Function

                Private Shared Function CopyInterval(value As ConfidenceIntervalResult) As ConfidenceIntervalResult
                    Return New ConfidenceIntervalResult With {.Estimate = value.Estimate, .LowerLimit = value.LowerLimit,
                        .UpperLimit = value.UpperLimit, .StdErr = value.StdErr, .alpha = value.alpha}
                End Function
            End Class

            ' ----------------------------
            ' Helpers (internal)
            ' ----------------------------
            ''' <summary>
            ''' Validates that <paramref name="x"/> and <paramref name="y"/> are non-null, have equal length,
            ''' and contain at least two paired observations.
            ''' </summary>
            ''' <param name="x">X measurement vector.</param>
            ''' <param name="y">Y measurement vector.</param>
            ''' <exception cref="ArgumentNullException">Thrown if <paramref name="x"/> or <paramref name="y"/> is <c>Nothing</c>.</exception>
            ''' <exception cref="ArgumentException">Thrown if lengths differ or fewer than 2 observations are provided.</exception>
            Private Sub ValidateXY(x As Double(), y As Double())
                If x Is Nothing Then Throw New ArgumentNullException(NameOf(x))
                If y Is Nothing Then Throw New ArgumentNullException(NameOf(y))
                If x.Length <> y.Length Then Throw New ArgumentException("x and y must have the same length.")
                If x.Length < 2 Then Throw New ArgumentException("x and y must contain at least two observations.")
            End Sub

            ''' <summary>
            ''' Builds the list of pairwise slopes used by Passing–Bablok.
            ''' </summary>
            ''' <param name="x">X vector.</param>
            ''' <param name="y">Y vector.</param>
            ''' <param name="groups">
            ''' Optional group labels. Used only when <paramref name="useGroups"/> is <c>True</c>.
            ''' </param>
            ''' <param name="useGroups">
            ''' If <c>True</c>, includes only cross-group pairs where <c>groups(i)≠groups(j)</c>.
            ''' If <c>False</c>, includes all pairs <c>i&lt;j</c>.
            ''' </param>
            ''' <returns>
            ''' A list of slopes <c>sᵢⱼ</c> for eligible pairs, including <c>+Infinity</c> for <c>x</c>-ties, excluding
            ''' identical points and excluding slopes exactly equal to <c>−1</c>.
            ''' </returns>
            ''' <remarks>
            ''' <para>
            ''' For eligible pairs <c>i&lt;j</c>:
            ''' </para>
            ''' <para>
            ''' <c>sᵢⱼ = (yᵢ − yⱼ) / (xᵢ − xⱼ)</c>.
            ''' </para>
            ''' <para>
            ''' If <c>xᵢ = xⱼ</c> and <c>yᵢ ≠ yⱼ</c>, the unoriented vertical line is represented as <c>+∞</c>.
            ''' </para>
            ''' <para>
            ''' Slopes exactly equal to <c>−1</c> are excluded to match the classic Passing–Bablok algorithmic specification.
            ''' </para>
            ''' </remarks>
            Private Function BuildSlopes(x As Double(), y As Double(),
                                     groups As Object(), useGroups As Boolean) As List(Of Double)

                If x.Any(Function(value) Not IsFiniteAgreementValue(value)) OrElse
                   y.Any(Function(value) Not IsFiniteAgreementValue(value)) Then
                    Throw New ArgumentException("Passing-Bablok requires finite measurement pairs.")
                End If
                Dim pairProduct = CLng(x.Length) * (x.Length - 1L)
                If pairProduct > Integer.MaxValue Then Throw New ArgumentException("The pairwise slope budget exceeds the owning Passing-Bablok capacity.")
                Dim S As New List(Of Double)(capacity:=Math.Max(16, CInt(pairProduct \ 2L)))
                Dim n As Integer = x.Length
                For i As Integer = 0 To n - 2
                    For j As Integer = i + 1 To n - 1

                        If useGroups Then
                            If Object.Equals(groups(i), groups(j)) Then
                                Continue For
                            End If
                        End If

                        Dim yi As Double = y(i)
                        Dim yj As Double = y(j)
                        Dim xi As Double = x(i)
                        Dim xj As Double = x(j)

                        ' Ignore identical points
                        If (yi = yj) AndAlso (xi = xj) Then
                            Continue For
                        End If

                        ' The vertical line has one orientation modulo pi, above finite slopes.
                        If xi = xj Then
                            S.Add(Double.PositiveInfinity)
                            Continue For
                        End If
                        Dim dx = xi - xj, dy = yi - yj
                        If Double.IsInfinity(dx) OrElse Double.IsInfinity(dy) Then
                            dx = xi * 0.5R - xj * 0.5R
                            dy = yi * 0.5R - yj * 0.5R
                        End If
                        Dim gradient As Double = dy / dx
                        If Not IsFiniteAgreementValue(gradient) Then
                            Throw New InvalidOperationException("A nonvertical Passing-Bablok slope cannot be represented.")
                        End If

                        ' Ignore gradient exactly equal to -1 (pb.py)
                        If gradient = -1.0 Then
                            Continue For
                        End If

                        S.Add(gradient)
                    Next
                Next

                Return S
            End Function

            ''' <summary>
            ''' Computes the intercept estimate as the median of <c>yᵢ − b xᵢ</c> for a given slope <paramref name="b"/>.
            ''' </summary>
            ''' <param name="y">Y vector.</param>
            ''' <param name="x">X vector.</param>
            ''' <param name="b">Slope value.</param>
            ''' <returns><c>median( yᵢ − b xᵢ )</c>.</returns>
            ''' <remarks>
            ''' This function builds a new residual-like array and then computes its median without mutating the original inputs.
            ''' </remarks>
            Private Function MedianOfResiduals(y As Double(), x As Double(), b As Double) As Double
                Dim n As Integer = y.Length
                Dim r(n - 1) As Double
                For i As Integer = 0 To n - 1
                    ' For an infinite slope endpoint a zero X keeps its finite residual limit.
                    r(i) = If(x(i) = 0.0R, y(i), y(i) - b * x(i))
                Next
                Return MedianCopy(r)
            End Function

            ''' <summary>
            ''' Returns the median of the provided array, sorting a copy (leaving the input unchanged).
            ''' </summary>
            ''' <param name="values">Input values.</param>
            ''' <returns>
            ''' The sample median: for odd <c>n</c>, the middle order statistic; for even <c>n</c>, the average of the two middle order statistics.
            ''' </returns>
            ''' <remarks>
            ''' Median definition:
            ''' <list type="bullet">
            '''   <item><description>If <c>n</c> is odd: <c>median = x[(n+1)/2]</c> (1-based).</description></item>
            '''   <item><description>If <c>n</c> is even: <c>median = (x[n/2] + x[n/2+1]) / 2</c> (1-based).</description></item>
            ''' </list>
            ''' </remarks>
            Private Function MedianCopy(values As Double()) As Double
                If values Is Nothing Then Throw New ArgumentNullException(NameOf(values))
                If values.Length = 0 Then Return Double.NaN

                Dim tmp As Double() = CType(values.Clone(), Double())
                Array.Sort(tmp)

                Dim n As Integer = tmp.Length
                If (n Mod 2) <> 0 Then
                    Return tmp(n \ 2)
                Else
                    Dim j As Integer = n \ 2
                    Return AgreementMidpoint(tmp(j - 1), tmp(j))
                End If
            End Function

        End Class

        ''' <summary>
        ''' Provides methods for computing intraclass correlation coefficients (ICC) and corresponding confidence intervals.
        ''' </summary>
        ''' <remarks>
        ''' <para>
        ''' This class implements commonly used ICC forms as described in the classical reliability literature
        ''' (e.g., Shrout &amp; Fleiss) and later summaries (e.g., McGraw &amp; Wong).
        ''' </para>
        '''
        ''' <para>
        ''' Supported ICC families:
        ''' </para>
        ''' <list type="bullet">
        '''   <item>
        '''     <description>
        '''     <b>ICC(1,·)</b> (one-way random effects): computed from a one-way ANOVA where "groups" are the targets/subjects.
        '''     </description>
        '''   </item>
        '''   <item>
        '''     <description>
        '''     <b>ICC(2,·)</b> (two-way random effects, absolute agreement): computed from a two-way ANOVA without replication
        '''     (targets × raters), treating both targets and raters as random.
        '''     </description>
        '''   </item>
        '''   <item>
        '''     <description>
        '''     <b>ICC(3,·)</b> (two-way mixed effects, consistency): computed from a two-way ANOVA without replication
        '''     (targets × raters), treating targets as random and raters as fixed.
        '''     </description>
        '''   </item>
        ''' </list>
        '''
        ''' <para>
        ''' <b>Input layout</b>
        ''' </para>
        ''' <list type="bullet">
        '''   <item>
        '''     <description>
        '''     For ICC(1,·): data are provided as a jagged array <c>x()()</c>, where each inner array is one target/group and
        '''     contains repeated measurements/ratings for that target.
        '''     </description>
        '''   </item>
        '''   <item>
        '''     <description>
        '''     For ICC(2,·) and ICC(3,·): data are provided as a rectangular matrix <c>x(,)</c> where rows are targets/subjects
        '''     and columns are raters/judges/measurement methods. The matrix must be complete (no missing cells).
        '''     </description>
        '''   </item>
        ''' </list>
        '''
        ''' <para>
        ''' <b>Confidence intervals</b>
        ''' </para>
        ''' <para>
        ''' Confidence intervals are computed using an F-distribution method by applying bounds on mean-square ratios and then
        ''' transforming to ICC limits. This approach yields generally asymmetric intervals and may produce negative lower bounds.
        ''' </para>
        '''
        ''' <para>
        ''' <b>Important implementation note:</b>
        ''' All CI calculations assume that <c>distributions.F_Inv(p, df1, df2)</c> returns the <i>lower-tail</i> quantile
        ''' (i.e., <c>P(F &lt;= x) = p</c>). If your implementation returns an upper-tail critical value instead, you must convert
        ''' probabilities accordingly; otherwise CI bounds will be incorrect.
        ''' </para>
        '''
        ''' <para>
        ''' <b>Assumptions and limitations</b>
        ''' </para>
        ''' <list type="bullet">
        '''   <item><description>Observations are numeric and finite (no NaN/Infinity).</description></item>
        '''   <item><description>Targets are assumed independent.</description></item>
        '''   <item><description>For ANOVA-based ICC, homoscedasticity (equal within-target variance) is typically assumed.</description></item>
        '''   <item><description>For ICC(2,·) / ICC(3,·), the design must be balanced and complete (one score per target×rater cell).</description></item>
        '''   <item><description>
        '''     For ICC(1,·) with unbalanced group sizes, the point estimate may use an effective group size n0; F-based CIs are exact
        '''     in balanced designs and are commonly used as approximations in unbalanced designs.
        '''   </description></item>
        ''' </list>
        ''' </remarks>
        Public Class IntraclassCorrelation

            Private pRepeatabilityCoefficient As ConfidenceIntervalResult = Nothing

            ''' <summary>
            ''' Computes ICC(1,1): one-way random effects intraclass correlation for a single measurement,
            ''' including an F-based confidence interval.
            ''' </summary>
            ''' <param name="x">
            ''' Jagged array of observations grouped by target/subject.
            ''' Each <c>x(i)</c> is the set of repeated measurements (e.g., ratings) for target i.
            ''' </param>
            ''' <param name="alpha">
            ''' Optional two-sided significance level used for the confidence interval. 
            ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
            ''' </param>
            ''' <returns>
            ''' A <see cref="ConfidenceIntervalResult"/> containing:
            ''' <list type="bullet">
            '''   <item><description><c>Estimate</c>: ICC(1,1) point estimate.</description></item>
            '''   <item><description><c>LowerLimit</c> / <c>UpperLimit</c>: CI bounds.</description></item>
            '''   <item><description><c>alpha</c>: the supplied alpha.</description></item>
            ''' </list>
            ''' </returns>
            ''' <remarks>
            ''' <para>
            ''' ICC(1,1) is based on the one-way random effects model:
            ''' <c>y_ij = μ + u_i + e_ij</c>, where targets i are random and repeated measurements j are exchangeable.
            ''' </para>
            '''
            ''' <para>
            ''' The method computes a one-way ANOVA using ICC-specific centered one-way moments to obtain mean squares:
            ''' <c>MSB</c> (between targets) and <c>MSW</c> (within targets/error).
            ''' </para>
            '''
            ''' <para>
            ''' For unbalanced group sizes, an effective group size <c>n0</c> may be used in the ICC formula:
            ''' <c>ICC(1,1) = (MSB - MSW) / (MSB + (n0 - 1) MSW)</c>.
            ''' For balanced data, <c>n0</c> equals the number of measurements per target.
            ''' </para>
            '''
            ''' <para>
            ''' The confidence interval is computed using an F-distribution method on the ratio <c>F = MSB/MSW</c>
            ''' and then transformed to the ICC scale. The interval is generally asymmetric and may include negative values.
            ''' </para>
            '''
            ''' <para>
            ''' CI correctness depends on <c>distributions.F_Inv</c> returning a lower-tail quantile.
            ''' </para>
            ''' </remarks>
            Public Function ICC11(x()() As Double, Optional alpha As Double = 0.05) As ConfidenceIntervalResult
                pRepeatabilityCoefficient = Nothing
                Dim moments = ComputeOneWay(x)
                Return Coefficient(moments, (moments.EffectiveSize - 1.0R) * moments.Residual, alpha)
            End Function

            ''' <summary>
            ''' Computes ICC(1,k): one-way random effects intraclass correlation for the mean of k measurements,
            ''' including an F-based confidence interval.
            ''' </summary>
            ''' <param name="x">
            ''' Jagged array of observations grouped by target/subject.
            ''' Each <c>x(i)</c> is the set of repeated measurements (e.g., ratings) for target i.
            ''' </param>
            ''' <param name="alpha">
            ''' Optional two-sided significance level used for the confidence interval. 
            ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
            ''' </param>
            ''' <returns>
            ''' A <see cref="ConfidenceIntervalResult"/> containing the ICC(1,k) estimate and CI.
            ''' </returns>
            ''' <remarks>
            ''' <para>
            ''' ICC(1,k) represents the reliability of the average of k exchangeable measurements per target.
            ''' In balanced designs, k equals the number of measurements per target. In unbalanced designs, an
            ''' effective k (often denoted n0) may be used by some implementations.
            ''' </para>
            '''
            ''' <para>
            ''' A common formula is:
            ''' <c>ICC(1,k) = (MSB - MSW) / MSB</c>
            ''' which is equivalent to transforming ICC(1,1) via:
            ''' <c>ICC(1,k) = (k·ICC(1,1)) / (1 + (k-1)·ICC(1,1))</c>
            ''' in balanced designs.
            ''' </para>
            '''
            ''' <para>
            ''' Confidence limits are typically obtained by transforming the ICC(1,1) F-based limits to the k-average scale.
            ''' </para>
            ''' </remarks>
            Public Function ICC1k(x()() As Double, Optional alpha As Double = 0.05) As ConfidenceIntervalResult
                pRepeatabilityCoefficient = Nothing
                Dim moments = ComputeOneWay(x)
                Return Coefficient(moments, 0.0R, alpha)
            End Function

            ''' <summary>
            ''' Computes ICC(2,1): two-way random effects intraclass correlation for absolute agreement of a single rater/measurement,
            ''' including an F-based confidence interval.
            ''' </summary>
            ''' <param name="x">
            ''' Rectangular data matrix where rows are targets/subjects and columns are raters/judges/measurement methods.
            ''' The matrix must be complete (no missing values) with one observation per target×rater cell.
            ''' </param>
            ''' <param name="alpha">
            ''' Optional two-sided significance level used for the confidence interval. 
            ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
            ''' </param>
            ''' <returns>
            ''' A <see cref="ConfidenceIntervalResult"/> containing the ICC(2,1) estimate and CI.
            ''' </returns>
            ''' <remarks>
            ''' <para>
            ''' ICC(2,1) corresponds to a two-way random effects model with absolute agreement, where both targets and raters are
            ''' considered random samples from larger populations.
            ''' </para>
            '''
            ''' <para>
            ''' Mean squares are obtained using ICC-specific centered two-way moments, interpreted as a two-way ANOVA without replication:
            ''' </para>
            ''' <list type="bullet">
            '''   <item><description><c>MSR</c>: mean square for rows/targets.</description></item>
            '''   <item><description><c>MSC</c>: mean square for columns/raters.</description></item>
            '''   <item><description><c>MSE</c>: residual mean square (interaction + error).</description></item>
            ''' </list>
            '''
            ''' <para>
            ''' Point estimate:
            ''' <c>ICC(2,1) = (MSR - MSE) / (MSR + (k-1)MSE + k(MSC - MSE)/n)</c>,
            ''' where n is number of targets and k number of raters.
            ''' </para>
            '''
            ''' <para>
            ''' The confidence interval is computed by placing F-distribution bounds on <c>F = MSR/MSE</c> and transforming to ICC limits.
            ''' This yields an asymmetric interval. CI correctness depends on <c>distributions.F_Inv</c> returning a lower-tail quantile.
            ''' </para>
            ''' </remarks>
            Public Function ICC21(x(,) As Double, Optional alpha As Double = 0.05) As ConfidenceIntervalResult
                pRepeatabilityCoefficient = Nothing
                Dim moments = ComputeTwoWay(x)
                Return Coefficient(moments, (moments.Raters - 1.0R) * moments.Residual + moments.Raters * ((moments.Rater - moments.Residual) / moments.Subjects), alpha)
            End Function

            ''' <summary>
            ''' Computes ICC(2,k): two-way random effects intraclass correlation for absolute agreement of the mean of k raters/measurements,
            ''' including an F-based confidence interval.
            ''' </summary>
            ''' <param name="x">
            ''' Rectangular data matrix where rows are targets/subjects and columns are raters/judges/measurement methods.
            ''' The matrix must be complete (no missing values) with one observation per target×rater cell.
            ''' </param>
            ''' <param name="alpha">
            ''' Optional two-sided significance level used for the confidence interval. 
            ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
            ''' </param>
            ''' <returns>
            ''' A <see cref="ConfidenceIntervalResult"/> containing the ICC(2,k) estimate and CI.
            ''' </returns>
            ''' <remarks>
            ''' <para>
            ''' ICC(2,k) is the absolute-agreement reliability of the average of k random raters/measurements.
            ''' It is appropriate when raters are considered randomly sampled and you wish to generalize to other raters.
            ''' </para>
            '''
            ''' <para>
            ''' Mean squares are obtained using ICC-specific centered two-way moments (two-way ANOVA without replication),
            ''' giving <c>MSR</c>, <c>MSC</c>, and <c>MSE</c>.
            ''' </para>
            '''
            ''' <para>
            ''' Point estimate:
            ''' <c>ICC(2,k) = (MSR - MSE) / (MSR + (MSC - MSE)/n)</c>.
            ''' </para>
            '''
            ''' <para>
            ''' The confidence interval is computed using F-distribution bounds on <c>F = MSR/MSE</c> and transforming to ICC limits.
            ''' CI correctness depends on <c>distributions.F_Inv</c> returning a lower-tail quantile.
            ''' </para>
            ''' </remarks>
            Public Function ICC2k(x(,) As Double, Optional alpha As Double = 0.05) As ConfidenceIntervalResult
                pRepeatabilityCoefficient = Nothing
                Dim moments = ComputeTwoWay(x)
                Return Coefficient(moments, (moments.Rater - moments.Residual) / moments.Subjects, alpha)
            End Function

            ''' <summary>
            ''' Computes ICC(3,1): two-way mixed effects intraclass correlation for consistency of a single rater/measurement,
            ''' including an F-based confidence interval.
            ''' </summary>
            ''' <param name="x">
            ''' Rectangular data matrix where rows are targets/subjects and columns are raters/judges/measurement methods.
            ''' The matrix must be complete (no missing values) with one observation per target×rater cell.
            ''' </param>
            ''' <param name="alpha">
            ''' Optional two-sided significance level used for the confidence interval. 
            ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
            ''' </param>
            ''' <returns>
            ''' A <see cref="ConfidenceIntervalResult"/> containing the ICC(3,1) estimate and CI.
            ''' </returns>
            ''' <remarks>
            ''' <para>
            ''' ICC(3,1) corresponds to a two-way mixed effects model (targets random, raters fixed) and measures <i>consistency</i>,
            ''' not absolute agreement. It is appropriate when you care only about the specific raters included in the study
            ''' (i.e., you do not generalize to a wider rater population).
            ''' </para>
            '''
            ''' <para>
            ''' Mean squares are obtained using ICC-specific centered two-way moments and interpreted as:
            ''' <c>MSR</c> (rows/targets) and <c>MSE</c> (residual).
            ''' </para>
            '''
            ''' <para>
            ''' Point estimate:
            ''' <c>ICC(3,1) = (MSR - MSE) / (MSR + (k-1)MSE)</c>.
            ''' </para>
            '''
            ''' <para>
            ''' The confidence interval is computed via F-distribution bounds on <c>F = MSR/MSE</c> and transformation to ICC limits.
            ''' CI correctness depends on <c>distributions.F_Inv</c> returning a lower-tail quantile.
            ''' </para>
            ''' </remarks>
            Public Function ICC31(x(,) As Double, Optional alpha As Double = 0.05) As ConfidenceIntervalResult
                pRepeatabilityCoefficient = Nothing
                Dim moments = ComputeTwoWay(x)
                Return Coefficient(moments, (moments.Raters - 1.0R) * moments.Residual, alpha)
            End Function

            ''' <summary>
            ''' Computes ICC(3,k): two-way mixed effects intraclass correlation for consistency of the mean of k raters/measurements,
            ''' including an F-based confidence interval.
            ''' </summary>
            ''' <param name="x">
            ''' Rectangular data matrix where rows are targets/subjects and columns are raters/judges/measurement methods.
            ''' The matrix must be complete (no missing values) with one observation per target×rater cell.
            ''' </param>
            ''' <param name="alpha">
            ''' Optional two-sided significance level used for the confidence interval. 
            ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
            ''' </param>
            ''' <returns>
            ''' A <see cref="ConfidenceIntervalResult"/> containing the ICC(3,k) estimate and CI.
            ''' </returns>
            ''' <remarks>
            ''' <para>
            ''' ICC(3,k) measures the reliability (consistency) of the average of k <i>fixed</i> raters/measurements.
            ''' It is appropriate when the raters in the study are the only raters of interest (no generalization).
            ''' </para>
            '''
            ''' <para>
            ''' Mean squares are obtained using ICC-specific centered two-way moments.
            ''' Point estimate:
            ''' <c>ICC(3,k) = (MSR - MSE) / MSR</c>,
            ''' which is equivalent to transforming ICC(3,1) to the average-measures scale.
            ''' </para>
            '''
            ''' <para>
            ''' The confidence interval is computed using F-distribution bounds on <c>F = MSR/MSE</c>.
            ''' Since <c>ICC(3,k) = 1 - 1/F</c>, bounds can be obtained by transforming F bounds directly:
            ''' <c>Lower = (F_L - 1)/F_L</c>, <c>Upper = (F_U - 1)/F_U</c>.
            ''' </para>
            '''
            ''' <para>
            ''' CI correctness depends on <c>distributions.F_Inv</c> returning a lower-tail quantile.
            ''' </para>
            ''' </remarks>
            Public Function ICC3k(x(,) As Double, Optional alpha As Double = 0.05) As ConfidenceIntervalResult
                pRepeatabilityCoefficient = Nothing
                Dim moments = ComputeTwoWay(x)
                Return Coefficient(moments, 0.0R, alpha)
            End Function


            Public Function wrapResults(ic As ConfidenceIntervalResult, type As String) As List(Of ResultTable)
                Dim out = New List(Of ResultTable)
                Dim t = New ResultTable

                If pRepeatabilityCoefficient Is Nothing Then
                    t.SetBody({{$"{type}", AgreementReportNumber(ic.Estimate)},
                              {ic.CIlabel, AgreementReportInterval(ic)}})
                Else
                    t.SetBody({{$"{type}", AgreementReportNumber(ic.Estimate)},
                               {ic.CIlabel, AgreementReportInterval(ic)},
                               {$"Repeatability Coefficient (for alpha = {pRepeatabilityCoefficient.alpha})", AgreementReportNumber(pRepeatabilityCoefficient.Estimate)},
                               {pRepeatabilityCoefficient.CIlabel, AgreementReportInterval(pRepeatabilityCoefficient)},
                               {"SEM (standard error of measurement)", AgreementReportNumber(pRepeatabilityCoefficient.StdErr)}})
                End If

                t.AddHeaderTopRow({"Intraclass correlation coefficient", ""})
                out.Add(t)

                Return out
            End Function

            ' These are mean squares in common normalized units. ICC ratios need no rescaling.
            ' RC converts the standard deviation back to measurement units after taking the square root.
            Private Structure IccMoments
                Friend Target As Double
                Friend Rater As Double
                Friend Residual As Double
                Friend RaterSd As Double
                Friend ResidualSd As Double
                Friend TargetDf As Double
                Friend RaterDf As Double
                Friend ResidualDf As Double
                Friend Subjects As Integer
                Friend Raters As Integer
                Friend EffectiveSize As Double
                Friend Scale As Double
            End Structure

            Private Structure MomentSquares
                Private scale As Double
                Private squares As MomentSum

                Friend Sub Add(value As Double)
                    Dim magnitude = Math.Abs(value)
                    If magnitude = 0.0R Then Return
                    If magnitude > scale Then
                        Dim ratio = scale / magnitude
                        Dim preserved = squares.Value * ratio * ratio
                        squares = New MomentSum
                        squares.Add(preserved)
                        scale = magnitude
                    End If
                    Dim normalized = magnitude / scale
                    squares.Add(normalized * normalized)
                End Sub

                Friend Function RootMeanSquare(df As Double, Optional weight As Double = 1.0R) As Double
                    Return scale * Math.Sqrt(squares.Value * weight / df)
                End Function

                Friend Function MeanSquare(df As Double, Optional weight As Double = 1.0R) As Double
                    Return (scale * scale) * (squares.Value * weight / df)
                End Function
            End Structure

            Private Structure MomentSum
                Private running As Double
                Private correction As Double

                Friend Sub Add(value As Double)
                    Dim nextSum = running + value
                    If Math.Abs(running) >= Math.Abs(value) Then
                        correction += (running - nextSum) + value
                    Else
                        correction += (value - nextSum) + running
                    End If
                    running = nextSum
                End Sub

                Friend ReadOnly Property Value As Double
                    Get
                        Return running + correction
                    End Get
                End Property
            End Structure

            Private Shared Function ComputeOneWay(x As Double()()) As IccMoments
                If x Is Nothing Then Throw New ArgumentNullException(NameOf(x))
                If x.Length < 2 Then Throw New ArgumentException("At least two targets are required.", NameOf(x))
                Dim maximum = 0.0R, count = 0L
                Dim sizeProducts As New MomentSum
                For Each group In x
                    If group Is Nothing OrElse group.Length = 0 Then Throw New ArgumentException("Each target requires observations.", NameOf(x))
                    sizeProducts.Add(CDbl(count) * group.Length)
                    count += group.Length
                    For Each value In group
                        maximum = Math.Max(maximum, MeasurementMagnitude(value))
                    Next
                Next
                If count <= x.Length Then Throw New ArgumentException("At least one within-target degree of freedom is required.", NameOf(x))
                Dim scale = MomentScale(maximum), anchor = x(0)(0) / scale
                Dim means(x.Length - 1) As Double
                Dim meanSum As New MomentSum, within As New MomentSquares
                For i = 0 To x.Length - 1
                    Dim groupOrigin = x(i)(0) / scale
                    Dim localSum As New MomentSum
                    For Each value In x(i)
                        localSum.Add(value / scale - groupOrigin)
                    Next
                    Dim localMean = localSum.Value / x(i).Length
                    means(i) = (groupOrigin - anchor) + localMean
                    meanSum.Add(means(i) * x(i).Length)
                    For Each value In x(i)
                        Dim centered = (value / scale - groupOrigin) - localMean
                        within.Add(centered)
                    Next
                Next
                Dim grandMean = meanSum.Value / count
                Dim target As New MomentSum
                For i = 0 To x.Length - 1
                    Dim centered = means(i) - grandMean
                    target.Add(x(i).Length * centered * centered)
                Next
                ' n^2 - sum(n_i^2) = 2*sum_{i<j}(n_i*n_j); the prefix products avoid cancellation and Int32 overflow.
                Dim residualSd = within.RootMeanSquare(count - x.Length)
                Return New IccMoments With {
                    .Target = target.Value / (x.Length - 1), .Residual = within.MeanSquare(count - x.Length), .ResidualSd = residualSd,
                    .TargetDf = x.Length - 1, .ResidualDf = count - x.Length,
                    .Subjects = x.Length, .EffectiveSize = (2.0R * sizeProducts.Value / count) / (x.Length - 1), .Scale = scale}
            End Function

            Private Shared Function ComputeTwoWay(x As Double(,)) As IccMoments
                If x Is Nothing Then Throw New ArgumentNullException(NameOf(x))
                Dim n = x.GetLength(0), k = x.GetLength(1)
                If n < 2 OrElse k < 2 Then Throw New ArgumentException("At least two targets and raters are required.", NameOf(x))
                Dim maximum = 0.0R
                For Each value As Double In x
                    maximum = Math.Max(maximum, MeasurementMagnitude(value))
                Next
                Dim scale = MomentScale(maximum)
                Dim columnOrigin(k - 1) As Double, rowOrigin(n - 1) As Double
                For j = 0 To k - 1
                    columnOrigin(j) = x(0, j) / scale
                Next
                For i = 0 To n - 1
                    rowOrigin(i) = x(i, 0) / scale
                Next

                Dim targetMeans(n - 1) As Double, contrastRowMeans(n - 1) As Double
                Dim raterSums(k - 1) As MomentSum, contrastColumnSums(k - 1) As MomentSum
                Dim grandTarget As New MomentSum, grandContrast As New MomentSum
                For i = 0 To n - 1
                    Dim rowTarget As New MomentSum, rowContrast As New MomentSum
                    For j = 0 To k - 1
                        Dim value = x(i, j) / scale
                        Dim targetDifference = value - columnOrigin(j)
                        Dim contrast = InteractionContrast(value, rowOrigin(i), columnOrigin(j), columnOrigin(0))
                        rowTarget.Add(targetDifference)
                        raterSums(j).Add(value - rowOrigin(i))
                        rowContrast.Add(contrast)
                        contrastColumnSums(j).Add(contrast)
                    Next
                    targetMeans(i) = rowTarget.Value / k
                    contrastRowMeans(i) = rowContrast.Value / k
                    grandTarget.Add(targetMeans(i))
                    grandContrast.Add(contrastRowMeans(i))
                Next
                Dim contrastMean = grandContrast.Value / n, targetMean = grandTarget.Value / n
                Dim raterMean As New MomentSum
                Dim raterMeans(k - 1) As Double, columnContrast(k - 1) As Double
                For j = 0 To k - 1
                    raterMeans(j) = raterSums(j).Value / n
                    raterMean.Add(raterMeans(j))
                    columnContrast(j) = contrastColumnSums(j).Value / n - contrastMean
                Next
                Dim grandRater = raterMean.Value / k
                Dim target As New MomentSum, rater As New MomentSquares, errorSum As New MomentSquares
                For j = 0 To k - 1
                    Dim centered = raterMeans(j) - grandRater
                    rater.Add(centered)
                Next
                For i = 0 To n - 1
                    Dim centered = targetMeans(i) - targetMean
                    target.Add(centered * centered)
                    For j = 0 To k - 1
                        ' Remove the additive row and column terms before centering. This keeps small
                        ' interactions when the original data have a large common origin or a strong rater effect.
                        Dim contrast = InteractionContrast(x(i, j) / scale, rowOrigin(i), columnOrigin(j), columnOrigin(0))
                        Dim residual = (contrast - contrastRowMeans(i)) - columnContrast(j)
                        errorSum.Add(residual)
                    Next
                Next
                Dim dfError = CDbl(n - 1) * (k - 1)
                Dim raterSd = rater.RootMeanSquare(k - 1, n)
                Dim residualSd = errorSum.RootMeanSquare(dfError)
                Return New IccMoments With {
                    .Target = target.Value * k / (n - 1), .Rater = rater.MeanSquare(k - 1, n), .RaterSd = raterSd,
                    .Residual = errorSum.MeanSquare(dfError), .ResidualSd = residualSd,
                    .TargetDf = n - 1, .RaterDf = k - 1, .ResidualDf = dfError,
                    .Subjects = n, .Raters = k, .Scale = scale}
            End Function

            Private Shared Function InteractionContrast(value As Double, rowOrigin As Double, columnOrigin As Double,
                                                        corner As Double) As Double
                ' Summing all four terms together retains small contributions that would
                ' otherwise disappear in a rounded subtraction against a distant target.
                Dim contrast As New MomentSum
                contrast.Add(value)
                contrast.Add(-rowOrigin)
                contrast.Add(-columnOrigin)
                contrast.Add(corner)
                Return contrast.Value
            End Function

            Private Shared Function MeasurementMagnitude(value As Double) As Double
                If Not IsFiniteAgreementValue(value) Then Throw New ArgumentException("ICC requires finite observations.")
                Return Math.Abs(value)
            End Function

            Private Shared Function MomentScale(maximum As Double) As Double
                If maximum = 0.0R Then Return 1.0R
                ' An exact power-of-two normalization bounds products without rounding ordinary binary64 data.
                Dim exponent = BitConverter.DoubleToInt64Bits(maximum) And &H7FF0000000000000L
                Return BitConverter.Int64BitsToDouble(If(exponent = 0L, &H10000000000000L, exponent))
            End Function

            Private Shared Function TransformIcc(target As Double, residual As Double, offset As Double) As Double
                Dim denominator = target + offset
                If denominator <= 0.0R Then Return Double.NaN
                Dim result = (target - residual) / denominator
                Return If(IsFiniteAgreementValue(result), result, Double.NaN)
            End Function

            Private Shared Function IntervalQuantile(tail As Double, df1 As Double, df2 As Double) As Double
                ' F(2,2) has exact closed-form survival 1/(1+x), including the alpha=.5 pole fixture.
                If df1 = 2.0R AndAlso df2 = 2.0R Then Return (1.0R - tail) / tail
                Return Global.BESHStatNG.Core.distributions.F_Inv(1.0R - tail, df1, df2)
            End Function

            Private Shared Function Coefficient(moments As IccMoments, offset As Double, alpha As Double) As ConfidenceIntervalResult
                CheckIccAlpha(alpha)
                Dim point = TransformIcc(moments.Target, moments.Residual, offset)
                Dim result As New ConfidenceIntervalResult With {
                    .Estimate = point, .LowerLimit = Double.NaN, .UpperLimit = Double.NaN, .alpha = alpha}
                ' A zero error moment can support a point estimate, but the F pivot is then degenerate.
                If Double.IsNaN(point) OrElse moments.ResidualSd = 0.0R Then Return result
                Dim tail = alpha / 2.0R
                Dim lowerQuantile = IntervalQuantile(tail, moments.TargetDf, moments.ResidualDf)
                Dim upperQuantile = IntervalQuantile(tail, moments.ResidualDf, moments.TargetDf)
                Dim lowerTarget = moments.Target / lowerQuantile, upperTarget = moments.Target * upperQuantile
                If offset < 0.0R Then
                    ' F pivots are monotone. Compare the lower endpoint to the pole in probability space
                    ' as well, so a rounded inverse quantile does not admit a singular endpoint.
                    Dim boundary = moments.Target / -offset
                    Dim boundaryTail = If(moments.TargetDf = 2.0R AndAlso moments.ResidualDf = 2.0R,
                        1.0R / (1.0R + boundary),
                        Global.BESHStatNG.Core.distributions.F_RT(boundary, moments.TargetDf, moments.ResidualDf))
                    If Not (boundaryTail < tail) Then Return result
                End If
                Dim lower = TransformIcc(lowerTarget, moments.Residual, offset)
                Dim upper = TransformIcc(upperTarget, moments.Residual, offset)
                If lower <= upper Then
                    result.LowerLimit = lower
                    result.UpperLimit = upper
                End If
                Return result
            End Function

            Private Shared Sub CheckIccAlpha(alpha As Double)
                If Not (alpha > 0.0R AndAlso alpha < 1.0R) Then Throw New ArgumentOutOfRangeException(NameOf(alpha))
            End Sub

            Private Shared Function Repeatability(singleSd As Double, scale As Double, repeats As Double,
                                                  df As Double, alpha As Double) As ConfidenceIntervalResult
                CheckIccAlpha(alpha)
                Dim factor = Math.Sqrt(2.0R) * Global.BESHStatNG.Core.distributions.NormSInv(1.0R - alpha / 2.0R)
                Dim sem = singleSd / Math.Sqrt(repeats) * scale
                Dim rc = factor * sem
                Dim result As New ConfidenceIntervalResult With {
                    .Estimate = If(IsFiniteAgreementValue(rc), rc, Double.NaN),
                    .StdErr = If(IsFiniteAgreementValue(sem), sem, Double.NaN),
                    .LowerLimit = Double.NaN, .UpperLimit = Double.NaN, .alpha = alpha}
                If singleSd = 0.0R AndAlso df > 0.0R Then
                    result.LowerLimit = 0.0R
                    result.UpperLimit = 0.0R
                ElseIf IsFiniteAgreementValue(rc) AndAlso df > 0.0R Then
                    Dim chiUpper = Global.BESHStatNG.Core.distributions.ChiSquareInv(1.0R - alpha / 2.0R, df)
                    Dim chiLower = Global.BESHStatNG.Core.distributions.ChiSquareInv(alpha / 2.0R, df)
                    Dim lower = rc * Math.Sqrt(df / chiUpper), upper = rc * Math.Sqrt(df / chiLower)
                    If IsFiniteAgreementValue(lower) AndAlso IsFiniteAgreementValue(upper) AndAlso lower <= upper Then
                        result.LowerLimit = lower
                        result.UpperLimit = upper
                    End If
                End If
                Return result
            End Function

            ''' <summary>
            ''' Repeatability Coefficient (RC) / SEM based on one-way ANOVA within-target variance (MSW),
            ''' consistent with ICC(1,1) (single) and ICC(1,k) (average-measures) as implemented in this class.
            '''
            ''' For ICC(1,1):
            '''   SEM = sqrt(MSW)
            ''' For ICC(1,k):
            '''   SEM = sqrt(MSW / n0) where n0 is the effective group size used by ICC(1,k)
            '''
            ''' RC = z_{1-α/2} * sqrt(2) * SEM
            ''' </summary>
            ''' <param name="x">
            ''' Jagged array of observations grouped by target/subject. Each x(i) contains repeated measurements for target i.
            ''' </param>
            ''' <param name="averageMeasures">
            ''' False => ICC(1,1) style (single measurement).
            ''' True  => ICC(1,k) style (mean of measurements) using effective group size n0.
            ''' </param>
            ''' <param name="alpha"> 
            ''' Optional two-sided significance level used for the confidence interval. 
            ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval. 
            ''' </param>
            Public Function RepeatabilityCoefficient_OneWay(x()() As Double, averageMeasures As Boolean,
                                                            Optional alpha As Double = 0.05) As ConfidenceIntervalResult
                pRepeatabilityCoefficient = Nothing
                Dim moments = ComputeOneWay(x)
                pRepeatabilityCoefficient = Repeatability(moments.ResidualSd, moments.Scale,
                    If(averageMeasures, moments.EffectiveSize, 1.0R), moments.ResidualDf, alpha)
                Return pRepeatabilityCoefficient
            End Function


            ''' <summary>
            ''' Model-consistent Repeatability Coefficient (RC) / SEM for two-way ICC designs.
            ''' Use this for ICC(2,·) (two-way random, absolute agreement) and ICC(3,·) (two-way mixed, consistency).
            '''
            ''' The function derives variance components from the same ANOVA quantities used by ICC(2,·)/ICC(3,·):
            ''' MSC (columns/raters), MSR (rows/targets), MSE (residual).
            '''
            ''' Definitions:
            '''   Lambda/ICC family choice determines whether rater variance is included (agreement) or not (consistency).
            '''   SEM = sqrt(Var(measurement error for one observation or for mean-of-k observations))
            '''   RC  = z_{1-α/2} * sqrt(2) * SEM
            '''
            ''' For ICC(3,·) consistency: Var = σ_e^2 ≈ MSE
            ''' For ICC(2,·) agreement:   Var = σ_e^2 + σ_r^2,  where σ_r^2 ≈ max((MSC - MSE)/n, 0)
            '''
            ''' For average-measures (·,k): Var is divided by k (mean of k raters/replicates).
            '''
            ''' CI: Uses a chi-square CI for the variance with an effective df (Satterthwaite approximation).
            ''' When only MSE is used (consistency), df_eff = dfE and the CI reduces to the usual chi-square variance CI.
            ''' </summary>
            ''' <param name="x">MatrixType: rows = targets, columns = raters (complete, balanced).</param>
            ''' <param name="includeRaterVariance">
            ''' True for ICC(2,·) absolute agreement (includes σ_r^2), False for ICC(3,·) consistency (excludes σ_r^2).
            ''' </param>
            ''' <param name="averageMeasures">
            ''' True for (·,k) (mean of k raters), False for (·,1) (single rater).
            ''' </param>
            ''' <param name="alpha"> 
            ''' Optional two-sided significance level used for the confidence interval. 
            ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval. 
            ''' </param>
            Public Function RepeatabilityCoefficient_TwoWay(x(,) As Double,
                                                            includeRaterVariance As Boolean,
                                                            averageMeasures As Boolean,
                                                            Optional alpha As Double = 0.05) As ConfidenceIntervalResult
                pRepeatabilityCoefficient = Nothing
                Dim moments = ComputeTwoWay(x)
                Dim singleSd = moments.ResidualSd
                Dim df = moments.ResidualDf
                If includeRaterVariance AndAlso moments.RaterSd > moments.ResidualSd Then
                    Dim ratio = moments.ResidualSd / moments.RaterSd
                    Dim sdRatio = Math.Sqrt(ratio * ratio + (1.0R - ratio) * (1.0R + ratio) / moments.Subjects)
                    singleSd = moments.RaterSd * sdRatio
                    ' Scale-free Satterthwaite calculation, retaining the existing no-covariance convention.
                    Dim residualShare = (ratio / sdRatio) ^ 2
                    Dim raterTerm = ((1.0R / sdRatio) ^ 2) / moments.Subjects
                    Dim residualTerm = residualShare / moments.Subjects
                    df = 1.0R / (residualShare * residualShare / moments.ResidualDf +
                        raterTerm * raterTerm / moments.RaterDf + residualTerm * residualTerm / moments.ResidualDf)
                End If
                pRepeatabilityCoefficient = Repeatability(singleSd, moments.Scale,
                    If(averageMeasures, CDbl(moments.Raters), 1.0R), df, alpha)
                Return pRepeatabilityCoefficient
            End Function
        End Class
    End Module

End Namespace
