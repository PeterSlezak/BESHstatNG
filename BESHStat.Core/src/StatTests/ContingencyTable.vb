Option Explicit On
Option Strict On

Imports System.Globalization
Imports System.Numerics
Imports BESHStatNG.Core.AppInfrastructure

Namespace contingencytable


    Public Module ContingencyTable

        ''' <summary>
        ''' Performs the Mantel–Haenszel test for stratified 2x2 contingency tables.
        ''' </summary>
        ''' <param name="data">
        ''' A two-dimensional array of doubles representing multiple 2x2 tables stacked vertically.
        ''' Each pair of consecutive rows corresponds to one 2x2 table:
        ''' <list type="bullet">
        ''' <item><description>Row i: [a, b]</description></item>
        ''' <item><description>Row i+1: [c, d]</description></item>
        ''' </list>
        ''' </param>
        ''' <param name="alpha">
        ''' Optional two-sided significance level used for the pooled odds-ratio confidence interval.
        ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
        ''' </param>
        ''' <returns>
        ''' A tuple containing:
        ''' <list type="bullet">
        ''' <item><description><see cref="TestResult"/> with the Mantel–Haenszel chi-square statistic and p-value.</description></item>
        ''' <item><description><see cref="ConfidenceIntervalResult"/> with the pooled odds ratio estimate and a two-sided confidence interval at level <c>1 - alpha</c>.</description></item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' - Applies a continuity correction (0.5) when any cell count is zero.  
        ''' - Uses the chi-square distribution with 1 degree of freedom for the test statistic.  
        ''' - Confidence interval is computed on the log-odds scale and exponentiated back using
        '''   <c>z = NormSInv(1 - alpha / 2)</c>.  
        ''' </remarks>
        ''' <example>
        ''' ' Example: two stratified 2x2 tables
        ''' Dim data(3,1) As Double
        ''' data(0,0) = 12 : data(0,1) = 8
        ''' data(1,0) = 5  : data(1,1) = 15
        ''' data(2,0) = 20 : data(2,1) = 10
        ''' data(3,0) = 7  : data(3,1) = 13
        '''
        ''' Dim result = MantelHaenszel(data)
        ''' Console.WriteLine("Chi-square: " result.Item1.TestStatistics1)
        ''' Console.WriteLine("p-value: "  result.Item1.Pvalue)
        ''' Console.WriteLine("Odds ratio: "  result.Item2.Estimate)
        ''' Console.WriteLine("CI: "  result.Item2.strConfidenceInterval)
        ''' </example>
        Public Function MantelHaenszel(data(,) As Double, Optional alpha As Double = 0.05) As (TestResult, ConfidenceIntervalResult)

            Dim a As Double, b As Double, c As Double, d As Double
            Dim SumNum As Double, SumDenom As Double, SumOR1 As Double, SumOR2 As Double, n As Double
            Dim sum1 As Double, sum2 As Double, Sum3 As Double
            Dim eligibleStrata As Integer
            Dim z As Double = Global.BESHStatNG.Core.distributions.ZCritTwoSided(alpha)
            Dim rowsNo As Integer = data.GetLength(0)

            If (rowsNo Mod 2 <> 0) Or (data.GetUpperBound(1) <> 1) Then 'check imput data dimension
                CoreServices.Errors.LogAndThrow(New ArgumentException("Wrong dimension of the input table! Mantel Haenszel test"))
            End If

            For i = 1 To rowsNo Step 2
                a = data(i - 1, 0)
                b = data(i - 1, 1)
                c = data(i, 0)
                d = data(i, 1)
                If Not ValidStratumCount(a) OrElse Not ValidStratumCount(b) OrElse
                   Not ValidStratumCount(c) OrElse Not ValidStratumCount(d) Then
                    Throw New ArgumentException("Stratum counts must be finite nonnegative integers.", NameOf(data))
                End If
                If a + b = 0 OrElse c + d = 0 OrElse a + c = 0 OrElse b + d = 0 Then Continue For
                eligibleStrata += 1
                If a = 0 Or b = 0 Or c = 0 Or d = 0 Then
                    a = a + 0.5 : b = b + 0.5 : c = c + 0.5 : d = d + 0.5
                End If
                n = a + b + c + d
                SumNum += (a - (a + b) * (a + c) / n)
                SumDenom += ((a + b) * (a + c) * (b + d) * (c + d) / (n ^ 3 - n ^ 2))
                SumOR1 += (a * d / n)
                SumOR2 += (c * b / n)
                sum1 += (((a + d) / n) * (a * d / n))
                sum2 += (((a + d) / n) * (c * b / n) + ((c + b) / n) * (a * d / n))
                Sum3 += (((c + b) / n) * (c * b / n))
            Next i

            Dim out = New TestResult
            out.TestStatistics1 = If(SumDenom > 0.0, Math.Max(0.0R, Math.Abs(SumNum) - 0.5R) ^ 2 / SumDenom, Double.NaN)
            out.Pvalue = ContingencyChiSquareTail(out.TestStatistics1, 1)
            If eligibleStrata = 0 Then
                out.strSpecialInformation = "There are no informative strata with four positive original margins."
            ElseIf Double.IsInfinity(SumDenom) OrElse Double.IsNaN(out.Pvalue) Then
                out.TestStatistics1 = Double.NaN
                out.Pvalue = Double.NaN
                out.strSpecialInformation = "Mantel–Haenszel inference exceeds the numeric range."
            End If

            Dim ci As New ConfidenceIntervalResult
            ci.alpha = alpha
            ci.Estimate = SumOR1 / SumOR2
            Dim var As Double = 0.5 * ((sum1 / SumOR1 ^ 2) + (sum2 / (SumOR1 * SumOR2)) + (Sum3 / SumOR2 ^ 2))
            ci.LowerLimit = Math.Exp(Math.Log(ci.Estimate) - (z * Math.Sqrt(var)))
            ci.UpperLimit = Math.Exp(Math.Log(ci.Estimate) + (z * Math.Sqrt(var)))

            Return (out, ci)
        End Function

        Private Function ValidStratumCount(value As Double) As Boolean
            Return value >= 0.0 AndAlso Not Double.IsInfinity(value) AndAlso value = Math.Truncate(value)
        End Function

        Private Function ContingencyChiSquareTail(statistic As Double, df As Integer) As Double
            Return StatisticalSpecialFunctions.UpperIncompleteGamma(df * 0.5, statistic * 0.5)
        End Function

        ''' <summary>
        ''' Computes a single proportion estimate and its confidence interval
        ''' using the Wilson score interval method.
        ''' </summary>
        ''' <param name="NoResp">
        ''' The number of responses (successes) observed in the sample.
        ''' </param>
        ''' <param name="TotalN">
        ''' The total sample size (number of trials).
        ''' </param>
        ''' <param name="alpha">
        ''' Optional two-sided significance level used for the Wilson confidence interval.
        ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
        ''' </param>
        ''' <returns>
        ''' A <see cref="ConfidenceIntervalResult"/> containing:
        ''' <list type="bullet">
        ''' <item><description><c>Estimate</c>: the observed proportion (NoResp / TotalN).</description></item>
        ''' <item><description><c>LowerLimit</c>: the lower bound of the confidence interval.</description></item>
        ''' <item><description><c>UpperLimit</c>: the upper bound of the confidence interval.</description></item>
        ''' <item><description><c>strConfidenceInterval</c>: formatted string representation of the interval.</description></item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' This implementation uses the Wilson score interval with
        ''' <c>z = NormSInv(1 - alpha / 2)</c>.
        ''' It is more accurate than the normal approximation, especially for small samples or proportions near 0 or 1.
        ''' </remarks>
        ''' <example>
        ''' Dim result As ConfidenceIntervalResult = SingleProportion(45, 100)
        ''' Console.WriteLine("Estimate: " result.Estimate)
        ''' Console.WriteLine("CI: " result.strConfidenceInterval)
        ''' ' Output: Estimate ≈ 0.45, CI ≈ 0.352 to 0.552
        ''' </example>
        Public Function SingleProportion(NoResp As Integer, TotalN As Integer, Optional alpha As Double = 0.05) As ConfidenceIntervalResult

            Dim z As Double = Global.BESHStatNG.Core.distributions.ZCritTwoSided(alpha)
            Dim z2 As Double = z * z
            Dim a As Double = 2.0 * NoResp + z2
            Dim b As Double = z * Math.Sqrt(z2 + 4.0 * NoResp * (1 - NoResp / TotalN))
            Dim c As Double = 2.0 * (TotalN + z2)

            Dim out As New ConfidenceIntervalResult
            out.alpha = alpha
            out.LowerLimit = (a - b) / c
            out.UpperLimit = (a + b) / c
            out.Estimate = NoResp / TotalN

            Return out
        End Function

        ''' <summary>
        ''' Computes the difference between two independent proportions and its confidence interval.
        ''' </summary>
        ''' <param name="NoResp1">
        ''' The number of responses (successes) observed in the first sample.
        ''' </param>
        ''' <param name="TotalN1">
        ''' The total sample size of the first group.
        ''' </param>
        ''' <param name="NoResp2">
        ''' The number of responses (successes) observed in the second sample.
        ''' </param>
        ''' <param name="TotalN2">
        ''' The total sample size of the second group.
        ''' </param>
        ''' <param name="alpha">
        ''' Optional two-sided significance level used for the confidence interval.
        ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
        ''' </param>
        ''' <returns>
        ''' A <see cref="ConfidenceIntervalResult"/> containing:
        ''' <list type="bullet">
        ''' <item><description><c>Estimate</c>: the difference in proportions (p1 − p2).</description></item>
        ''' <item><description><c>LowerLimit</c>: the lower bound of the confidence interval.</description></item>
        ''' <item><description><c>UpperLimit</c>: the upper bound of the confidence interval.</description></item>
        ''' <item><description><c>strConfidenceInterval</c>: formatted string representation of the interval.</description></item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' This implementation uses Wilson score intervals for each proportion and combines them
        ''' to form a confidence interval for the difference. It is more accurate than the normal
        ''' approximation, especially for small samples or proportions near 0 or 1.
        ''' </remarks>
        ''' <example>
        ''' Dim result As ConfidenceIntervalResult = TwoIndependentProportions(45, 100, 30, 100)
        ''' Console.WriteLine("Estimate: "  result.Estimate)
        ''' Console.WriteLine("CI: "  result.strConfidenceInterval)
        ''' ' Output: Estimate ≈ 0.15, CI ≈ 0.037 to 0.263
        ''' </example>
        Public Function TwoIndependentProportions(NoResp1 As Integer, TotalN1 As Integer, NoResp2 As Integer, TotalN2 As Integer, Optional alpha As Double = 0.05) As ConfidenceIntervalResult
            Dim z As Double = Global.BESHStatNG.Core.distributions.ZCritTwoSided(alpha)
            Dim z2 As Double = z * z
            Dim out = New ConfidenceIntervalResult
            out.alpha = alpha
            out.Estimate = NoResp1 / TotalN1 - NoResp2 / TotalN2

            Dim a1 As Double = 2.0 * NoResp1 + z2
            Dim a2 As Double = 2.0 * NoResp2 + z2
            Dim b1 As Double = z * Math.Sqrt(z2 + 4.0 * NoResp1 * (1 - NoResp1 / TotalN1))
            Dim b2 As Double = z * Math.Sqrt(z2 + 4.0 * NoResp2 * (1 - NoResp2 / TotalN2))
            Dim c1 As Double = 2.0 * (TotalN1 + z2)
            Dim c2 As Double = 2.0 * (TotalN2 + z2)
            Dim L1 As Double = (a1 - b1) / c1
            Dim L2 As Double = (a2 - b2) / c2
            Dim U1 As Double = (a1 + b1) / c1
            Dim U2 As Double = (a2 + b2) / c2

            out.LowerLimit = out.Estimate - Math.Sqrt((NoResp1 / TotalN1 - L1) ^ 2 + (U2 - NoResp2 / TotalN2) ^ 2)
            out.UpperLimit = out.Estimate + Math.Sqrt((NoResp2 / TotalN2 - L2) ^ 2 + (U1 - NoResp1 / TotalN1) ^ 2)

            Return out
        End Function

        ''' <summary>
        ''' Performs Fisher's exact test for a 2x2 contingency table.
        ''' </summary>
        ''' <param name="a">
        ''' The count in the first row, first column cell.
        ''' </param>
        ''' <param name="b">
        ''' The count in the first row, second column cell.
        ''' </param>
        ''' <param name="c">
        ''' The count in the second row, first column cell.
        ''' </param>
        ''' <param name="d">
        ''' The count in the second row, second column cell.
        ''' </param>
        ''' <returns>
        ''' A <see cref="TestResult"/> containing:
        ''' <list type="bullet">
        ''' <item><description><c>PvalueLowerSide</c>: smaller of the two probability-filtered tails, each including the observed table.</description></item>
        ''' <item><description><c>Pvalue</c>: two-tailed p-value.</description></item>
        ''' <item><description><c>pValueExactLowerSide</c>: mid-p one-tailed p-value.</description></item>
        ''' <item><description><c>Pvalue2</c>: mid-p two-tailed p-value.</description></item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' - Orders fixed-margin tables by exact integer weight.
        ''' - Applies exact combinatorial probabilities for all possible tables with fixed margins.  
        ''' - Warns and aborts if the total sample size exceeds 1000 (to avoid excessive computation).  
        ''' </remarks>
        ''' <example>
        ''' ' Example: 2x2 table
        ''' '   a b
        ''' '   c d
        ''' Dim result As TestResult = FisherExact2x2(12, 8, 5, 15)
        ''' Console.WriteLine("One-tailed p-value: "  result.PvalueLowerSide)
        ''' Console.WriteLine("Two-tailed p-value: "  result.Pvalue)
        ''' Console.WriteLine("Mid-p one-tailed: "  result.pValueExactLowerSide)
        ''' Console.WriteLine("Mid-p two-tailed: "  result.Pvalue2)
        ''' </example>
        Public Function FisherExact2x2(a As Integer, b As Integer, c As Integer, d As Integer) As TestResult
            Dim n As Long = CLng(a) + b + c + d
            If n > 1000 Then
                CoreServices.Log("Too large sample size for exact computation.", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
                Return Nothing
            End If
            If a < 0 OrElse b < 0 OrElse c < 0 OrElse d < 0 Then Throw New ArgumentOutOfRangeException(NameOf(a), "Cell counts must be nonnegative.")

            Dim firstRow = a + b
            Dim secondRow = c + d
            Dim firstColumn = a + c
            Dim smallest = Math.Max(0, firstColumn - secondRow)
            Dim largest = Math.Min(firstRow, firstColumn)
            Dim observedWeight = ExactBinomialCoefficient(firstRow, a) * ExactBinomialCoefficient(secondRow, c)
            Dim weight = ExactBinomialCoefficient(firstRow, smallest) * ExactBinomialCoefficient(secondRow, firstColumn - smallest)
            Dim lower = observedWeight
            Dim upper = observedWeight
            For k = smallest To largest
                If weight <= observedWeight Then
                    If k < a Then lower += weight
                    If k > a Then upper += weight
                End If
                If k < largest Then
                    ' Both binomial factors advance together. The complete quotient is an integer.
                    weight = BigInteger.Divide(weight * (firstRow - k) * (firstColumn - k),
                                               CLng(k + 1) * (secondRow - firstColumn + k + 1))
                End If
            Next

            ' At n <= 1000 every count is below 2^1000, so conversion cannot overflow.
            Dim denominator = CDbl(ExactBinomialCoefficient(CInt(n), firstColumn))
            Dim smaller = BigInteger.Min(lower, upper)
            Dim twiceMid = 2 * smaller - observedWeight
            Return New TestResult With {
                .PvalueLowerSide = CDbl(smaller) / denominator,
                .Pvalue = CDbl(lower + upper - observedWeight) / denominator,
                .pValueExactLowerSide = (CDbl(twiceMid) / denominator) * 0.5,
                .Pvalue2 = CDbl(twiceMid) / denominator}
        End Function

        Private Function ExactBinomialCoefficient(n As Integer, selected As Integer) As BigInteger
            Dim count = BigInteger.One
            For i = 1 To Math.Min(selected, n - selected)
                count = BigInteger.Divide(count * (n - i + 1), i)
            Next
            Return count
        End Function

        ''' <summary>
        ''' Computes the difference between two paired proportions and its confidence interval.
        ''' </summary>
        ''' <param name="TotalN">
        ''' The total number of paired observations.
        ''' </param>
        ''' <param name="NoResp1">
        ''' The number of responses observed in the first condition only.
        ''' </param>
        ''' <param name="NoResp2">
        ''' The number of responses observed in the second condition only.
        ''' </param>
        ''' <param name="RespBoth">
        ''' The number of responses observed in both conditions simultaneously.
        ''' </param>
        ''' <param name="alpha">
        ''' Optional two-sided significance level used for the confidence interval.
        ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
        ''' </param>
        ''' <returns>
        ''' A <see cref="ConfidenceIntervalResult"/> containing:
        ''' <list type="bullet">
        ''' <item><description><c>Estimate</c>: the difference in paired proportions (P1 − P2).</description></item>
        ''' <item><description><c>LowerLimit</c>: the lower bound of the confidence interval.</description></item>
        ''' <item><description><c>UpperLimit</c>: the upper bound of the confidence interval.</description></item>
        ''' <item><description><c>strConfidenceInterval</c>: formatted string representation of the interval.</description></item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' - Uses Wilson score intervals for each proportion and adjusts for correlation between paired responses.  
        ''' - The correlation adjustment is based on the phi coefficient derived from the 2x2 table of paired outcomes.  
        ''' - Provides more accurate confidence intervals than treating the two proportions as independent.  
        ''' </remarks>
        ''' <example>
        ''' ' Example: paired responses in two conditions
        ''' Dim result As ConfidenceIntervalResult = PairedProportions(100, 20, 15, 40)
        ''' Console.WriteLine("Estimate: "  result.Estimate)
        ''' Console.WriteLine("CI: "  result.strConfidenceInterval)
        ''' ' Output: Estimate ≈ 0.05, CI ≈ -0.083 to 0.183
        ''' </example>
        Public Function PairedProportions(TotalN As Integer, NoResp1 As Integer, NoResp2 As Integer, RespBoth As Integer, Optional alpha As Double = 0.05) As ConfidenceIntervalResult
            Dim phi As Double, a As Double, b As Double, c As Double
            Dim z As Double = Global.BESHStatNG.Core.distributions.ZCritTwoSided(alpha)
            Dim z2 As Double = z * z
            Dim out = New ConfidenceIntervalResult
            out.alpha = alpha

            Dim P1 As Double = (NoResp1 + RespBoth) / TotalN
            Dim P2 As Double = (NoResp2 + RespBoth) / TotalN
            out.Estimate = P1 - P2

            Dim a1 As Double = 2.0 * (NoResp1 + RespBoth) + z2
            Dim a2 As Double = 2.0 * (NoResp2 + RespBoth) + z2
            Dim b1 As Double = z * Math.Sqrt(z2 + 4.0 * (NoResp1 + RespBoth) * (1.0 - P1))
            Dim b2 As Double = z * Math.Sqrt(z2 + 4.0 * (NoResp2 + RespBoth) * (1.0 - P2))
            Dim c1 As Double = 2.0 * (TotalN + z2)
            Dim c2 As Double = 2.0 * (TotalN + z2)
            Dim L1 As Double = (a1 - b1) / c1
            Dim L2 As Double = (a2 - b2) / c2
            Dim U1 As Double = (a1 + b1) / c1
            Dim U2 As Double = (a2 + b2) / c2

            If (NoResp1 + RespBoth) = 0 Or ((TotalN - NoResp1 - RespBoth) = 0) Or (NoResp2 + RespBoth) = 0 Or ((TotalN - NoResp2 - RespBoth) = 0) Then
                phi = 0.0
            Else
                ' SC-CORE-PAIRED-OVERFLOW-02: widen before multiplication; retain the existing formula.
                a = CDbl(NoResp1 + RespBoth) * (TotalN - NoResp1 - RespBoth) * (NoResp2 + RespBoth) * (TotalN - NoResp2 - RespBoth)
                b = (CDbl(RespBoth) * (TotalN - (NoResp1 + NoResp2 + RespBoth))) - (CDbl(NoResp1) * NoResp2)
                If b > (TotalN / 2) Then
                    c = b - (TotalN / 2.0)
                ElseIf b >= 0.0 And b <= (TotalN / 2.0) Then
                    c = 0.0
                ElseIf b < 0.0 Then
                    c = b
                End If
                phi = c / Math.Sqrt(a)
            End If

            out.LowerLimit = out.Estimate - Math.Sqrt((P1 - L1) ^ 2 - 2.0 * phi * (P1 - L1) * (U2 - P2) + (U2 - P2) ^ 2)
            out.UpperLimit = out.Estimate + Math.Sqrt((P2 - L2) ^ 2 - 2.0 * phi * (P2 - L2) * (U1 - P1) + (U1 - P1) ^ 2)

            Return out
        End Function

        ''' <summary>
        ''' Performs Liddell's exact McNemar test for paired 2×2 tables and returns
        ''' an exact odds-ratio confidence interval.
        ''' </summary>
        ''' <param name="table">
        ''' A two-dimensional integer array representing a paired 2×2 table:
        ''' <list type="bullet">
        ''' <item><description>Row 0, Col 0: concordant negative pairs</description></item>
        ''' <item><description>Row 0, Col 1: discordant pairs of type r</description></item>
        ''' <item><description>Row 1, Col 0: discordant pairs of type s</description></item>
        ''' <item><description>Row 1, Col 1: concordant positive pairs</description></item>
        ''' </list>
        ''' If a larger matrix is provided, only the upper-left 2×2 subtable is analyzed.
        ''' </param>
        ''' <param name="alpha">
        ''' Optional two-sided significance level used for the exact odds-ratio confidence interval.
        ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
        ''' </param>
        ''' <returns>
        ''' A tuple containing:
        ''' <list type="bullet">
        ''' <item><description><see cref="TestResult"/> with the exact p-value from Liddell's McNemar test.</description></item>
        ''' <item><description><see cref="ConfidenceIntervalResult"/> with the odds-ratio estimate and an exact two-sided confidence interval at level <c>1 - alpha</c>.</description></item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' - Based on F.D.K. Liddell (1983), <i>Simplified exact analysis of case-referent studies: matched pairs; dichotomous exposure</i>, Journal of Epidemiology and Community Health, 37, 82–84.  
        ''' - Uses upper-tail F quantiles with <c>alpha / 2</c> to compute exact confidence limits for the matched-pairs odds ratio.  
        ''' - Handles special cases when one discordant cell count is zero, producing one-sided or infinite bounds when appropriate.  
        ''' </remarks>
        ''' <example>
        ''' Dim table(1,1) As Integer
        ''' table(0,0) = 30 : table(0,1) = 10
        ''' table(1,0) = 5  : table(1,1) = 25
        '''
        ''' Dim result = Liddell_McNemar(table, 0.1)
        ''' Console.WriteLine("Exact p-value: " result.Item1.Pvalue)
        ''' Console.WriteLine("Odds ratio: " result.Item2.Estimate)
        ''' Console.WriteLine("CI: "  result.Item2.strConfidenceInterval)
        ''' </example>
        Public Function Liddell_McNemar(table(,) As Integer, Optional alpha As Double = 0.05) As (TestResult, ConfidenceIntervalResult)
            'input table have to be of size 2x2 else 2x2 subtable in upper left corner of the matrix is analyzed
            'function is based on paper by F.D.K. Liddell. Simplified exact analysis of case-referent studies:
            'matched pairs; dichotomous exposure. Journal of Epidemiology and Community Health, 1983, 37, 82-84.

            Dim tst = New TestResult, ci = New ConfidenceIntervalResult
            ci.alpha = alpha
            Dim r As Double = table(0, 1)
            Dim S As Double = table(1, 0)

            ' No discordants: exact p=1, and matched odds/limits are not estimable.
            If r = 0.0 AndAlso S = 0.0 Then
                tst.Pvalue = 1.0
                ci.Estimate = Double.NaN
                ci.LowerLimit = Double.NaN
                ci.UpperLimit = Double.NaN
                ci.strConfidenceInterval = "Not estimable (no discordant pairs)"
                Return (tst, ci)
            End If

            If S > 0 Then
                If r > 0 Then
                    ci.Estimate = r / S
                    ci.LowerLimit = r / ((S + 1) * Global.BESHStatNG.Core.distributions.F_Inv_RT(alpha / 2.0, 2.0 * (S + 1), 2.0 * r))
                    ci.UpperLimit = ((r + 1) * Global.BESHStatNG.Core.distributions.F_Inv_RT(alpha / 2.0, 2.0 * (r + 1), 2.0 * S)) / S

                ElseIf r = 0 Then
                    ci.Estimate = r / S
                    ci.LowerLimit = 0.0
                    ci.UpperLimit = ((r + 1) * Global.BESHStatNG.Core.distributions.F_Inv_RT(alpha / 2.0, 2.0 * (r + 1), 2 * S)) / S

                End If
            ElseIf S = 0 Then
                ci.Estimate = Double.PositiveInfinity
                ci.UpperLimit = Double.PositiveInfinity
                ci.LowerLimit = r / ((S + 1) * Global.BESHStatNG.Core.distributions.F_Inv_RT(alpha / 2.0, 2.0 * (S + 1), 2.0 * r))
                ci.strConfidenceInterval = Convert.ToSingle(ci.LowerLimit).ToString(CultureInfo.CurrentCulture) + " to infinity"
            End If

            If r > S Then
                ' Reciprocal F identity: same upper tail without subtraction from one.
                tst.Pvalue = 2.0 * Global.BESHStatNG.Core.distributions.F_CDF((S + 1.0) / r, 2.0 * r, 2.0 * (S + 1.0))
            ElseIf r < S Then
                tst.Pvalue = 2.0 * Global.BESHStatNG.Core.distributions.F_CDF((r + 1.0) / S, 2.0 * S, 2.0 * (r + 1.0))
            Else
                tst.Pvalue = 1.0
            End If
            tst.Pvalue = Math.Min(1.0, tst.Pvalue)
            Return (tst, ci)
        End Function

        ''' <summary>
        ''' Performs a chi-square test of independence on an r × s contingency table.
        ''' </summary>
        ''' <param name="table">
        ''' A two-dimensional integer array representing the contingency table.
        ''' Each row corresponds to a category of one variable, and each column corresponds
        ''' to a category of the other variable. Cell values are observed frequencies.
        ''' </param>
        ''' <returns>
        ''' A tuple containing:
        ''' <list type="bullet">
        ''' <item><description><see cref="TestResult"/> with the chi-square statistic and p-value.</description></item>
        ''' <item><description><c>Double</c>: Cramer's V (measure of association strength).</description></item>
        ''' <item><description><c>Double</c>: Pearson contingency coefficient.</description></item>
        ''' <item><description><c>Double</c>: Phi coefficient (for 2×2 tables, equivalent to correlation).</description></item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' - Computes the uncorrected chi-square statistic and p-value using the chi-square distribution.  
        ''' - Degrees of freedom are adjusted for zero rows or columns.  
        ''' - Association measures (Cramer's V, Pearson coefficient, Phi) provide effect size interpretation.  
        ''' - Based on Press W.H. et al., *Numerical Recipes in Fortran 77: The Art of Scientific Computing*, 
        ''' Cambridge University Press, 1992.  
        ''' </remarks>
        ''' <example>
        ''' ' Example: 3×2 contingency table
        ''' Dim table(2,1) As Integer
        ''' table(0,0) = 10 : table(0,1) = 20
        ''' table(1,0) = 15 : table(1,1) = 25
        ''' table(2,0) = 5  : table(2,1) = 30
        '''
        ''' Dim result = Chi2TESTindependence(table)
        ''' Console.WriteLine("Chi-square statistic: "  result.Item1.TestStatistics1)
        ''' Console.WriteLine("p-value: "  result.Item1.Pvalue)
        ''' Console.WriteLine("Cramer's V: "  result.Item2)
        ''' Console.WriteLine("Pearson coefficient: "  result.Item3)
        ''' Console.WriteLine("Phi coefficient: "  result.Item4)
        ''' </example>
        Public Function Chi2TESTindependence(table(,) As Integer) As (TestResult, Double, Double, Double)
            Dim sum As Double, expected As Double

            Dim rowsNo As Integer = table.GetLength(0)
            Dim columnsNo As Integer = table.GetLength(1)
            Dim SumRows(rowsNo - 1) As Double, SumColumns(columnsNo - 1) As Double
            Dim nrows As Integer = rowsNo
            Dim Ncolumns As Integer = columnsNo

            For i = 0 To rowsNo - 1 'Get the row totals
                SumRows(i) = 0
                For j = 0 To columnsNo - 1
                    SumRows(i) += table(i, j)
                    sum += table(i, j)
                Next
                If (SumRows(i) = 0) Then nrows -= 1 'Eliminate any zero rows by reducing the Number
            Next

            For j = 0 To columnsNo - 1 'Get the column totals
                SumColumns(j) = 0
                For i = 0 To rowsNo - 1
                    SumColumns(j) += table(i, j)
                Next
                If (SumColumns(j) = 0) Then Ncolumns -= 1 'Eliminate any zero columns
            Next

            Dim df As Integer = nrows * Ncolumns - nrows - Ncolumns + 1 'Corrected number of degrees of freedom
            Dim chisq As Double = 0
            For i = 0 To rowsNo - 1 'Do the chi-square sum
                For j = 0 To columnsNo - 1
                    expected = (SumColumns(j) * SumRows(i)) / sum
                    chisq += (table(i, j) - expected) ^ 2 / (expected + 1.0E-30) 'Here guarantees that any
                Next                                             'eliminated row or column will not contribute to the sum.
            Next

            Dim out = New TestResult
            out.TestStatistics1 = chisq
            out.Pvalue = ContingencyChiSquareTail(chisq, df)
            Dim cramerv As Double = Math.Sqrt(chisq / (sum * Math.Min(nrows - 1, Ncolumns - 1)))  'Cramer V
            Dim pearson As Double = Math.Sqrt(chisq / (chisq + sum))  'Pearson Contingency Coefficient
            Dim phi As Double = Math.Sqrt(chisq / sum)  'Phi

            Return (out, cramerv, pearson, phi)
        End Function

        ''' <summary>
        ''' Computes the odds ratio from a 2×2 contingency table and returns both Woolf and Cornfield confidence intervals.
        ''' </summary>
        ''' <param name="table">
        ''' A two-dimensional integer array representing a 2×2 contingency table:
        ''' <list type="bullet">
        ''' <item><description>Row 0, Col 0: cell a</description></item>
        ''' <item><description>Row 0, Col 1: cell b</description></item>
        ''' <item><description>Row 1, Col 0: cell c</description></item>
        ''' <item><description>Row 1, Col 1: cell d</description></item>
        ''' </list>
        ''' </param>
        ''' <param name="alpha">
        ''' Optional two-sided significance level used for the Woolf and Cornfield confidence intervals.
        ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
        ''' </param>
        ''' <returns>
        ''' A tuple containing:
        ''' <list type="bullet">
        ''' <item><description><see cref="ConfidenceIntervalResult"/> with the Woolf confidence interval for the odds ratio.</description></item>
        ''' <item><description><see cref="ConfidenceIntervalResult"/> with the Cornfield confidence interval for the odds ratio.</description></item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' - Woolf CI is based on the log odds ratio and its standard error.  
        ''' - C8 prospective interval inverts conditional mid-p tails (epiR-compatible definition). The sample cross-product odds ratio remains the point estimate.
        ''' - Both intervals provide measures of uncertainty around the odds ratio estimate.  
        ''' </remarks>
        ''' <example>
        ''' ' Example: 2×2 table
        ''' Dim table(1,1) As Integer
        ''' table(0,0) = 12 : table(0,1) = 8
        ''' table(1,0) = 5  : table(1,1) = 15
        '''
        ''' Dim result = OddsRatio(table)
        ''' Console.WriteLine("Odds ratio: "  result.Item1.Estimate)
        ''' Console.WriteLine("Woolf CI: "  result.Item1.strConfidenceInterval)
        ''' Console.WriteLine("Cornfield CI: "  result.Item2.strConfidenceInterval)
        ''' </example>
        Public Function OddsRatio(table(,) As Integer, Optional alpha As Double = 0.05) As (ConfidenceIntervalResult, ConfidenceIntervalResult)
            Return OddsRatioDetailed(table, alpha).ToLegacyResults()
        End Function

        ''' <summary>One original interval calculation with typed availability captured before display formatting.</summary>
        Public Function OddsRatioDetailed(table(,) As Integer, Optional alpha As Double = 0.05) As OddsRatioResult
            If table Is Nothing OrElse table.GetLength(0) <> 2 OrElse table.GetLength(1) <> 2 Then Throw New ArgumentException("A 2x2 integer table is required.")
            If Double.IsNaN(alpha) OrElse Double.IsInfinity(alpha) OrElse alpha <= 0.0R OrElse alpha >= 1.0R Then Throw New ArgumentException("Significance alpha must be finite and strictly between zero and one.")
            For Each count As Integer In table
                If count < 0 Then Throw New ArgumentException("Counts must be nonnegative integers.")
            Next
            ' Independently derived conditional mid-p tail inversion, with fixed margins.
            ' Sample cross-product OR is retained; no conditional-MLE substitution.
            Dim conditional = ConditionalOddsIntervalCandidate.Compute(table, alpha, False)
            Dim a As Double = table(0, 0), b As Double = table(0, 1), c As Double = table(1, 0), d As Double = table(1, 1)
            Dim woolf As New ConfidenceIntervalResult With {.alpha = alpha, .Estimate = conditional.Estimate,
                .LowerLimit = Double.NaN, .UpperLimit = Double.NaN}
            Dim woolfAvailable = a > 0.0R AndAlso b > 0.0R AndAlso c > 0.0R AndAlso d > 0.0R
            Dim woolfText As String = String.Empty, conditionalText As String = String.Empty
            If woolfAvailable Then
                ' Preserve the existing positive-cell Woolf arithmetic and order.
                Dim q As Double = Global.BESHStatNG.Core.distributions.NormSInv(1.0R - alpha / 2.0R)
                Dim se As Double = Math.Sqrt(1.0R / a + 1.0R / b + 1.0R / c + 1.0R / d)
                woolf.LowerLimit = Math.Exp(Math.Log(woolf.Estimate) - q * se)
                woolf.UpperLimit = Math.Exp(Math.Log(woolf.Estimate) + q * se)
            Else
                woolfText = "Unavailable: Woolf interval requires positive cells."
            End If
            Dim interval As New ConfidenceIntervalResult With {.alpha = alpha, .Estimate = conditional.Estimate,
                .LowerLimit = conditional.Lower, .UpperLimit = conditional.Upper}
            If conditional.Status = "DEGENERATE_CONDITIONAL_MODEL_NO_INFORMATION" Then conditionalText = "Uninformative conditional interval: 0 to Infinity (degenerate margins)."
            If Not conditional.Available Then conditionalText = "Unavailable: " & conditional.Status
            Return New OddsRatioResult(New RatioIntervalResult(woolf, woolfAvailable, If(woolfAvailable, "", "Woolf interval requires positive cells."), woolfText),
                New RatioIntervalResult(interval, conditional.Available, conditional.Status, conditionalText))
        End Function


        ''' <summary>
        ''' Computes the risk ratio (relative risk) from a 2×2 contingency table and its confidence interval.
        ''' </summary>
        ''' <param name="table">
        ''' A two-dimensional integer array representing a 2×2 contingency table:
        ''' <list type="bullet">
        ''' <item><description>Row 0, Col 0: exposed cases (a)</description></item>
        ''' <item><description>Row 0, Col 1: exposed non-cases (b)</description></item>
        ''' <item><description>Row 1, Col 0: unexposed cases (c)</description></item>
        ''' <item><description>Row 1, Col 1: unexposed non-cases (d)</description></item>
        ''' </list>
        ''' </param>
        ''' <param name="alpha">
        ''' Optional two-sided significance level used for the confidence interval.
        ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
        ''' </param>
        ''' <returns>
        ''' A <see cref="ConfidenceIntervalResult"/> containing:
        ''' <list type="bullet">
        ''' <item><description><c>Estimate</c>: the risk ratio (relative risk).</description></item>
        ''' <item><description><c>LowerLimit</c>: the lower bound of the confidence interval.</description></item>
        ''' <item><description><c>UpperLimit</c>: the upper bound of the confidence interval.</description></item>
        ''' <item><description><c>strConfidenceInterval</c>: formatted string representation of the interval.</description></item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' - Risk ratio is computed as (a / (a + c)) ÷ (b / (b + d)).  
        ''' - Confidence interval is based on the log risk ratio and its standard error.  
        ''' - Uses the normal approximation with <c>z = NormSInv(1 − alpha / 2)</c>.  
        ''' </remarks>
        ''' <example>
        ''' ' Example: 2×2 table
        ''' Dim table(1,1) As Integer
        ''' table(0,0) = 30 : table(0,1) = 70
        ''' table(1,0) = 10 : table(1,1) = 90
        '''
        ''' Dim result As ConfidenceIntervalResult = RiskRatio(table)
        ''' Console.WriteLine("Risk ratio: "  result.Estimate)
        ''' Console.WriteLine("CI: "  result.strConfidenceInterval)
        ''' ' Output: Risk ratio ≈ 3.86, CI ≈ 2.02 to 7.37
        ''' </example>
        Public Function RiskRatio(table(,) As Integer, Optional alpha As Double = 0.05) As ConfidenceIntervalResult
            Dim a As Double = table(0, 0)
            Dim b As Double = table(0, 1)
            Dim c As Double = table(1, 0)
            Dim d As Double = table(1, 1)
            Dim out As New ConfidenceIntervalResult
            out.alpha = alpha
            out.Estimate = (a / (a + c)) / (b / (b + d))
            Dim SE As Double = Math.Sqrt((c / (a * (a + c))) + (d / (b * (b + d))))
            Dim q = Global.BESHStatNG.Core.distributions.NormSInv(1.0 - alpha / 2.0)
            out.LowerLimit = Math.Exp(Math.Log(out.Estimate) - (q * SE))
            out.UpperLimit = Math.Exp(Math.Log(out.Estimate) + (q * SE))

            Return out
        End Function

        ''' <summary>
        ''' Performs the Cochran–Armitage test for linear trend in proportions across ordered groups.
        ''' </summary>
        ''' <param name="table">
        ''' A two-dimensional integer array representing an r × 2 contingency table:
        ''' <list type="bullet">
        ''' <item><description>Each row corresponds to an ordered group (e.g., dose level).</description></item>
        ''' <item><description>Column 0: number of "successes" in the group.</description></item>
        ''' <item><description>Column 1: number of "failures" in the group.</description></item>
        ''' </list>
        ''' </param>
        ''' <returns>
        ''' A <see cref="TestResult"/> containing:
        ''' <list type="bullet">
        ''' <item><description><c>TestStatistics1</c>: chi-square statistic for linear trend (Cochran–Armitage).</description></item>
        ''' <item><description><c>Pvalue</c>: p-value for the linear trend test.</description></item>
        ''' <item><description><c>TestStatistics2</c>: chi-square statistic for departure from linearity.</description></item>
        ''' <item><description><c>Pvalue2</c>: p-value for departure from linearity.</description></item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' - Assumes the input table has exactly 2 columns and r rows.  
        ''' - Trend scores are assigned as row indices (0, 1, 2, …).  
        ''' - The test decomposes the overall chi-square into a linear trend component and a residual (departure from linearity).  
        ''' - Based on the Cochran–Armitage method for detecting linear trends in proportions.  
        ''' </remarks>
        ''' <example>
        ''' ' Example: 3 dose levels with binary outcomes
        ''' Dim table(2,1) As Integer
        ''' table(0,0) = 5 : table(0,1) = 15
        ''' table(1,0) = 10 : table(1,1) = 10
        ''' table(2,0) = 20 : table(2,1) = 5
        '''
        ''' Dim result As TestResult = CochranArmitage(table)
        ''' Console.WriteLine("Trend chi-square: "  result.TestStatistics1)
        ''' Console.WriteLine("Trend p-value: "  result.Pvalue)
        ''' Console.WriteLine("Departure chi-square: "  result.TestStatistics2)
        ''' Console.WriteLine("Departure p-value: "  result.Pvalue2)
        ''' </example>
        Public Function CochranArmitage(table(,) As Integer) As TestResult
            If table.GetLength(1) <> 2 Then Return Nothing

            Dim groupSizes(table.GetLength(0) - 1) As Double
            Dim total As Double, events As Double, totalScore As Double
            Dim groups As Integer
            For i = 0 To groupSizes.Length - 1
                groupSizes(i) = CDbl(table(i, 0)) + table(i, 1)
                If groupSizes(i) = 0 Then Continue For
                groups += 1
                total += groupSizes(i)
                events += table(i, 0)
                totalScore += i * groupSizes(i)
            Next

            Dim result As New TestResult With {.DF1 = 1, .DF2 = Math.Max(0, groups - 2),
                .TestStatistics1 = Double.NaN, .TestStatistics2 = Double.NaN, .Pvalue = Double.NaN, .Pvalue2 = Double.NaN}
            If groups < 2 OrElse events <= 0.0 OrElse events >= total Then
                result.strSpecialInformation = "At least two positive-size groups and both response levels are required."
                Return result
            End If

            Dim rate = events / total
            Dim complement = (total - events) / total
            Dim meanScore = totalScore / total
            Dim scoreSumSquares As Double, covariance As Double
            For i = 0 To groupSizes.Length - 1
                If groupSizes(i) = 0 Then Continue For
                Dim centeredScore = i - meanScore
                scoreSumSquares += groupSizes(i) * centeredScore * centeredScore
                covariance += centeredScore * (table(i, 0) - rate * groupSizes(i))
            Next
            result.TestStatistics1 = covariance ^ 2 / (rate * complement * scoreSumSquares)
            result.Pvalue = ContingencyChiSquareTail(result.TestStatistics1, 1)
            If groups = 2 Then
                result.strSpecialInformation = "Departure from linear trend requires three positive-size groups."
                Return result
            End If

            ' Pearson's departure is the weighted residual sum of squares after removing the
            ' linear component. This computes it without subtracting nearly equal statistics.
            Dim slope = covariance / scoreSumSquares
            Dim departure As Double
            For i = 0 To groupSizes.Length - 1
                If groupSizes(i) = 0 Then Continue For
                Dim residual = (table(i, 0) - rate * groupSizes(i)) - groupSizes(i) * slope * (i - meanScore)
                departure += residual ^ 2 / (rate * complement * groupSizes(i))
            Next
            result.TestStatistics2 = departure
            result.Pvalue2 = ContingencyChiSquareTail(departure, groups - 2)
            Return result
        End Function

        ''' <summary>
        ''' Computes ordinal association measures from a contingency table:
        ''' Kendall's Tau-b, Tau-c, Goodman–Kruskal Gamma, and Somers' D.
        ''' </summary>
        ''' <param name="table">
        ''' A two-dimensional integer array representing an r × c contingency table.
        ''' Rows correspond to ordered categories of the independent variable,
        ''' and columns correspond to ordered categories of the dependent variable.
        ''' </param>
        ''' <param name="alpha">
        ''' Optional two-sided significance level used for the reported confidence intervals.
        ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
        ''' </param>
        ''' <returns>
        ''' A tuple containing four <see cref="TestResult"/> objects:
        ''' <list type="bullet">
        ''' <item><description><c>taub</c>: Kendall's Tau-b statistic, SE, CI, and p-value.</description></item>
        ''' <item><description><c>tauC</c>: Kendall's Tau-c statistic, SE, CI, and p-value.</description></item>
        ''' <item><description><c>Gamma</c>: Goodman–Kruskal Gamma statistic, SE, CI, and p-value.</description></item>
        ''' <item><description><c>SomersD</c>: Somers' D statistic (columns dependent, rows independent), SE, CI, and p-value.</description></item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' - Tau-b adjusts for ties in both rows and columns.  
        ''' - Tau-c is suitable for rectangular tables (not just square).  
        ''' - Goodman–Kruskal Gamma ignores ties and measures concordance vs. discordance.  
        ''' - Somers' D is asymmetric: here columns are treated as dependent and rows as independent.  
        ''' - Confidence intervals are computed using normal approximation with z = NormSInv(1 − α/2).  
        ''' </remarks>
        ''' <example>
        ''' ' Example: 3×3 ordinal contingency table
        ''' Dim table(2,2) As Integer
        ''' table(0,0) = 10 : table(0,1) = 5  : table(0,2) = 0
        ''' table(1,0) = 3  : table(1,1) = 15 : table(1,2) = 2
        ''' table(2,0) = 0  : table(2,1) = 4  : table(2,2) = 20
        '''
        ''' Dim result = cTableORDINALassoc(table)
        ''' Console.WriteLine("Tau-b: "  result.Item1.TestStatistics1  " (p="  result.Item1.Pvalue  ")")
        ''' Console.WriteLine("Tau-c: "  result.Item2.TestStatistics1  " (p="  result.Item2.Pvalue  ")")
        ''' Console.WriteLine("Gamma: "  result.Item3.TestStatistics1  " (p="  result.Item3.Pvalue  ")")
        ''' Console.WriteLine("Somers' D: "  result.Item4.TestStatistics1  " (p="  result.Item4.Pvalue  ")")
        ''' </example>
        Public Function cTableORDINALassoc(table(,) As Integer, Optional alpha As Double = 0.05) As (TestResult, TestResult, TestResult, TestResult)
            Return OrdinalAssociationDetailed(table, alpha).ToLegacyResults()
        End Function

        ''' <summary>The original ordinal calculation, with raw endpoints captured at the original arithmetic site.</summary>
        Public Function OrdinalAssociationDetailed(table(,) As Integer, Optional alpha As Double = 0.05) As OrdinalAssociationResult
            Dim rows = table.GetLength(0), columns = table.GetLength(1)
            Dim rowTotals(rows - 1) As Long
            Dim total As Long
            For row = 0 To rows - 1
                For column = 0 To columns - 1
                    Dim count = table(row, column)
                    If count < 0 Then Throw New ArgumentException("Ordinal cell counts must be nonnegative.", NameOf(table))
                    rowTotals(row) += count
                    total += count
                Next
            Next
            ' Accepted counts fit Int32 in total. Pair sums fit Int64, but influence numerators
            ' need up to the cube of that total and are formed exactly in Decimal.
            If total > Integer.MaxValue Then Throw New ArgumentException("Total count exceeds the supported range.", NameOf(table))

            Dim concordant As Long, discordant As Long, rowPairs As Long, columnPairs As Long
            Dim cellCount = table.Length
            For first = 0 To cellCount - 2
                Dim row = first \ columns, column = first Mod columns
                If table(row, column) = 0 Then Continue For
                For second = first + 1 To cellCount - 1
                    Dim otherRow = second \ columns, otherColumn = second Mod columns
                    Dim pairs = CLng(table(row, column)) * table(otherRow, otherColumn)
                    If row <> otherRow Then rowPairs += pairs
                    If column <> otherColumn Then columnPairs += pairs
                    If row = otherRow Then Continue For
                    If otherColumn > column Then concordant += pairs
                    If otherColumn < column Then discordant += pairs
                Next
            Next

            Dim unordered = concordant - discordant
            Dim ordered = 2L * unordered
            Dim distinctRowPairs = 2L * rowPairs
            Dim centeredSquares As Double, somersSquares As Double
            For row = 0 To rows - 1
                For column = 0 To columns - 1
                    Dim count = table(row, column)
                    If count = 0 Then Continue For
                    Dim influence As Long = 0
                    For otherRow = 0 To rows - 1
                        If otherRow = row Then Continue For
                        For otherColumn = 0 To columns - 1
                            If otherColumn = column Then Continue For
                            If (otherRow > row) = (otherColumn > column) Then
                                influence += table(otherRow, otherColumn)
                            Else
                                influence -= table(otherRow, otherColumn)
                            End If
                        Next
                    Next
                    Dim centered = CDbl(CDec(total) * influence - ordered) / total
                    centeredSquares += count * centered ^ 2
                    Dim somersInfluence = CDec(distinctRowPairs) * influence - CDec(ordered) * (total - rowTotals(row))
                    somersSquares += count * CDbl(somersInfluence) ^ 2
                Next
            Next

            Dim tauBDenominator = Math.Sqrt(CDbl(rowPairs) * columnPairs)
            Dim tauCDenominator = CDbl(total) ^ 2 * (Math.Min(rows, columns) - 1)
            Dim gammaDenominator = CDbl(concordant + discordant)
            Dim tauCScale = 2.0 * Math.Min(rows, columns) / tauCDenominator
            Dim commonError = Math.Sqrt(centeredSquares)
            Dim critical = Global.BESHStatNG.Core.distributions.NormSInv(1.0 - alpha / 2.0)
            Return New OrdinalAssociationResult({
                OrdinalMeasure("ordinal.tau-b", "Kendall's tau-b", unordered / tauBDenominator, commonError / tauBDenominator, critical, alpha),
                OrdinalMeasure("ordinal.tau-c", "Kendall's tau-c", unordered * tauCScale, commonError * tauCScale, critical, alpha),
                OrdinalMeasure("ordinal.gamma", "Goodman-Kruskal's Gamma", unordered / gammaDenominator, commonError / gammaDenominator, critical, alpha),
                OrdinalMeasure("ordinal.somers", "Somers' D (columns as dependent var.)", ordered / CDbl(distinctRowPairs),
                               2.0 * Math.Sqrt(somersSquares) / CDbl(distinctRowPairs) ^ 2, critical, alpha)}, rowPairs > 0 AndAlso columnPairs > 0)
        End Function

        Private Function OrdinalMeasure(id As String, label As String, estimate As Double, standardError As Double,
                                        critical As Double, alpha As Double) As OrdinalAssociationMeasure
            Dim result As New TestResult With {.TestStatistics1 = estimate, .DF1 = standardError, .Pvalue = Double.NaN}
            Dim lower = Double.NaN, upper = Double.NaN
            If Double.IsNaN(estimate) OrElse Double.IsInfinity(estimate) Then
                result.strSpecialInformation = "Unavailable: coefficient is undefined."
            ElseIf standardError <= 0.0 OrElse Double.IsNaN(standardError) OrElse Double.IsInfinity(standardError) Then
                result.strSpecialInformation = "Unavailable: a positive asymptotic standard error is required."
            Else
                Dim z = estimate / standardError
                ' The two-sided standard normal tail equals Q(1/2, z^2/2).
                result.Pvalue = StatisticalSpecialFunctions.UpperIncompleteGamma(0.5, 0.5 * z * z)
                lower = estimate - critical * standardError
                upper = estimate + critical * standardError
                result.strSpecialInformation = lower.ToString("0.#########", CultureInfo.CurrentCulture) & " to " &
                                               upper.ToString("0.#########", CultureInfo.CurrentCulture)
            End If
            Return New OrdinalAssociationMeasure(id, label, result, lower, upper, alpha)
        End Function

    End Module
End Namespace
