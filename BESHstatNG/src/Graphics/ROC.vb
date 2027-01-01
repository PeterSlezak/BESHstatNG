Option Explicit On
Imports BESHStatNG.Core
Imports System.Drawing
Imports Microsoft.Office
Imports Microsoft.Office.Interop.Excel

Namespace graphics

    ''' <summary>
    ''' Implements ROC (Receiver Operating Characteristic) analysis for a binary
    ''' classifier with one continuous marker.  
    ''' 
    ''' The class:
    ''' <list type="bullet">
    '''   <item><description>Computes ROC curve points (sensitivity vs. 1 − specificity)</description></item>
    '''   <item><description>Computes Wilcoxon (Mann–Whitney) AUC</description></item>
    '''   <item><description>Computes the standard error of AUC</description></item>
    '''   <item><description>Tests H₀: AUC = 0.5 with a normal approximation</description></item>
    '''   <item><description>Builds a (1 − α) AUC confidence interval</description></item>
    '''   <item><description>Prepares cut‑off, sensitivity, and specificity tables</description></item>
    '''   <item><description>Draws ROC curve in Excel</description></item>
    ''' </list>
    ''' 
    ''' Convention:
    ''' <list type="bullet">
    '''   <item><description><c>data(0)</c> = marker values in the “patient”/positive group</description></item>
    '''   <item><description><c>data(1)</c> = marker values in the “control”/negative group</description></item>
    ''' </list>
    ''' 
    ''' AUC and its standard error follow:
    ''' <para>
    ''' Hanley &amp; McNeil (1982), "The Meaning and Use of the Area under a Receiver
    ''' Operating Characteristic (ROC) Curve", Radiology 143:29–36.
    ''' </para>
    ''' 
    ''' External dependencies:
    ''' <list type="bullet">
    '''   <item><description><c>ConcatArrays</c> — concatenates vectors</description></item>
    '''   <item><description><c>PNorm</c>, <c>NormSInv</c> — normal CDF and its inverse</description></item>
    '''   <item><description><c>ConfidenceIntervalResult</c> — container for CI</description></item>
    '''   <item><description><c>ResultTable</c> — tabular output</description></item>
    '''   <item><description>Excel interop (<c>Worksheet</c>, <c>Chart</c>)</description></item>
    ''' </list>
    ''' </summary>
    Public Class ROC
        ''' <summary>
        ''' Input data arrays:
        ''' <list type="bullet">
        '''   <item><description><c>data(0)</c> = patient/positive group</description></item>
        '''   <item><description><c>data(1)</c> = control/negative group</description></item>
        ''' </list>
        ''' </summary>
        Private data()() As Double

        ''' <summary>Optional variable names for labeling.</summary>
        Private varNames() As String

        ''' <summary>Area under the ROC curve (AUC).</summary>
        Private pAUC As Double

        ''' <summary>Standard error of AUC.</summary>
        Private pseAUC As Double

        ''' <summary>Two‑sided p‑value for H₀: AUC = 0.5.</summary>
        Private pPvalue As Double

        ''' <summary>Cut‑off values between distinct marker values.</summary>
        Private parCutOff() As Double

        ''' <summary>Sensitivity at each cut‑off.</summary>
        Private parSensitivity() As Double

        ''' <summary>Specificity at each cut‑off.</summary>
        Private parSpecificity() As Double

        ''' <summary>1 − specificity (false positive rate) for ROC plotting.</summary>
        Private par1minusSpec() As Double

        ''' <summary>Confidence interval for AUC.</summary>
        Private pCI As ConfidenceIntervalResult

        Private Property pdelongSE As Double
        Private Property pdelongCI As ConfidenceIntervalResult

        ''' <summary>
        ''' Initializes the ROC analysis object.
        ''' </summary>
        ''' <param name="x">
        ''' Jagged array of two groups:
        ''' <list type="bullet">
        '''   <item><description><c>x(0)</c> = patient/positive group</description></item>
        '''   <item><description><c>x(1)</c> = control/negative group</description></item>
        ''' </list>
        ''' </param>
        ''' <param name="varNames">Optional variable names for labeling output.</param>
        Sub New(x()() As Double, varNames() As String)
            'id 0 = patient data; id 1 = control group data
            Me.data = x
            Me.varNames = varNames
        End Sub

        ''' <summary>
        ''' Wraps ROC results into formatted tables:
        ''' <list type="bullet">
        '''   <item><description>Overall ROC summary (AUC, DeLong and Hanley–McNeil confidence intervals, standard errors, and p-value)</description></item>
        '''   <item><description>Cut-off table (cut-off, sensitivity, specificity)</description></item>
        ''' </list>
        ''' 
        ''' External dependency:
        ''' <list type="bullet">
        '''   <item><description><c>ResultTable</c></description></item>
        ''' </list>
        ''' </summary>
        Public Function wrapResults() As List(Of ResultTable)
            Dim out = New List(Of ResultTable), t = New ResultTable

            t.SetBody({{"Wilcoxon AUC", Me.pAUC},
                        {"DeLong " & Me.pdelongCI.CIlabel, Me.pdelongCI.strConfidenceInterval(CIformat.LL_to_UL)},
                        {"DeLong Standard error", Me.pdelongSE},
                        {"Hanley–McNeil " & Me.pCI.CIlabel, Me.pCI.strConfidenceInterval(CIformat.LL_to_UL)},
                        {"Hanley–McNeil Standard error", Me.pseAUC},
                        {"Two-sided p-value (AUC different from 0.5)", Me.pPvalue}})
            t.AddPvalueCellToFormat(6, 2)
            t.AddHeaderTopRow({"Receiver Operating Characteristic (ROC) Curve", ""})
            out.Add(t)

            t = New ResultTable
            Dim cutoffs(Me.parCutOff.Length - 1, 2) As Object
            For i = 0 To Me.parCutOff.Length - 1
                cutoffs(i, 0) = parCutOff(i)
                cutoffs(i, 1) = parSensitivity(i)
                cutoffs(i, 2) = parSpecificity(i)
            Next
            t.SetBody(cutoffs)
            t.AddHeaderTopRow({"Cut-Off", "Sensitivity", "Specificity"})
            out.Add(t)

            Return out
        End Function

        ''' <summary>
        ''' Computes the ROC curve, Wilcoxon AUC, Hanley–McNeil and DeLong standard errors,
        ''' a two-sided test of H₀: AUC = 0.5, and confidence intervals at level <c>1 - alpha</c>.
        ''' 
        ''' Steps:
        ''' <list type="number">
        '''   <item><description>Concatenate patient and control data and sort by marker value.</description></item>
        '''   <item><description>Define cut-offs as midpoints between successive distinct values
        '''     (last cut-off above the maximum).</description></item>
        '''   <item><description>For each cut-off, compute sensitivity and specificity.</description></item>
        '''   <item><description>Compute Wilcoxon AUC using cumulated group counts (Mann–Whitney form).</description></item>
        '''   <item><description>Compute the Hanley–McNeil standard error and corresponding normal-approximation CI.</description></item>
        '''   <item><description>Compute the DeLong standard error and corresponding CI.</description></item>
        '''   <item><description>Compute the z-test for H₀: AUC = 0.5 and the associated two-sided p-value.</description></item>
        ''' </list>
        ''' 
        ''' External dependencies:
        ''' <list type="bullet">
        '''   <item><description><c>ConcatArrays</c></description></item>
        '''   <item><description><c>PNorm</c>, <c>NormSInv</c></description></item>
        '''   <item><description><c>ConfidenceIntervalResult</c></description></item>
        ''' </list>
        ''' </summary>
        ''' <param name="alpha">
        ''' Optional two-sided significance level used to construct the reported AUC confidence intervals.
        ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
        ''' </param>
        Public Sub compute(Optional alpha As Double = 0.05)
            'Reset the AUC accumulator for each call; preserve Hanley-before-DeLong state/error order.
            Dim result = RocDataCore.ComputeCurve(data, alpha, 0.0R)
            Dim series = New RocPlotSeriesData(result)
            pAUC = result.Auc
            pseAUC = result.StandardError
            pPvalue = result.PValue
            parCutOff = series.Cutoffs
            parSensitivity = series.Y
            parSpecificity = series.Specificity
            par1minusSpec = series.X
            pCI = result.Interval
            Me.DeLongSE(alpha)
        End Sub



        ''' <summary>
        ''' Computes DeLong's nonparametric standard error for the ROC AUC and stores
        ''' the corresponding confidence interval at level <c>1 - alpha</c>.
        ''' </summary>
        ''' <param name="alpha">
        ''' Optional two-sided significance level used to construct the DeLong AUC confidence interval.
        ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
        ''' </param>
        ''' <returns>
        ''' The DeLong standard error of the AUC.
        ''' </returns>
        ''' <exception cref="ArgumentNullException">
        ''' Thrown when data for patient/controls is <c>Nothing</c>.
        ''' </exception>
        ''' <exception cref="ArgumentException">
        ''' Thrown when either group has fewer than 2 observations (variance estimation requires at least two per group).
        ''' </exception>
        ''' <remarks>
        ''' <para><b>AUC (Wilcoxon / Mann–Whitney):</b></para>
        ''' <para>
        ''' Let <c>X = {X_i}</c> be patient values (<c>i=1..m</c>) and <c>Y = {Y_j}</c> be control values (<c>j=1..n</c>).
        ''' Define the kernel
        ''' <c>phi(x,y) = 1</c> if <c>x &gt; y</c>, <c>0.5</c> if <c>x = y</c>, and <c>0</c> if <c>x &lt; y</c>.
        ''' Then
        ''' <c>AUC = (1/(m*n)) * Sum_i Sum_j phi(X_i, Y_j)</c>.
        ''' This equals the Mann–Whitney U statistic normalized by <c>m*n</c>.
        ''' </para>
        ''' <para><b>DeLong variance:</b></para>
        ''' <para>
        ''' DeLong's method treats AUC as a U-statistic and estimates its variance via "influence values"
        ''' for each observation:
        ''' <c>V_i = (1/n) * Sum_j phi(X_i, Y_j)</c> for patients, and
        ''' <c>W_j = (1/m) * Sum_i phi(X_i, Y_j)</c> for controls.
        ''' The variance is then
        ''' <c>Var(AUC) = Var(V)/m + Var(W)/n</c>,
        ''' where <c>Var(V)</c> and <c>Var(W)</c> are sample variances of the vectors <c>{V_i}</c> and <c>{W_j}</c>.
        ''' </para>
        ''' <para><b>Ties:</b></para>
        ''' <para>
        ''' This implementation uses midranks (average ranks within tied blocks) when computing
        ''' the equivalent DeLong influence values. This is consistent with the AUC definition
        ''' that credits ties as 0.5 and yields tie-safe variance estimates in practice.
        ''' </para>
        ''' <para><b>Reference:</b> DeLong ER, DeLong DM, Clarke-Pearson DL (1988).
        ''' "Comparing the areas under two or more correlated receiver operating characteristic curves."
        ''' <i>Biometrics</i>.</para>
        ''' </remarks>
        Private Function DeLongSE(Optional alpha As Double = 0.05) As Double
            Dim result = RocDataCore.ComputeDeLong(data, alpha)
            pdelongSE = result.DeLongStandardError
            pdelongCI = result.DeLongInterval
            Return pdelongSE
        End Function


        ''' <summary>
        ''' Creates an ROC curve plot in Excel based on previously computed
        ''' sensitivity and 1 − specificity arrays.
        ''' 
        ''' The chart includes:
        ''' <list type="bullet">
        '''   <item><description>ROC curve (sensitivity vs. 1 − specificity)</description></item>
        '''   <item><description>Diagonal reference line from (0,0) to (1,1)</description></item>
        '''   <item><description>Proper axis scaling (0 to 1 on both axes)</description></item>
        '''   <item><description>Axis titles and chart title</description></item>
        ''' </list>
        ''' 
        ''' External dependency:
        ''' <list type="bullet">
        '''   <item><description>Excel interop (<c>Worksheet</c>, <c>Chart</c>)</description></item>
        ''' </list>
        ''' </summary>
        ''' <param name="ws">Worksheet where the ROC plot will be created.</param>
        Public Sub addROCplot(ws As Worksheet)
            RenderOwnedChart(Function() ws.Shapes.AddChart(Width:=300,Height:=270))
        End Sub

        Friend Sub RenderOwnedChart(create As Func(Of Object))
            Dim owned As Object=Nothing
            Try
                owned=create()
                RenderAllocatedChart(owned)
            Catch
                If owned IsNot Nothing Then
                    Try : owned.Delete() : Catch : End Try
                End If
                Throw
            End Try
        End Sub

        Friend Sub ReplaySeries(bind As BindRegressionChartSeries)
            Dim series = PlotSeries()
            bind(1, XlChartType.xlXYScatterLines, "ROC curve", series.X, series.Y)
            bind(2, XlChartType.xlXYScatterLines, "Chance diagonal", series.ReferenceX, series.ReferenceY)
        End Sub

        Friend Sub RenderAllocatedChart(owned As Object)
            Dim chart As Object = owned.Chart
            With owned
                With .Chart
                    .ChartType = XlChartType.xlXYScatterLines

                    'delete extra series
                    Do Until .SeriesCollection.Count = 0
                        .SeriesCollection(1).Delete
                    Loop

                    ReplaySeries(Sub(index, kind, name, x, y)
                                    chart.SeriesCollection.NewSeries()
                                    Dim target As Object = chart.SeriesCollection(index)
                                    target.XValues = x
                                    target.Values = y
                                    target.Name = name
                                End Sub)
                    With .SeriesCollection(1)
                        .Format.Line.Weight = 1.5
                        .MarkerStyle = 8
                        .MarkerSize = 5
                        .Border.Color = RGB(100, 100, 100)
                        .MarkerForegroundColor = RGB(100, 100, 100)
                        .MarkerBackgroundColor = RGB(100, 100, 100)
                    End With
                    With .Axes(XlAxisType.xlValue)
                        .MinimumScale = 0
                        .MaximumScale = 1
                        .CrossesAt = 0
                        .MajorUnit = 0.2
                        .MajorGridlines.Delete
                    End With
                    With .Axes(XlAxisType.xlCategory)
                        .TickLabelPosition = XlTickLabelPosition.xlTickLabelPositionLow
                        .MajorTickMark = XlTickMark.xlTickMarkOutside
                        .MaximumScale = 1
                        .MinimumScale = 0
                        .CrossesAt = 0
                        .MajorUnit = 0.2
                        .MajorGridlines.Delete
                    End With

                    .HasLegend=True
                        .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).HasTitle = False
                        .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).HasTitle = True
                        .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).AxisTitle.text = "Sensitivity"
                        .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).HasTitle = False
                        .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).HasTitle = True
                        .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).AxisTitle.text = "1 - Specificity"
                        .HasTitle = False
                        .HasTitle = True
                        .ChartTitle.Text = "ROC curve (diagonal = chance)"

                    With .SeriesCollection(2)
                        .MarkerStyle = -4142
                        .Border.Color = RGB(0, 0, 0)
                        With .Format.Line
                            .Visible = True
                            .Weight = 1.25
                        End With
                        .Format.Fill.Visible = False
                    End With
                End With
                ChartAccessibility.Apply(ChartDescription(),Sub(value) owned.AlternativeText=value)
            End With
        End Sub

        Private Function ClassLabel(index As Integer,fallback As String) As String
            Return If(varNames IsNot Nothing AndAlso index<varNames.Length AndAlso Not String.IsNullOrWhiteSpace(varNames(index)),varNames(index),fallback)
        End Function

        Friend Function ChartDescription() As String
            Return Global.BESHStatNG.Excel.Common.ChartSemanticDescription.Create("ROC curve","1 - Specificity (false-positive probability)","Sensitivity (true-positive probability)",
                "Higher marker values indicate positive class. Positive group: " & ClassLabel(0,"group 1") & "; negative group: " & ClassLabel(1,"group 2") &
                ". Chance diagonal is a reference, not a significance threshold. The curve has no confidence band and does not display the AUC confidence intervals.")
        End Function

        ''' <summary>Copy-safe coordinates from the current compatibility state.
        ''' Does not compute statistics or create native objects.</summary>
        Public Function PlotSeries() As RocPlotSeriesData
            Return New RocPlotSeriesData(par1minusSpec, parSensitivity, parCutOff, parSpecificity)
        End Function

    End Class
End Namespace
