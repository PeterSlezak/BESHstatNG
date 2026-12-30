Option Explicit On

Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.distributions


Namespace parametric

    ''' <summary>
    ''' Numeric data used to draw a multiple-comparison confidence-interval plot.
    ''' This is kept separate from the formatted ResultTable output so plotting does
    ''' not depend on parsing locale-specific display strings.
    ''' </summary>
    Public Class MultipleComparisonPlotData
        Public Property ProcedureName As String
        Public Property Alpha As Double
        Public Property Labels As String()
        Public Property Estimates As Double()
        Public Property LowerLimits As Double()
        Public Property UpperLimits As Double()
    End Class

    Public Module Parametric
        Private Function StudentizedCriticalForMcp(alpha As Double, degreesOfFreedom As Double, groups As Double,
                                                   Optional repeatedMeasures As Boolean = False) As Double
            Dim fault As Integer = 0
            Dim value As Double = If(repeatedMeasures,
                RepeatedMeasuresCriticalCache.Solve(alpha, degreesOfFreedom, CInt(groups), fault),
                Global.BESHStatNG.Core.distributions.StudentizedRangeCriticalValue(alpha, degreesOfFreedom, groups, fault))
            If fault <> 0 OrElse Double.IsNaN(value) OrElse Double.IsInfinity(value) OrElse value <= 0.0 Then
                Throw New ArithmeticException("Studentized-range critical value is unavailable within the required numerical precision.")
            End If
            Return value
        End Function

        Private Function StudentizedTailForMcp(q As Double, degreesOfFreedom As Double, groups As Double,
                                                Optional workspace As StudentizedRangeIntegration.RepeatedMeasuresWorkspace = Nothing) As Double
            Dim fault As Integer = 0
            Dim value As Double = Global.BESHStatNG.Core.distributions.StudentizedRangeUpperTail(q, degreesOfFreedom, groups, fault, workspace)
            If fault <> 0 OrElse Double.IsNaN(value) OrElse Double.IsInfinity(value) OrElse value < 0.0 OrElse value > 1.0 Then
                Throw New ArithmeticException("Studentized-range probability is unavailable within the required numerical precision.")
            End If
            Return value
        End Function


        Private Function AppendColumns(left(,) As Object, right(,) As Object) As Object(,)
            If left.GetUpperBound(0) <> right.GetUpperBound(0) Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("Invalid input array dimensions"))
            End If

            Dim output(left.GetUpperBound(0), left.GetUpperBound(1) + right.GetUpperBound(1) + 1) As Object

            For rowIndex As Integer = 0 To left.GetUpperBound(0)
                For columnIndex As Integer = 0 To left.GetUpperBound(1)
                    output(rowIndex, columnIndex) = left(rowIndex, columnIndex)
                Next
            Next

            For rowIndex As Integer = 0 To right.GetUpperBound(0)
                For columnIndex As Integer = 0 To right.GetUpperBound(1)
                    output(rowIndex, left.GetUpperBound(1) + 1 + columnIndex) = right(rowIndex, columnIndex)
                Next
            Next

            Return output
        End Function

        Private Function GetRow(matrix(,) As Double, rowIndex As Integer) As Double()
            Dim output(matrix.GetUpperBound(1)) As Double
            For columnIndex As Integer = 0 To matrix.GetUpperBound(1)
                output(columnIndex) = matrix(rowIndex, columnIndex)
            Next
            Return output
        End Function

        Friend Function BuildMcpCiFootnote(alpha As Double) As String
            Return "Confidence interval level = " & ((1.0 - alpha) * 100.0).ToString("0.##") & "% (alpha = " & alpha.ToString("0.####") & ")."
        End Function

        ''' <summary>
        ''' Implements a two‑way nested ANOVA model of the form:
        ''' 
        '''     Y_ijk = μ + A_i + B_j(i) + ε_ijk
        ''' 
        ''' where factor B is nested within factor A. The class computes:
        ''' <list type="bullet">
        '''   <item><description>Sum of squares for Groups (A)</description></item>
        '''   <item><description>Sum of squares for Subgroups within Groups (B(A))</description></item>
        '''   <item><description>Residual sum of squares</description></item>
        '''   <item><description>Degrees of freedom, mean squares, F‑tests</description></item>
        '''   <item><description>Satterthwaite‑adjusted F‑test (optional)</description></item>
        '''   <item><description>Variance‑component estimates and percentages</description></item>
        ''' </list>
        ''' 
        ''' The class also detects whether the design is balanced and returns
        ''' formatted <c>ResultTable</c> objects for reporting.
        ''' </summary>
        Public Class TwoWayNestedANOVA
            Private data(,) As Object
            Private varNames() As String
            Private parGroupS() As String
            Private parSubGroupS() As String
            Private parRes() As Double
            Private parGroupID() As String 'unique group categories
            Private parGroupFrq() As Integer 'group category counts
            Private parSubGroupID() As String 'unique subgroup categories
            Private parSubGroupFrq() As Integer 'subgroup category counts
            Private pANOVAtable(3, 5) As Object
            Private pANOVAtabSW(3, 4) As Object
            Private pbBalanced As Boolean = False
            Private pNestedScientificStatus As String = "NOT_COMPUTED"

            ''' <summary>
            ''' Indicates whether the nested ANOVA design is balanced. A design is
            ''' considered balanced when:
            ''' <list type="bullet">
            '''   <item><description>All groups have equal sample sizes</description></item>
            '''   <item><description>All subgroups have equal sample sizes</description></item>
            '''   <item><description>All subgroup‑within‑group cells have equal frequencies</description></item>
            ''' </list>
            ''' </summary>
            Public ReadOnly Property balancedDesign() As Boolean
                Get
                    Return Me.pbBalanced
                End Get
            End Property

            ''' <summary>
            ''' Initializes the nested ANOVA model using a 3‑column data matrix:
            ''' <list type="bullet">
            '''   <item><description>Column 0: Group factor (A)</description></item>
            '''   <item><description>Column 1: Subgroup factor nested within A (B(A))</description></item>
            '''   <item><description>Column 2: Response variable</description></item>
            ''' </list>
            ''' The constructor:
            ''' <list type="bullet">
            '''   <item><description>Sorts the data by group and subgroup</description></item>
            '''   <item><description>Extracts factor levels and response values</description></item>
            '''   <item><description>Computes frequency distributions for A and B(A)</description></item>
            ''' </list>
            ''' </summary>
            ''' <param name="x">Data matrix (n × 3).</param>
            ''' <param name="varNames">Variable names for reporting.</param>
            Public Sub New(x(,) As Object, varNames() As String)

                Me.data = x
                Me.varNames = varNames
                Global.BESHStatNG.Core.DataManagement.RowArrayUtilities.SortRows(Me.data, "0,A,1,A", 0, Me.data.GetUpperBound(0)) 'sort by 1st and 2nd column
                ReDim parGroupS(Me.data.GetUpperBound(0)), parSubGroupS(Me.data.GetUpperBound(0)), parRes(Me.data.GetUpperBound(0))

                For i = 0 To data.GetUpperBound(0)
                    Me.parGroupS(i) = data(i, 0)
                    Me.parSubGroupS(i) = data(i, 1)
                    Me.parRes(i) = data(i, 2)
                Next

                Me.freq(Me.parGroupS, Me.parGroupID, Me.parGroupFrq)
                Me.freq(Me.parSubGroupS, Me.parSubGroupID, Me.parSubGroupFrq) 'get subgroup categories
            End Sub

            ''' <summary>
            ''' Wraps the computed ANOVA results into a list of <c>ResultTable</c> objects.
            ''' Produces:
            ''' <list type="bullet">
            '''   <item><description>Main ANOVA table with variance‑component percentages</description></item>
            '''   <item><description>Satterthwaite‑adjusted ANOVA table (if applicable)</description></item>
            ''' </list>
            ''' </summary>
            ''' <returns>A list of formatted <c>ResultTable</c> instances.</returns>
            Public Function wrapResults() As List(Of ResultTable)
                Dim out = New List(Of ResultTable)
                Dim t = New ResultTable
                t.SetBody(Me.pANOVAtable)
                t.AddPvalueToFormat(5)
                Dim aCaption As String = "Between Groups"
                If Me.pNestedScientificStatus.StartsWith("UNCALIBRATED_", StringComparison.Ordinal) Then
                    aCaption = "Between Groups (uncalibrated MS ratio; A P unavailable)"
                ElseIf Me.pNestedScientificStatus.StartsWith("UNAVAILABLE_", StringComparison.Ordinal) Then
                    aCaption = "Between Groups (A inference unavailable)"
                End If
                t.AddHeaderLeftRow({aCaption, "Subgroups within Groups", "Within SubGroups", "Total"})
                t.AddHeaderTopRow({"Source of Variation", "SS", "df", "MS", "F", "P-value", "Variance Compontent %"})
                out.Add(t)

                Dim t2 = New ResultTable
                If Convert.ToDouble(Me.pANOVAtabSW(0, 3)) = -99.0R Then
                    t2.SetBody({{"Not Applicable"}})
                Else
                    t2.SetBody(Me.pANOVAtabSW)
                    t2.AddPvalueToFormat(5)
                    t2.AddHeaderLeftRow({"Between Groups", "Subgroups within Groups", "Within SubGroups", "Total"})
                    t2.AddHeaderTopRow({"Source of Variation", "SS", "df", "MS", "F", "P-value"})
                End If
                out.Add(t2)

                Return out
            End Function

            ''' <summary>
            ''' Computes distinct category values and their frequencies for a factor.
            ''' Uses LINQ grouping to extract:
            ''' <list type="bullet">
            '''   <item><description>Distinct factor levels</description></item>
            '''   <item><description>Counts per level</description></item>
            ''' </list>
            ''' </summary>
            ''' <param name="x">Factor vector.</param>
            ''' <param name="DistinctValues">Output array of unique factor levels.</param>
            ''' <param name="counts">Output array of frequencies.</param>
            Private Sub freq(x() As String, ByRef DistinctValues() As String, ByRef counts() As Integer)
                'get the frequency of the 1st column
                Dim grouped = From itm In x
                              Group itm By itm Into Group
                              Select itm, count = Group.Count()

                ' Convert to arrays
                DistinctValues = grouped.Select(Function(g) g.itm).ToArray()
                counts = grouped.Select(Function(g) g.count).ToArray()
            End Sub

            ''' <summary>
            ''' Performs the full two‑way nested ANOVA computation, including:
            ''' <list type="bullet">
            '''   <item><description>Grand mean and total sum of squares</description></item>
            '''   <item><description>Group (A) means and SS_A</description></item>
            '''   <item><description>Subgroup‑within‑group means and SS_B(A)</description></item>
            '''   <item><description>Residual sum of squares</description></item>
            '''   <item><description>Degrees of freedom and mean squares</description></item>
            '''   <item><description>F‑tests for A and B(A)</description></item>
            '''   <item><description>Balanced‑design detection</description></item>
            '''   <item><description>Satterthwaite approximation for mixed‑model F‑tests</description></item>
            '''   <item><description>Variance‑component estimation:
            '''       <list type="bullet">
            '''         <item><description>σ²_A (between groups)</description></item>
            '''         <item><description>σ²_B(A) (between subgroups within groups)</description></item>
            '''         <item><description>σ²_Error (within subgroups)</description></item>
            '''       </list>
            '''     </description></item>
            '''   <item><description>Percentage contribution of each variance component</description></item>
            ''' </list>
            ''' </summary>
            ''' <returns>
            ''' A 2D Object array representing the main ANOVA table:
            ''' <c>{SS, df, MS, F, p‑value, variance‑component %}</c>.
            ''' </returns>
            Public Function compute() As Object(,)

                'ANOVA table
                Dim SSgroup As Double

                Dim arAll(data.GetUpperBound(0), 2) As Double
                Dim grandMean As Double = Me.parRes.Average()
                Dim SStot As Double = DevSq(Me.parRes)

                Dim bMeans = New Dictionary(Of String, Double)
                Dim aMeans = New Dictionary(Of String, Double)
                ' Compute means per B
                For Each b In Me.parSubGroupID
                    Dim indices = Me.parSubGroupS.Select(Function(s, i) If(s = b, i, -1)).Where(Function(i) i >= 0)
                    bMeans(b) = indices.Average(Function(i) Me.parRes(i))
                Next

                ' Compute means per A
                For Each a In Me.parGroupID
                    Dim indices = Me.parGroupS.Select(Function(g, i) If(g = a, i, -1)).Where(Function(i) i >= 0)
                    aMeans(a) = indices.Average(Function(i) Me.parRes(i))
                Next
                ' Compute Group SS - SS_A
                For Each a In Me.parGroupID
                    Dim n = Me.parGroupS.Where(Function(kk) kk = a).Count()
                    SSgroup += n * (aMeans(a) - grandMean) ^ 2
                Next

                ' Compute SS_B(A)
                Dim ssBA As Double = 0
                Dim dfBA As Integer = 0
                For Each b In Me.parSubGroupID
                    Dim indices = Me.parSubGroupS.Select(Function(s, i) If(s = b, i, -1)).Where(Function(i) i >= 0).ToList()
                    Dim n = indices.Count
                    Dim a = Me.parGroupS(indices(0)) ' get parent A
                    Dim diff = bMeans(b) - aMeans(a)
                    ssBA += n * diff * diff
                    dfBA += 1
                Next

                ' Compute MS_B(A)
                dfBA -= Me.parGroupID.Length
                Dim msBA As Double = ssBA / dfBA

                ' Compute SS_Error
                Dim ssError As Double = 0
                For i = 0 To Me.parRes.Length - 1
                    Dim b = Me.parSubGroupS(i)
                    ssError += (Me.parRes(i) - bMeans(b)) ^ 2
                Next

                ' Compute MS_Error
                Dim dfError As Integer = Me.parRes.Length - Me.parSubGroupID.Length
                Dim msError As Double = ssError / dfError

                ' Compute F = MS_BA / MS_Error
                Dim F As Double = msBA / msError

                ' Build crosstab dictionary: (group, subgroup) → count
                Dim crosstab = New Dictionary(Of String, Dictionary(Of String, Integer))()
                For i = 0 To Me.parGroupS.Length - 1
                    Dim g = Me.parGroupS(i)
                    Dim s = Me.parSubGroupS(i)
                    If Not crosstab.ContainsKey(g) Then crosstab(g) = New Dictionary(Of String, Integer)()
                    If Not crosstab(g).ContainsKey(s) Then crosstab(g)(s) = 0
                    crosstab(g)(s) += 1
                Next
                Dim outFrq2D(crosstab.Sum(Function(g) g.Value.Count) - 1) As Integer
                Dim ii As Integer = 0
                For Each g In crosstab.Keys.OrderBy(Function(k) k)
                    For Each s In crosstab(g).Keys.OrderBy(Function(k) k)
                        outFrq2D(ii) = crosstab(g)(s)
                        ii += 1
                    Next
                Next

                If outFrq2D.GetLength(0) <> parSubGroupID.GetLength(0) Then
                    CoreServices.Errors.LogAndThrow(New ApplicationException("Error: Factor is not nested. The same 'nested' factor category occured in multiple group factor categories."))
                End If

                'test if balanced design
                If outFrq2D.Min() = outFrq2D.Max() And Me.parGroupFrq.Min() = Me.parGroupFrq.Max() And Me.parSubGroupFrq.Min() = Me.parSubGroupFrq.Max() Then
                    Me.pbBalanced = True
                End If

                Dim SSsubwgroup As Double = SStot - SSgroup - ssError
                Dim DFgroup As Integer = Me.parGroupID.Length - 1
                Dim DFtot As Integer = Me.parSubGroupFrq.Sum() - 1
                Dim MSgroup As Double = SSgroup / DFgroup

                'sum of squares
                pANOVAtable(0, 0) = SSgroup : pANOVAtable(1, 0) = SSsubwgroup : pANOVAtable(2, 0) = ssError : pANOVAtable(3, 0) = SStot
                pANOVAtabSW(0, 0) = SSgroup : pANOVAtabSW(1, 0) = SSsubwgroup : pANOVAtabSW(2, 0) = ssError : pANOVAtabSW(3, 0) = SStot
                'DF
                pANOVAtable(0, 1) = DFgroup : pANOVAtable(1, 1) = dfBA : pANOVAtable(2, 1) = dfError : pANOVAtable(3, 1) = DFtot
                pANOVAtabSW(0, 1) = DFgroup : pANOVAtabSW(1, 1) = dfBA : pANOVAtabSW(2, 1) = dfError : pANOVAtabSW(3, 1) = DFtot
                'mean squares
                pANOVAtable(0, 2) = MSgroup : pANOVAtable(1, 2) = msBA : pANOVAtable(2, 2) = msError
                pANOVAtabSW(0, 2) = MSgroup : pANOVAtabSW(1, 2) = msBA : pANOVAtabSW(2, 2) = msError
                'F statistics
                pANOVAtable(0, 3) = MSgroup / msBA : pANOVAtable(1, 3) = F
                pANOVAtabSW(0, 3) = -99 : pANOVAtabSW(1, 3) = F
                'p-values
                pANOVAtable(0, 4) = Global.BESHStatNG.Core.distributions.F_RT(pANOVAtable(0, 3), DFgroup, dfBA) : pANOVAtable(1, 4) = Global.BESHStatNG.Core.distributions.F_RT(F, dfBA, dfError)
                pANOVAtabSW(0, 4) = -9 : pANOVAtabSW(1, 4) = Global.BESHStatNG.Core.distributions.F_RT(F, dfBA, dfError)

                ' ISOLATED_PROPOSAL_NOT_CURRENT_PRODUCT: exact owner policy choice required.
                Dim countsByGroup As Integer()() = Me.parGroupID.Select(Function(g) crosstab(g).Values.ToArray()).ToArray()
                Me.pNestedScientificStatus = NestedAnovaScienceProposal.Apply(Me.pANOVAtable, Me.pANOVAtabSW, Me.parGroupFrq, countsByGroup)

                Return pANOVAtable
            End Function

        End Class


        ''' <summary>
        ''' Implements a classical one‑way ANOVA model for comparing means across
        ''' multiple independent groups:
        ''' 
        '''     Y_ij = μ + A_i + ε_ij
        ''' 
        ''' where A_i is the fixed effect of group i. The class computes:
        ''' <list type="bullet">
        '''   <item><description>Between‑group and within‑group sums of squares</description></item>
        '''   <item><description>Degrees of freedom, mean squares, F‑statistic, p‑value</description></item>
        '''   <item><description>Welch’s heteroscedastic ANOVA (optional)</description></item>
        '''   <item><description>Multiple‑comparison procedures:
        '''       <list type="bullet">
        '''         <item><description>Fisher’s LSD</description></item>
        '''         <item><description>Bonferroni‑adjusted LSD</description></item>
        '''         <item><description>Tukey–Kramer</description></item>
        '''         <item><description>Games–Howell</description></item>
        '''       </list>
        '''     </description></item>
        ''' </list>
        ''' 
        ''' The class outputs formatted <c>ResultTable</c> objects suitable for reporting.
        ''' </summary>
        Public Class OneWayANOVA
            Private data()() As Double
            Private varNames() As String
            Private pNs() As Integer
            Private pNoGroups As Integer
            Private ANOVAtable(,) As Object
            Private groupMoments As OneWayGroupMoments()
            Private residualDf As Integer
            Private residualMse As Double

            Friend ReadOnly Property ClassicalResidual As (DegreesOfFreedom As Double, MeanSquareError As Double)
                Get
                    Return (residualDf, residualMse)
                End Get
            End Property
            Private WANOVA As TestResult = Nothing
            Private MCP_LSD(,) As Object = Nothing
            Private MCP_Bonferroni(,) As Object = Nothing
            Private MCP_Tukey(,) As Object = Nothing
            Private MCP_GamesHowell(,) As Object = Nothing
            Private MCP_LSD_Alpha As Double = 0.05
            Private MCP_Bonferroni_Alpha As Double = 0.05
            Private MCP_Tukey_Alpha As Double = 0.05
            Private MCP_GamesHowell_Alpha As Double = 0.05
            Private MCP_LSD_PlotData As MultipleComparisonPlotData = Nothing
            Private MCP_Bonferroni_PlotData As MultipleComparisonPlotData = Nothing
            Private MCP_Tukey_PlotData As MultipleComparisonPlotData = Nothing
            Private MCP_GamesHowell_PlotData As MultipleComparisonPlotData = Nothing
            Private MCP_GamesHowell_Unavailable As GamesHowellUnavailableException = Nothing

            Public ReadOnly Property FisherLSDPlotData As MultipleComparisonPlotData
                Get
                    Return MCP_LSD_PlotData
                End Get
            End Property

            Public ReadOnly Property BonferroniPlotData As MultipleComparisonPlotData
                Get
                    Return MCP_Bonferroni_PlotData
                End Get
            End Property

            Public ReadOnly Property TukeyKramerPlotData As MultipleComparisonPlotData
                Get
                    Return MCP_Tukey_PlotData
                End Get
            End Property

            Public ReadOnly Property GamesHowellPlotData As MultipleComparisonPlotData
                Get
                    Return MCP_GamesHowell_PlotData
                End Get
            End Property

            Private Function BuildMcpPlotData(arDiffs(,) As Object,
                                              count As Integer,
                                              procedureName As String,
                                              alpha As Double) As MultipleComparisonPlotData
                Dim plotData = New MultipleComparisonPlotData With {
                        .ProcedureName = procedureName,
                        .Alpha = alpha
                    }
                Dim labels(count - 1) As String
                Dim estimates(count - 1) As Double
                Dim lowerLimits(count - 1) As Double
                Dim upperLimits(count - 1) As Double

                'Chart labels alone receive identity disambiguation. Tables, raw
                'contrasts and all interval calculations keep their existing values.
                Dim groupNamesSeen As New Global.System.Collections.Generic.HashSet(Of String)(Global.System.StringComparer.Ordinal)
                Dim captionsSeen As New Global.System.Collections.Generic.HashSet(Of String)(Global.System.StringComparer.Ordinal)
                Dim ambiguousLabels As Boolean = False
                For Each name As String In varNames
                    If Not groupNamesSeen.Add(If(name, String.Empty)) Then ambiguousLabels = True
                Next
                For i As Integer = 0 To count - 1
                    labels(i) = varNames(Convert.ToInt32(arDiffs(i, 3))) & " vs. " & varNames(Convert.ToInt32(arDiffs(i, 4)))
                    If Not captionsSeen.Add(labels(i)) Then ambiguousLabels = True
                    estimates(i) = Convert.ToDouble(arDiffs(i, 1))
                    lowerLimits(i) = Convert.ToDouble(arDiffs(i, 6))
                    upperLimits(i) = Convert.ToDouble(arDiffs(i, 7))
                Next
                If ambiguousLabels Then
                    For i As Integer = 0 To count - 1
                        Dim firstGroup As Integer = Convert.ToInt32(arDiffs(i, 3))
                        Dim secondGroup As Integer = Convert.ToInt32(arDiffs(i, 4))
                        labels(i) = varNames(firstGroup) & " [group " & (firstGroup + 1).ToString(Global.System.Globalization.CultureInfo.InvariantCulture) & "] vs. " &
                            varNames(secondGroup) & " [group " & (secondGroup + 1).ToString(Global.System.Globalization.CultureInfo.InvariantCulture) & "]"
                    Next
                End If
                plotData.Labels = labels
                plotData.Estimates = estimates
                plotData.LowerLimits = lowerLimits
                plotData.UpperLimits = upperLimits
                Return plotData
            End Function

            ''' <summary>
            ''' Initializes the one‑way ANOVA model with grouped numeric data.
            ''' </summary>
            ''' <param name="x">
            ''' A jagged array where each element <c>x(i)</c> contains all observations
            ''' from group i.
            ''' </param>
            ''' <param name="varNames">Names of the groups for reporting.</param>
            Public Sub New(x()() As Double, varNames() As String)
                Me.data = x
                Me.varNames = varNames
                If x.GetLength(0) <> varNames.Length Then CoreServices.Errors.LogAndThrow(New ArgumentException("Number of groups and variable names should be the same."))
                If x.GetLength(0) < 2 Then CoreServices.Errors.LogAndThrow(New ArgumentException("At least two groups are expected."))

                pNoGroups = x.Length
                ReDim pNs(pNoGroups - 1)
                For i = 0 To pNoGroups - 1
                    pNs(i) = x(i).Length
                Next
            End Sub

            ''' <summary>
            ''' Wraps the ANOVA results and all available multiple‑comparison procedures
            ''' into a list of <c>ResultTable</c> objects. 
            ''' </summary>
            ''' <remarks>
            ''' <para>
            ''' If Welch’s ANOVA has been computed, the main ANOVA table is expanded to
            ''' include Welch’s adjusted degrees of freedom, F‑statistic, and p‑value.
            ''' </para>
            ''' <para>
            ''' Additional tables are included only if their corresponding MCP matrices
            ''' (<c>MCP_LSD</c>, <c>MCP_Bonferroni</c>, <c>MCP_Tukey</c>,
            ''' <c>MCP_GamesHowell</c>) have been computed. MCP tables that report confidence intervals also include a footnote
            ''' indicating the confidence interval level derived from the alpha used
            ''' when that MCP table was created.
            ''' </para>
            ''' </remarks>
            ''' <returns>A list of formatted <c>ResultTable</c> objects.</returns>
            Public Function wrapResults() As List(Of ResultTable)
                Dim out = New List(Of ResultTable)
                Dim t = New ResultTable
                Dim anTable = New ResultTable

                If Me.WANOVA Is Nothing Then
                    anTable.SetBody(Me.ANOVAtable)
                    anTable.AddPvalueToFormat(5)
                    anTable.AddHeaderLeftRow({"Between Groups", "Within Groups", "Total"})
                    anTable.AddHeaderTopRow({"Source of Variation", "SS", "df", "MS", "F", "P-value"})
                Else
                    anTable.SetBody(AppendColumns(Me.ANOVAtable,
                                                        {{Me.WANOVA.DF1, Me.WANOVA.TestStatistics1, Me.WANOVA.Pvalue},
                                                         {"", "", ""},
                                                         {"", "", ""}}))
                    anTable.AddPvalueToFormat(5)
                    anTable.AddPvalueToFormat(8)
                    anTable.AddHeaderLeftRow({"Between Groups", "Within Groups", "Total"})
                    anTable.AddHeaderTopRow({"Source of Variation", "SS", "df", "MS", "F", "P-value", "Welch DF Error", "Welch F", "Welch P-value"})
                End If
                out.Add(anTable)

                If MCP_LSD IsNot Nothing Then
                    t = New ResultTable
                    t.SetBody(Me.MCP_LSD)
                    t.AddPvalueToFormat(5)
                    t.AddHeaderTopRow({"Fisher's LSD multiple comparisons", "Mean difference (CI)", "SE difference", "t", "P-value"})
                    t.AddFootnote(BuildMcpCiFootnote(Me.MCP_LSD_Alpha))
                    out.Add(t)
                End If

                If MCP_Bonferroni IsNot Nothing Then
                    t = New ResultTable
                    t.SetBody(Me.MCP_Bonferroni)
                    t.AddPvalueToFormat(5)
                    t.AddHeaderTopRow({"Bonferroni adjusted multiple comparisons", "Mean difference (CI)", "SE difference", "t", "P-value"})
                    t.AddFootnote(BuildMcpCiFootnote(Me.MCP_Bonferroni_Alpha) & " Bonferroni-adjusted critical values were used.")
                    out.Add(t)
                End If

                If MCP_Tukey IsNot Nothing Then
                    t = New ResultTable
                    t.SetBody(Me.MCP_Tukey)
                    t.AddPvalueToFormat(5)
                    t.AddHeaderTopRow({"Tukey-Kramer multiple comparisons", "Mean difference (CI)", "SE difference", "q", "P-value"})
                    t.AddFootnote(BuildMcpCiFootnote(Me.MCP_Tukey_Alpha))
                    out.Add(t)
                End If

                If MCP_GamesHowell IsNot Nothing Then
                    t = New ResultTable
                    t.SetBody(Me.MCP_GamesHowell)
                    t.AddPvalueToFormat(6)
                    t.AddHeaderTopRow({"Games-Howell multiple comparisons", "Mean difference (CI)", "SE difference", "q", "DF", "P-value"})
                    t.AddFootnote(BuildMcpCiFootnote(Me.MCP_GamesHowell_Alpha))
                    t.AddFootnote("Bounded Games-Howell numerical route: direct studentized-range survival, fractional Welch DF; unavailable outside the declared numerical/work domain. No additional multiplicity correction.")
                    out.Add(t)
                End If

                If MCP_GamesHowell_Unavailable IsNot Nothing Then
                    Dim reason = MCP_GamesHowell_Unavailable
                    t = New ResultTable
                    t.SetBody(New Object(,) {{"Availability", "Unavailable"},
                        {"Reason", reason.SafeReason}, {"Diagnostic code", reason.DiagnosticCode},
                        {"Checked work", reason.WorkUsed}, {"Work limit", reason.WorkLimit},
                        {"Policy", "Bounded Games-Howell numerical/work policy; no partial pair grid."}})
                    t.AddHeaderTopRow({"Games-Howell status", "Value"})
                    out.Add(t)
                End If

                Return out
            End Function

            ''' <summary>
            ''' Performs the classical one‑way ANOVA computation, including:
            ''' <list type="bullet">
            '''   <item><description>Total sum of squares</description></item>
            '''   <item><description>Between‑group sum of squares</description></item>
            '''   <item><description>Within‑group (error) sum of squares</description></item>
            '''   <item><description>Degrees of freedom and mean squares</description></item>
            '''   <item><description>F‑statistic and p‑value</description></item>
            ''' </list>
            ''' </summary>
            ''' <returns>
            ''' A 2D Object array representing the ANOVA table:
            ''' <c>{SS, df, MS, F, p‑value}</c>.
            ''' </returns>
            Public Function compute() As Object(,)
                Dim out(2, 4) As Object
                Dim moments = data.Select(AddressOf OneWayGroupMoments.Summarize).ToArray()
                Dim n = pNs.Sum()
                Dim offsets(pNoGroups - 1) As Double
                Dim grandOffset As New OneWaySum
                For i = 0 To pNoGroups - 1
                    offsets(i) = moments(i).Difference(moments(0))
                    grandOffset.Add(offsets(i) * (CDbl(pNs(i)) / n))
                Next
                Dim between As New OneWaySquares
                For i = 0 To pNoGroups - 1
                    between.Add(offsets(i) - grandOffset.Value, pNs(i))
                Next
                Dim SSb = between.Value
                Dim SSerr = OneWayGroupMoments.WithinSum(moments.Select(Function(g) g.WithinSse))
                Dim SStot = SSb + SSerr
                Dim DFb = pNoGroups - 1
                Dim DFerr = pNs.Sum(Function(size) size - 1)
                Dim DFtot = n - 1
                Dim MSb = SSb / DFb
                Dim MSerr = SSerr / DFerr
                Dim F = MSb / MSerr
                If Not Dunnett.Finite(SStot) OrElse (SSb > 0 AndAlso MSb = 0) OrElse
                    (SSerr > 0 AndAlso MSerr = 0) OrElse (MSerr > 0 AndAlso Not Dunnett.Finite(F)) Then
                    Throw New ArithmeticException("The classical one-way ANOVA sums of squares, mean squares or F statistic are outside the representable range.")
                End If
                Dim Pvalue = Global.BESHStatNG.Core.distributions.F_RT(F, DFb, DFerr)

                'output
                out(0, 0) = SSb : out(0, 1) = DFb : out(0, 2) = MSb : out(0, 3) = F : out(0, 4) = Pvalue 'Between groups
                out(1, 0) = SSerr : out(1, 1) = DFerr : out(1, 2) = MSerr 'Within groups
                out(2, 0) = SStot : out(2, 1) = DFtot 'Total
                ANOVAtable = out
                groupMoments = moments
                residualDf = DFerr
                residualMse = MSerr
                Return out
            End Function

            ''' <summary>
            ''' Computes Welch’s heteroscedastic one‑way ANOVA, which does not assume
            ''' equal variances across groups. This method estimates:
            ''' <list type="bullet">
            '''   <item><description>Group means and variances</description></item>
            '''   <item><description>Welch weights</description></item>
            '''   <item><description>Adjusted degrees of freedom</description></item>
            '''   <item><description>Welch F‑statistic</description></item>
            '''   <item><description>Corresponding p‑value</description></item>
            ''' </list>
            ''' </summary>
            ''' <returns>
            ''' A <c>TestResult</c> object containing Welch’s F‑statistic, degrees of
            ''' freedom, and p‑value.
            ''' </returns>
            Public Function WelshANOVA() As TestResult
                Dim arMean(pNoGroups - 1) As Double, arVariance(pNoGroups - 1) As Double, arWeight(pNoGroups - 1) As Double
                Dim grandMean As Double, b As Double, Num As Double
                Dim n As Integer = pNs.Sum()
                Dim arData(n - 1) As Double

                'rewrite data into 1D array and compute Means and Variances for each group
                Dim ii As Integer = 0
                For i = 0 To pNoGroups - 1
                    Dim arTemp() As Double = data(i)
                    For j = 0 To pNs(i) - 1
                        arData(ii) = data(i)(j)
                        ii += 1
                    Next
                    If pNs(i) > 1 Then arVariance(i) = variance(arTemp)
                    arMean(i) = arTemp.Average()
                    If arVariance(i) <> 0 Then arWeight(i) = pNs(i) / arVariance(i)
                    grandMean += arMean(i) * arWeight(i)
                Next
                grandMean = grandMean / arWeight.Sum()

                For i = 0 To pNoGroups - 1
                    Num += (arWeight(i) * ((arMean(i) - grandMean) ^ 2))
                    b += (1.0 / (pNs(i) - 1)) * (1.0 - (arWeight(i) / arWeight.Sum())) ^ 2
                Next
                Dim DFb As Integer = pNoGroups - 1
                Dim DFerr As Double = ((pNoGroups * pNoGroups) - 1) / (3.0 * b)
                Dim MSerr As Double = Num / DFb
                Dim a As Double = (2 * (pNoGroups - 2)) / ((pNoGroups * pNoGroups) - 1)

                'Test statistic and P-value
                Dim F As Double = MSerr / (1.0 + a * b)
                Dim Pvalue As Double = 1.0 - Global.BESHStatNG.Core.distributions.F_CDF(F, DFb, DFerr)

                'Prepare outputs
                WANOVA = New TestResult
                WANOVA.DF1 = DFerr
                WANOVA.TestStatistics1 = F
                WANOVA.Pvalue = Pvalue
                Return WANOVA
            End Function

            ''' <summary>
            ''' Performs Fisher’s Least Significant Difference (LSD) post-hoc test for
            ''' all pairwise group comparisons. Optionally applies a Bonferroni
            ''' adjustment to the pairwise p-values and to the critical value used for
            ''' the reported confidence intervals.
            ''' </summary>
            ''' <param name="bBonferroni">
            ''' If True, applies Bonferroni-adjusted p-values and Bonferroni-adjusted
            ''' critical values for the reported confidence intervals.
            ''' </param>
            ''' <param name="alpha">
            ''' Optional two-sided significance level used to construct the reported confidence intervals.
            ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
            ''' </param>
            ''' <returns>
            ''' A 2D Object array containing, in natural pair-generation order:
            ''' <list type="bullet">
            '''   <item><description>Group comparison label</description></item>
            '''   <item><description>Mean difference with confidence interval</description></item>
            '''   <item><description>t-statistic</description></item>
            '''   <item><description>Adjusted or unadjusted p-value</description></item>
            ''' </list>
            ''' </returns>
            Public Function FisherLSD(Optional bBonferroni As Boolean = False,
                                      Optional alpha As Double = 0.05) As Object(,)
                ' Fisher's least significant difference (LSD) post hoc test after 1-way ANOVA
                ' or Bonferroni correction if bBonferroni = True
                ValidateAlpha(alpha)
                Dim out(,) As Object
                Dim nContrasts As Integer = (pNoGroups * (pNoGroups - 1)) / 2
                ReDim out(nContrasts - 1, 4)

                Dim arDiffs(nContrasts - 1, 7) As Object
                Dim DFerr As Double = residualDf
                Dim MSerr As Double = residualMse

                Dim ii As Integer = 0
                For i = 0 To pNoGroups - 1
                    For j = i + 1 To pNoGroups - 1
                        Dim diff As Double = groupMoments(i).Difference(groupMoments(j))
                        Dim se As Double = Math.Sqrt(MSerr) * Math.Sqrt(1.0 / pNs(i) + 1.0 / pNs(j))
                        Dim tStat As Double = diff / se
                        Dim rawP As Double = Global.BESHStatNG.Core.distributions.T_2T(Math.Abs(tStat), DFerr)
                        Dim pVal As Double
                        Dim tCrit As Double

                        If bBonferroni Then
                            pVal = rawP * nContrasts
                            If pVal > 1.0 Then pVal = 1.0
                            tCrit = Global.BESHStatNG.Core.distributions.T_Inv_2T(alpha / nContrasts, DFerr)
                        Else
                            pVal = rawP
                            tCrit = Global.BESHStatNG.Core.distributions.T_Inv_2T(alpha, DFerr)
                        End If

                        arDiffs(ii, 0) = se
                        arDiffs(ii, 1) = diff
                        arDiffs(ii, 2) = tStat
                        arDiffs(ii, 3) = i
                        arDiffs(ii, 4) = j
                        arDiffs(ii, 5) = pVal
                        arDiffs(ii, 6) = diff - tCrit * se
                        arDiffs(ii, 7) = diff + tCrit * se
                        ii += 1
                    Next
                Next

                For i = 0 To ii - 1
                    out(i, 0) = varNames(Convert.ToInt32(arDiffs(i, 3))) & " vs. " & varNames(Convert.ToInt32(arDiffs(i, 4)))
                    out(i, 1) = Convert.ToSingle(arDiffs(i, 1)) & " (" & Convert.ToSingle(arDiffs(i, 6)) & " to " & Convert.ToSingle(arDiffs(i, 7)) & ")"
                    out(i, 2) = Convert.ToString(Convert.ToSingle(arDiffs(i, 0)))
                    out(i, 3) = Convert.ToString(Convert.ToSingle(arDiffs(i, 2)))
                    out(i, 4) = Convert.ToDouble(arDiffs(i, 5))
                Next

                If bBonferroni Then
                    Me.MCP_Bonferroni = out
                    Me.MCP_Bonferroni_Alpha = alpha
                    Me.MCP_Bonferroni_PlotData = BuildMcpPlotData(arDiffs, ii, "Bonferroni", alpha)
                Else
                    Me.MCP_LSD = out
                    Me.MCP_LSD_Alpha = alpha
                    Me.MCP_LSD_PlotData = BuildMcpPlotData(arDiffs, ii, "Fisher's LSD", alpha)
                End If

                Return out
            End Function

            ''' <summary>
            ''' Performs the Tukey–Kramer multiple-comparison test for unequal sample
            ''' sizes.
            ''' </summary>
            ''' <param name="alpha">
            ''' Optional two-sided significance level used to construct the reported confidence intervals.
            ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
            ''' </param>
            ''' <returns>
            ''' A 2D Object array containing comparison labels, mean differences with
            ''' confidence intervals, standard errors of the differences, Q-statistics, and p-values.
            ''' </returns>
            ''' <remarks>
            ''' Pairwise comparisons are returned in natural pair-generation order and
            ''' are not sorted by effect size or p-value.
            ''' </remarks>
            Public Function TukeyKramer(Optional alpha As Double = 0.05) As Object(,)
                ' Tukey-Kramer post hoc test after 1-way ANOVA
                ValidateAlpha(alpha)
                Dim out(,) As Object
                Dim iFault As Integer = 0
                Dim nContrasts As Integer = (pNoGroups * (pNoGroups - 1)) / 2
                ReDim out(nContrasts - 1, 4)

                Dim arDiffs(nContrasts - 1, 7) As Object
                Dim MSerr As Double = residualMse

                Dim df As Integer = residualDf
                Dim Qcrit As Double = StudentizedCriticalForMcp(alpha, Convert.ToDouble(df), Convert.ToDouble(pNoGroups))

                Dim ii As Integer = 0
                For i = 0 To pNoGroups - 1
                    For j = i + 1 To pNoGroups - 1
                        Dim diff As Double = groupMoments(i).Difference(groupMoments(j))
                        Dim seDiff As Double = Math.Sqrt(MSerr) * Math.Sqrt(1.0 / pNs(i) + 1.0 / pNs(j))
                        Dim seQ As Double = seDiff / Math.Sqrt(2.0)
                        Dim qStat As Double = Math.Abs(diff) / seQ
                        Dim pVal As Double = StudentizedTailForMcp(qStat, Convert.ToDouble(df), Convert.ToDouble(pNoGroups))
                        Dim margin As Double = Qcrit * seQ

                        arDiffs(ii, 0) = seDiff
                        arDiffs(ii, 1) = diff
                        arDiffs(ii, 2) = qStat
                        arDiffs(ii, 3) = i
                        arDiffs(ii, 4) = j
                        arDiffs(ii, 5) = pVal
                        arDiffs(ii, 6) = diff - margin
                        arDiffs(ii, 7) = diff + margin
                        ii += 1
                    Next
                Next

                For i = 0 To ii - 1
                    out(i, 0) = varNames(Convert.ToInt32(arDiffs(i, 3))) & " vs. " & varNames(Convert.ToInt32(arDiffs(i, 4)))
                    out(i, 1) = Convert.ToSingle(arDiffs(i, 1)) & " (" & Convert.ToSingle(arDiffs(i, 6)) & " to " & Convert.ToSingle(arDiffs(i, 7)) & ")"
                    out(i, 2) = Convert.ToString(Convert.ToSingle(arDiffs(i, 0)))
                    out(i, 3) = Convert.ToString(Convert.ToSingle(arDiffs(i, 2)))
                    out(i, 4) = Convert.ToDouble(arDiffs(i, 5))
                Next

                Me.MCP_Tukey = out
                Me.MCP_Tukey_Alpha = alpha
                Me.MCP_Tukey_PlotData = BuildMcpPlotData(arDiffs, ii, "Tukey-Kramer", alpha)
                Return out
            End Function

            ''' <summary>
            ''' Performs the Games–Howell post-hoc test, which is robust to unequal
            ''' variances and unequal sample sizes.
            ''' </summary>
            ''' <param name="alpha">
            ''' Optional two-sided significance level used to construct the reported confidence intervals.
            ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
            ''' </param>
            ''' <returns>
            ''' A 2D Object array containing comparison labels, mean differences with
            ''' confidence intervals, standard errors of the differences, Q-statistics, degrees of freedom, and p-values.
            ''' </returns>
            ''' <remarks>
            ''' Pairwise comparisons are returned in natural pair-generation order and
            ''' are not sorted by effect size or p-value.
            ''' </remarks>
            Public Function GamesHowell(Optional alpha As Double = 0.05) As Object(,)
                ' A failed/cancelled retry must not expose a previous GH table or plot.
                Me.MCP_GamesHowell = Nothing
                Me.MCP_GamesHowell_PlotData = Nothing
                Me.MCP_GamesHowell_Unavailable = Nothing
                ValidateAlpha(alpha)
                Try
                    ' Invalid whole data must not be masked by a method-domain limit.
                    If data Is Nothing OrElse data.Length < 2 OrElse
                        data.Any(Function(g) g Is Nothing OrElse g.Length = 0 OrElse
                            g.Any(Function(x) Double.IsNaN(x) OrElse Double.IsInfinity(x))) Then
                        Throw New ArgumentException("Games-Howell requires nonempty finite groups.")
                    End If
                    If data IsNot Nothing AndAlso (data.Length > 32 OrElse
                        data.Any(Function(g) g IsNot Nothing AndAlso (g.Length < 2 OrElse g.Length > 10001)) OrElse
                        data.Where(Function(g) g IsNot Nothing).Sum(Function(g) CLng(g.Length)) > 100000) Then
                        Throw New GamesHowellUnavailableException(GamesHowellUnavailableReason.UnsupportedDesign,
                            "Games-Howell group design outside the bounded domain.")
                    End If
                    ' One detached bounded calculation; publish table and plot together.
                    Dim packet As GamesHowellBounded.Packet = GamesHowellBounded.Compute(data, alpha)
                    Dim count As Integer = packet.Pairs.Count
                    Dim output(count - 1, 5) As Object, arDiffs(count - 1, 8) As Object
                    Dim culture As System.Globalization.CultureInfo = System.Globalization.CultureInfo.CurrentCulture
                    For row As Integer = 0 To count - 1
                        Dim pair As GamesHowellBounded.Pair = packet.Pairs(row)
                        arDiffs(row, 0) = pair.StandardError : arDiffs(row, 1) = pair.Difference : arDiffs(row, 2) = pair.Q
                        arDiffs(row, 3) = pair.I : arDiffs(row, 4) = pair.J : arDiffs(row, 5) = pair.P
                        arDiffs(row, 6) = pair.Lower : arDiffs(row, 7) = pair.Upper : arDiffs(row, 8) = pair.DegreesOfFreedom
                        output(row, 0) = varNames(pair.I) & " vs. " & varNames(pair.J)
                        output(row, 1) = pair.Difference.ToString("G17", culture) & " (" & pair.Lower.ToString("G17", culture) & " to " & pair.Upper.ToString("G17", culture) & ")"
                        output(row, 2) = pair.StandardError.ToString("G17", culture)
                        output(row, 3) = pair.Q.ToString("G17", culture)
                        output(row, 4) = pair.DegreesOfFreedom.ToString("G17", culture)
                        output(row, 5) = pair.P
                    Next
                    Dim plot = BuildMcpPlotData(arDiffs, count, "Games-Howell", alpha)
                    Me.MCP_GamesHowell = output
                    Me.MCP_GamesHowell_Alpha = alpha
                    Me.MCP_GamesHowell_PlotData = plot
                    Return output
                Catch ex As GamesHowellUnavailableException
                    Me.MCP_GamesHowell_Unavailable = ex
                    Throw
                End Try
            End Function
        End Class


        ''' <summary>
        ''' Implements a one‑way repeated‑measures ANOVA (RM‑ANOVA) model of the form:
        ''' 
        '''     Y_ij = μ + A_j + S_i + ε_ij
        ''' 
        ''' where:
        ''' <list type="bullet">
        '''   <item><description>A_j is the fixed effect of treatment j (columns)</description></item>
        '''   <item><description>S_i is the random effect of subject/block i (rows)</description></item>
        '''   <item><description>ε_ij is the residual error</description></item>
        ''' </list>
        ''' 
        ''' The class computes:
        ''' <list type="bullet">
        '''   <item><description>Between‑treatments SS, df, MS, F, p‑value</description></item>
        '''   <item><description>Between‑subjects SS, df, MS, F, p‑value</description></item>
        '''   <item><description>Residual SS, df, MS</description></item>
        '''   <item><description>Greenhouse–Geisser and Huynh–Feldt sphericity corrections</description></item>
        '''   <item><description>Tukey–Kramer RM post‑hoc tests (with and without sphericity)</description></item>
        ''' </list>
        ''' 
        ''' Results are returned as formatted <c>ResultTable</c> objects.
        ''' </summary>
        Public Class OneWayRmANOVA

            Private data(,) As Double
            Private varNames() As String
            Private NoGroups As Integer
            Private NoBlocks As Integer
            Private ANOVAtable(,) As Object
            Private HuyhnFeldtTest As TestResult = Nothing
            Private GreenhouseGeisserTest As TestResult = Nothing
            Private TuekyRM2(,) As Object = Nothing
            Private TukeyOut(,) As Object = Nothing
            Private TuekyRM2Alpha As Double = 0.05
            Private TukeyOutAlpha As Double = 0.05
            Private pairedTukeyProbabilities As Double()
            Private pooledTukeyProbabilities As Double()
            Private correctionData(,) As Double
            Private greenhouseGeisserEpsilon As Double?

            ''' <summary>
            ''' Initializes the repeated‑measures ANOVA model.
            ''' </summary>
            ''' <param name="x">
            ''' A 2D matrix where:
            ''' <list type="bullet">
            '''   <item><description>Rows = subjects/blocks</description></item>
            '''   <item><description>Columns = repeated‑measure conditions</description></item>
            ''' </list>
            ''' </param>
            ''' <param name="strNames">Names of the repeated‑measure conditions.</param>
            Public Sub New(x(,) As Double, strNames() As String)
                Me.data = x
                Me.varNames = strNames
                Me.NoBlocks = data.GetLength(0) ' number of blocks (rows)
                Me.NoGroups = data.GetLength(1) ' number of treatments (columns)
            End Sub

            ''' <summary>
            ''' Wraps the RM‑ANOVA results and all available sphericity‑corrected
            ''' statistics and post‑hoc tests into a list of <c>ResultTable</c> objects.
            ''' MCP tables that report confidence intervals also include a footnote
            ''' indicating the confidence interval level derived from the alpha used
            ''' when that MCP table was created.
            ''' </summary>
            ''' <remarks>
            ''' <para>
            ''' Depending on which corrections were computed (Greenhouse–Geisser,
            ''' Huynh–Feldt, or both), the ANOVA table is expanded to include:
            ''' <list type="bullet">
            '''   <item><description>Epsilon estimates</description></item>
            '''   <item><description>Corrected p‑values</description></item>
            ''' </list>
            ''' </para>
            ''' 
            ''' <para>
            ''' Post‑hoc tables are included only if their corresponding matrices
            ''' (<c>TuekyRM2</c>, <c>TukeyOut</c>) have been computed.
            ''' </para>
            ''' </remarks>
            ''' <returns>A list of formatted <c>ResultTable</c> objects.</returns>
            Public Function wrapResults() As List(Of ResultTable)
                Return WrapRepeatedResults(typedProbabilities:=False)
            End Function

            ''' <summary>Report with unrounded, numeric Tukey probabilities for typed spreadsheet hosts.</summary>
            Public Function WrapTypedResults() As List(Of ResultTable)
                Return WrapRepeatedResults(typedProbabilities:=True)
            End Function

            Private Function WrapRepeatedResults(typedProbabilities As Boolean) As List(Of ResultTable)
                Dim out = New List(Of ResultTable)
                Dim anTable = New ResultTable
                Dim body = ANOVAtable
                Dim headers As New List(Of String) From {"Source of Variation", "SS", "df", "MS", "F", "P-value"}
                Dim probabilityColumns As New List(Of Integer) From {5}
                If GreenhouseGeisserTest IsNot Nothing Then
                    body = AppendCorrection(body, GreenhouseGeisserTest)
                    headers.AddRange({"Epsilon Greenhouse - Geisser", "P-value GG"})
                    probabilityColumns.Add(body.GetLength(1))
                End If
                If HuyhnFeldtTest IsNot Nothing Then
                    body = AppendCorrection(body, HuyhnFeldtTest)
                    headers.AddRange({"Raw epsilon Huynh-Feldt (applied at most 1)", "P-value HF"})
                    probabilityColumns.Add(body.GetLength(1))
                End If
                anTable.SetBody(body)
                anTable.AddHeaderLeftRow({"Between Groups(columns)", "Between Subjects(rows)", "Residual(error)", "Total"})
                anTable.AddHeaderTopRow(headers.ToArray())
                For Each column In probabilityColumns
                    For row = 0 To body.GetLength(0) - 1
                        Dim probability = body(row, column - 1)
                        If TypeOf probability Is Double AndAlso IsProbability(CDbl(probability)) Then
                            anTable.AddPvalueCellToFormat(row + 1, column)
                        End If
                    Next
                Next
                out.Add(anTable)

                If TuekyRM2 IsNot Nothing Then
                    out.Add(WrapRepeatedTukey(TuekyRM2, pairedTukeyProbabilities, typedProbabilities, TuekyRM2Alpha,
                        "Tukey-Kramer multiple comparisons not assuming sphericity. Recommended"))
                End If

                If TukeyOut IsNot Nothing Then
                    out.Add(WrapRepeatedTukey(TukeyOut, pooledTukeyProbabilities, typedProbabilities, TukeyOutAlpha,
                        "Tukey-Kramer multiple comparisons assuming sphericity (using single pooled variance)"))
                End If

                Return out
            End Function

            Private Shared Function AppendCorrection(body As Object(,), correction As TestResult) As Object(,)
                Return AppendColumns(body, New Object(,) {
                    {FiniteCell(correction.TestStatistics1), FiniteCell(correction.Pvalue)}, {"", ""}, {"", ""}, {"", ""}})
            End Function

            Private Shared Function WrapRepeatedTukey(body As Object(,), probabilities As Double(), typedProbabilities As Boolean,
                                                      alpha As Double, title As String) As ResultTable
                Dim table As New ResultTable
                If typedProbabilities Then body = DirectCast(body.Clone(), Object(,))
                For row = 0 To probabilities.Length - 1
                    If Not IsProbability(probabilities(row)) Then Continue For
                    If typedProbabilities Then body(row, 3) = probabilities(row)
                Next
                table.SetBody(body)
                For row = 0 To probabilities.Length - 1
                    If IsProbability(probabilities(row)) Then table.AddPvalueCellToFormat(row + 1, 4)
                Next
                table.AddHeaderTopRow({title, "", "", ""})
                table.AddHeaderTopRow({"Comparison", "Mean difference (CI)", "q", "P-value"})
                table.AddFootnote(BuildMcpCiFootnote(alpha))
                Return table
            End Function

            Private Shared Function IsFinite(value As Double) As Boolean
                Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
            End Function

            Private Shared Function IsProbability(value As Double) As Boolean
                Return value >= 0.0R AndAlso value <= 1.0R
            End Function

            Private Shared Function FiniteCell(value As Double) As Object
                If Not IsFinite(value) Then Return Nothing
                Return value
            End Function

            ''' <summary>
            ''' Performs the classical one‑way repeated‑measures ANOVA, computing:
            ''' <list type="bullet">
            '''   <item><description>Total sum of squares</description></item>
            '''   <item><description>Between‑treatments SS (columns)</description></item>
            '''   <item><description>Between‑subjects SS (rows)</description></item>
            '''   <item><description>Residual SS</description></item>
            '''   <item><description>Degrees of freedom and mean squares</description></item>
            '''   <item><description>F‑tests and p‑values for treatments and subjects</description></item>
            ''' </list>
            ''' </summary>
            ''' <returns>
            ''' A 2D Object array representing the ANOVA table:
            ''' <c>{SS, df, MS, F, p‑value}</c>.
            ''' </returns>
            Public Function compute() As Object(,)
                Return ComputeTable(stabilizeResidual:=True)
            End Function

            ''' <summary>Mean squares for historical agreement estimators using the unreplicated ANOVA decomposition.</summary>
            Friend Function ComputeUnreplicatedMeanSquares() As Object(,)
                Return ComputeTable(stabilizeResidual:=False)
            End Function

            Private Function ComputeTable(stabilizeResidual As Boolean) As Object(,)
                If NoBlocks < 1 OrElse NoGroups < 2 Then Throw New ArgumentException("Repeated ANOVA requires complete subject rows and at least two treatments.")
                correctionData = Nothing
                greenhouseGeisserEpsilon = Nothing
                GreenhouseGeisserTest = Nothing : HuyhnFeldtTest = Nothing
                TuekyRM2 = Nothing : TukeyOut = Nothing
                pairedTukeyProbabilities = Nothing : pooledTukeyProbabilities = Nothing

                Dim SStot As Double, SSb As Double, SSsub As Double
                Dim arSMeans() As Double, arGMeans() As Double, arTemp() As Double

                ReDim arSMeans(NoBlocks - 1), arGMeans(NoGroups - 1)
                ReDim Me.ANOVAtable(3, 4)

                Dim n As Integer = data.Length()
                Dim DFtot As Integer = n - 1
                Dim DFb As Integer = NoGroups - 1
                Dim DFsub As Integer = NoBlocks - 1
                Dim DFerr As Integer = DFtot - DFb - DFsub
                Dim MeanTot As Double = data.Average2D()

                'compute groups means, between groups sum-of-squares, and totoal sum-of-sqares
                For i = 0 To NoGroups - 1
                    arTemp = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data, i)
                    For j = 0 To NoBlocks - 1
                        SStot += (arTemp(j) - MeanTot) ^ 2
                    Next
                    arGMeans(i) = arTemp.Average()
                    SSb += (arGMeans(i) - MeanTot) ^ 2
                Next
                SSb = SSb * NoBlocks

                'compute subject means and sum-of-squares
                For j = 0 To NoBlocks - 1
                    arTemp = GetRow(data, j)
                    arSMeans(j) = arTemp.Average()
                    SSsub += (arSMeans(j) - MeanTot) ^ 2
                Next
                SSsub = SSsub * NoGroups
                Dim SSerr As Double = SStot - SSb - SSsub
                ' Recover residual variation when subtracting the fitted sums of squares
                ' can lose it. The original decomposition remains unchanged elsewhere.
                If stabilizeResidual AndAlso DFerr > 0 AndAlso IsFinite(SStot) AndAlso
                    SSerr <= (SStot + SSb + SSsub) * (CDbl(n) + 4.0R) * 2.2204460492503131E-16R Then
                    SSerr = CenteredResidualSumOfSquares()
                End If

                'compute mean squares
                Dim MSb As Double = SSb / DFb
                Dim MSsub As Double = SSsub / DFsub
                Dim MSerr As Double = SSerr / DFerr

                'output
                ANOVAtable(0, 0) = FiniteCell(SSb) : ANOVAtable(0, 1) = DFb : ANOVAtable(0, 2) = FiniteCell(MSb)
                ANOVAtable(1, 0) = FiniteCell(SSsub) : ANOVAtable(1, 1) = DFsub : ANOVAtable(1, 2) = FiniteCell(MSsub)
                ANOVAtable(2, 0) = FiniteCell(SSerr) : ANOVAtable(2, 1) = DFerr : ANOVAtable(2, 2) = FiniteCell(MSerr)
                ANOVAtable(3, 0) = FiniteCell(SStot) : ANOVAtable(3, 1) = DFtot
                If DFerr > 0 AndAlso IsFinite(MSerr) AndAlso MSerr > 0.0R Then
                    SetOmnibusTest(0, MSb / MSerr, DFb, DFerr)
                    SetOmnibusTest(1, MSsub / MSerr, DFsub, DFerr)
                End If

                Return ANOVAtable
            End Function

            Private Sub SetOmnibusTest(row As Integer, statistic As Double, numeratorDf As Integer, residualDf As Integer)
                If Not IsFinite(statistic) OrElse statistic < 0.0R OrElse numeratorDf <= 0 Then Return
                Dim probability = Global.BESHStatNG.Core.distributions.F_RT(statistic, numeratorDf, residualDf)
                If Not IsProbability(probability) Then Return
                ANOVAtable(row, 3) = statistic
                ANOVAtable(row, 4) = probability
            End Sub

            Private Function CenteredResidualSumOfSquares() As Double
                ' Anchoring to the first subject and visit removes additive effects
                ' before centering, preserving small within-subject differences.
                Dim rowMeans(NoBlocks - 1), columnMeans(NoGroups - 1) As Double
                Dim grandMean As Double = 0.0R
                ReDim correctionData(NoBlocks - 1, NoGroups - 1)
                For row = 0 To NoBlocks - 1
                    For column = 0 To NoGroups - 1
                        Dim contrast = (data(row, column) - data(row, 0)) - (data(0, column) - data(0, 0))
                        correctionData(row, column) = contrast
                        rowMeans(row) += contrast / NoGroups
                        columnMeans(column) += contrast / NoBlocks
                        grandMean += contrast / data.Length
                    Next
                Next
                Dim residual As Double = 0.0R
                For row = 0 To NoBlocks - 1
                    For column = 0 To NoGroups - 1
                        Dim centered = (correctionData(row, column) - rowMeans(row)) - (columnMeans(column) - grandMean)
                        residual += centered * centered
                    Next
                Next
                Return residual
            End Function

            ''' <summary>
            ''' Computes the Greenhouse–Geisser sphericity correction for RM‑ANOVA.
            ''' </summary>
            ''' <remarks>
            ''' <para>
            ''' The method:
            ''' <list type="bullet">
            '''   <item><description>Computes the sample covariance matrix</description></item>
            '''   <item><description>Double‑centers it to estimate the population covariance</description></item>
            '''   <item><description>Extracts eigenvalues</description></item>
            '''   <item><description>Computes the GG epsilon</description></item>
            '''   <item><description>Adjusts numerator and denominator degrees of freedom</description></item>
            '''   <item><description>Computes the corrected p‑value</description></item>
            ''' </list>
            ''' </para>
            ''' </remarks>
            ''' <returns>A <c>TestResult</c> containing epsilon and corrected p‑value.</returns>
            Public Function GreenhouseGeisser() As TestResult
                Dim epsilon = RepeatedGreenhouseGeisserEpsilon()
                GreenhouseGeisserTest = CorrectedTreatmentTest(epsilon, epsilon)
                Return GreenhouseGeisserTest
            End Function

            ''' <summary>
            ''' Computes the Huynh–Feldt sphericity correction for RM‑ANOVA.
            ''' </summary>
            ''' <remarks>
            ''' <para>
            ''' Uses the Greenhouse–Geisser epsilon to compute the HF epsilon:
            ''' 
            '''     ε_HF = (N(k−1)ε_GG − 2) / ((k−1)(N − 1 − (k−1)ε_GG))
            ''' 
            ''' where:
            ''' <list type="bullet">
            '''   <item><description>N = number of subjects</description></item>
            '''   <item><description>k = number of repeated‑measure conditions</description></item>
            ''' </list>
            ''' </para>
            ''' </remarks>
            ''' <returns>A <c>TestResult</c> containing epsilon and corrected p‑value.</returns>
            Public Function HuyhnFeldt() As TestResult
                Dim epsilonGG = RepeatedGreenhouseGeisserEpsilon()
                Dim contrasts = NoGroups - 1
                Dim denominator = contrasts * (NoBlocks - 1 - contrasts * epsilonGG)
                Dim raw = If(denominator > 0.0R, (CDbl(NoBlocks) * contrasts * epsilonGG - 2.0R) / denominator, Double.NaN)
                Dim applied = If(NoGroups = 2 AndAlso epsilonGG = 1.0R, 1.0R,
                    If(IsFinite(raw) AndAlso raw > 0.0R, Math.Min(1.0R, raw), Double.NaN))
                HuyhnFeldtTest = CorrectedTreatmentTest(raw, applied)
                Return HuyhnFeldtTest
            End Function

            Private Function RepeatedGreenhouseGeisserEpsilon() As Double
                If ANOVAtable Is Nothing OrElse ANOVAtable(0, 3) Is Nothing Then Return Double.NaN
                If NoGroups = 2 Then Return 1.0R
                If greenhouseGeisserEpsilon.HasValue Then Return greenhouseGeisserEpsilon.Value

                Dim covariance = Global.BESHStatNG.Core.Matrix.MatrixStatisticsCore.SampleCovariance(If(correctionData, data))
                Dim centered = Global.BESHStatNG.Core.Matrix.MatrixStatisticsCore.DoubleCenter(covariance)
                For Each value As Double In centered
                    If Not IsFinite(value) Then Return Double.NaN
                Next
                If correctionData IsNot Nothing Then
                    greenhouseGeisserEpsilon = ScaledContrastEpsilon(centered)
                    Return greenhouseGeisserEpsilon.Value
                End If
                Dim eigenvalues = Global.BESHStatNG.Core.Matrix.MatrixStatisticsCore.EigenJk(centered).Eigenvalues
                Dim sum As Double = 0.0R, sumSquares As Double = 0.0R
                For i = 0 To eigenvalues.Length - 2
                    sum += eigenvalues(i)
                    sumSquares += eigenvalues(i) * eigenvalues(i)
                Next
                Dim epsilon = (sum * sum / sumSquares) / (NoGroups - 1)
                greenhouseGeisserEpsilon = If(IsFinite(epsilon) AndAlso epsilon > 0.0R, epsilon, Double.NaN)
                Return greenhouseGeisserEpsilon.Value
            End Function

            Private Shared Function ScaledContrastEpsilon(covariance As Double(,)) As Double
                ' For a symmetric contrast covariance, the trace and squared
                ' Frobenius norm equal the sum and squared sum of the eigenvalues.
                ' Scaling before either calculation preserves small positive covariance.
                Dim scale As Double = 0.0R
                For Each value As Double In covariance
                    scale = Math.Max(scale, Math.Abs(value))
                Next
                If scale = 0.0R Then Return Double.NaN

                Dim trace As Double = 0.0R, squaredNorm As Double = 0.0R
                Dim treatments = covariance.GetLength(0)
                For row = 0 To treatments - 1
                    trace += covariance(row, row) / scale
                    For column = 0 To treatments - 1
                        Dim normalized = covariance(row, column) / scale
                        squaredNorm += normalized * normalized
                    Next
                Next
                Dim epsilon = (trace * trace / squaredNorm) / (treatments - 1)
                Return If(IsFinite(epsilon) AndAlso epsilon > 0.0R, epsilon, Double.NaN)
            End Function

            Private Function CorrectedTreatmentTest(rawEpsilon As Double, appliedEpsilon As Double) As TestResult
                Dim result As New TestResult With {.TestStatistics1 = rawEpsilon, .TestStatistics2 = appliedEpsilon, .Pvalue = Double.NaN}
                If ANOVAtable Is Nothing OrElse ANOVAtable(0, 3) Is Nothing OrElse
                    Not IsFinite(appliedEpsilon) OrElse appliedEpsilon <= 0.0R Then Return result
                Dim treatmentDf = appliedEpsilon * CDbl(ANOVAtable(0, 1))
                Dim residualDf = appliedEpsilon * CDbl(ANOVAtable(2, 1))
                Dim probability = Global.BESHStatNG.Core.distributions.F_RT(CDbl(ANOVAtable(0, 3)), treatmentDf, residualDf)
                If IsProbability(probability) Then result.Pvalue = probability
                Return result
            End Function

            ''' <summary>
            ''' Performs the Tukey–Kramer post-hoc test for repeated-measures ANOVA
            ''' without assuming sphericity. This is the recommended RM post-hoc test.
            ''' </summary>
            ''' <param name="alpha">
            ''' Optional two-sided significance level used to construct the reported confidence intervals.
            ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
            ''' </param>
            ''' <returns>
            ''' A 2D Object array containing comparison labels, mean differences with
            ''' confidence intervals, Q-statistics, and p-values.
            ''' </returns>
            ''' <remarks>
            ''' Pairwise comparisons are returned in natural pair-generation order and
            ''' are not sorted by effect size or p-value.
            ''' </remarks>
            Public Function TukeyKramerRM2(Optional alpha As Double = 0.05) As Object(,)
                ValidateAlpha(alpha)
                Dim comparisonCount As Integer = NoGroups * (NoGroups - 1) \ 2
                ReDim TuekyRM2(comparisonCount - 1, 3), pairedTukeyProbabilities(comparisonCount - 1)
                Dim df As Integer = NoBlocks - 1
                Dim critical = If(df > 0, StudentizedCriticalForMcp(alpha, df, NoGroups, repeatedMeasures:=True), Double.NaN)
                Dim differences(NoBlocks - 1) As Double
                Dim workspace As New StudentizedRangeIntegration.RepeatedMeasuresWorkspace()
                Dim index As Integer = 0
                For first = 0 To NoGroups - 1
                    For second = first + 1 To NoGroups - 1
                        For subject = 0 To NoBlocks - 1
                            differences(subject) = data(subject, first) - data(subject, second)
                        Next
                        Dim difference = differences.Average()
                        Dim standardError = If(df > 0, stDev(differences) / Math.Sqrt(NoBlocks), Double.NaN)
                        Dim denominator = (1.0R / Math.Sqrt(2.0R)) * standardError
                        Dim margin = (critical / Math.Sqrt(2.0R)) * standardError
                        pairedTukeyProbabilities(index) = StoreTukeyComparison(TuekyRM2, index, first, second, difference, denominator, margin, df, workspace)
                        index += 1
                    Next
                Next
                TuekyRM2Alpha = alpha
                Return TuekyRM2
            End Function

            ''' <summary>
            ''' Performs the Tukey–Kramer post-hoc test for repeated-measures ANOVA
            ''' under the assumption of sphericity (single pooled residual variance).
            ''' </summary>
            ''' <param name="alpha">
            ''' Optional two-sided significance level used to construct the reported confidence intervals.
            ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
            ''' </param>
            ''' <returns>
            ''' A 2D Object array containing comparison labels, mean differences with
            ''' confidence intervals, Q-statistics, and p-values.
            ''' </returns>
            ''' <remarks>
            ''' Pairwise comparisons are returned in natural pair-generation order and
            ''' are not sorted by effect size or p-value.
            ''' </remarks>
            Public Function Tukey(Optional alpha As Double = 0.05) As Object(,)
                ValidateAlpha(alpha)
                Dim comparisonCount As Integer = NoGroups * (NoGroups - 1) \ 2
                ReDim TukeyOut(comparisonCount - 1, 3), pooledTukeyProbabilities(comparisonCount - 1)
                Dim means(NoGroups - 1) As Double
                For column = 0 To NoGroups - 1
                    means(column) = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data, column).Average()
                Next
                Dim df = (NoGroups - 1) * (NoBlocks - 1)
                Dim residualMS = If(ANOVAtable(2, 2) Is Nothing, Double.NaN, CDbl(ANOVAtable(2, 2)))
                Dim sampleFactor = 1.0R / NoBlocks + 1.0R / NoBlocks
                Dim denominator = Math.Sqrt(0.5R * residualMS * sampleFactor)
                Dim critical = If(df > 0 AndAlso IsFinite(denominator) AndAlso denominator > 0.0R,
                    StudentizedCriticalForMcp(alpha, df, NoGroups, repeatedMeasures:=True), Double.NaN)
                Dim margin = (critical / Math.Sqrt(2.0R)) * Math.Sqrt(residualMS) * Math.Sqrt(sampleFactor)
                Dim workspace As New StudentizedRangeIntegration.RepeatedMeasuresWorkspace()
                Dim index As Integer = 0
                For first = 0 To NoGroups - 1
                    For second = first + 1 To NoGroups - 1
                        pooledTukeyProbabilities(index) = StoreTukeyComparison(TukeyOut, index, first, second,
                            means(first) - means(second), denominator, margin, df, workspace)
                        index += 1
                    Next
                Next
                TukeyOutAlpha = alpha
                Return TukeyOut
            End Function

            Private Function StoreTukeyComparison(table As Object(,), row As Integer, first As Integer, second As Integer,
                                                  difference As Double, denominator As Double, margin As Double,
                                                  df As Integer, workspace As StudentizedRangeIntegration.RepeatedMeasuresWorkspace) As Double
                table(row, 0) = varNames(first) & " vs. " & varNames(second)
                If Not IsFinite(difference) Then Return Double.NaN
                table(row, 1) = TukeyDisplay(difference)
                If df <= 0 OrElse Not IsFinite(denominator) OrElse denominator <= 0.0R Then Return Double.NaN
                Dim q = Math.Abs(difference) / denominator
                If Not IsFinite(q) Then Return Double.NaN
                Dim probability = StudentizedTailForMcp(q, df, NoGroups, workspace)
                table(row, 2) = TukeyDisplay(q)
                table(row, 3) = TukeyDisplay(probability)
                Dim lower = difference - margin, upper = difference + margin
                If IsFinite(lower) AndAlso IsFinite(upper) Then
                    table(row, 1) = TukeyDisplay(difference) & " (" & TukeyDisplay(lower) & " to " & TukeyDisplay(upper) & ")"
                End If
                Return probability
            End Function

            Private Shared Function TukeyDisplay(value As Double) As String
                Dim rounded = Convert.ToSingle(value)
                Return If(Single.IsInfinity(rounded), Convert.ToString(value), Convert.ToString(rounded))
            End Function
        End Class



        ''' <summary>
        ''' Implements the classical two‑sample (unpaired) t‑test for comparing the
        ''' means of two independent groups. Computes:
        ''' <list type="bullet">
        '''   <item><description>Pooled‑variance t‑test (equal variances assumed)</description></item>
        '''   <item><description>Welch’s t‑test (unequal variances)</description></item>
        '''   <item><description>Degrees of freedom for both tests</description></item>
        '''   <item><description>Two‑sided p‑values</description></item>
        '''   <item><description>Mean‑difference confidence intervals</description></item>
        '''   <item><description>F‑test for equality of variances</description></item>
        ''' </list>
        ''' 
        ''' Results are returned as formatted <c>ResultTable</c> objects suitable for reporting.
        ''' </summary>
        Public Class UnpairedTtest
            Private data()() As Double
            Private varNames() As String
            Private TtestRes As TestResult
            Private diffCI As ConfidenceIntervalResult
            Private diffCIunq As ConfidenceIntervalResult
            Private SE As Double
            Private SEunq As Double

            ''' <summary>
            ''' Initializes the unpaired t‑test with two independent samples.
            ''' </summary>
            ''' <param name="x">
            ''' A jagged array where:
            ''' <list type="bullet">
            '''   <item><description><c>x(0)</c> contains all observations from group 1</description></item>
            '''   <item><description><c>x(1)</c> contains all observations from group 2</description></item>
            ''' </list>
            ''' </param>
            ''' <param name="varNames">Names of the two groups for reporting.</param>
            Public Sub New(x()() As Double, varNames() As String)
                If x Is Nothing OrElse x.Length <> 2 Then CoreServices.Errors.LogAndThrow(New ArgumentException("Two groups are expected for the Unpaired t-test"))
                If x(0) Is Nothing OrElse x(0).Length < 2 Then CoreServices.Errors.LogAndThrow(New ArgumentException("At least two values are expected in group 1"))
                If x(1) Is Nothing OrElse x(1).Length < 2 Then CoreServices.Errors.LogAndThrow(New ArgumentException("At least two values are expected in group 2"))

                Me.data = x
                Me.varNames = varNames
            End Sub

            ''' <summary>
            ''' Wraps the results of the unpaired t-test into two <c>ResultTable</c> objects:
            ''' one assuming equal variances (pooled t-test) and one assuming unequal
            ''' variances (Welch’s t-test).
            ''' </summary>
            ''' <remarks>
            ''' <para>
            ''' The first table contains:
            ''' <list type="bullet">
            '''   <item><description>Pooled standard error</description></item>
            '''   <item><description>Pooled t-statistic</description></item>
            '''   <item><description>Pooled degrees of freedom</description></item>
            '''   <item><description>Two-sided p-value</description></item>
            '''   <item><description>Mean difference with a confidence interval at the selected level</description></item>
            ''' </list>
            ''' </para>
            ''' 
            ''' <para>
            ''' The second table contains:
            ''' <list type="bullet">
            '''   <item><description>Welch standard error</description></item>
            '''   <item><description>Welch t-statistic</description></item>
            '''   <item><description>Welch degrees of freedom</description></item>
            '''   <item><description>Two-sided p-value</description></item>
            '''   <item><description>Mean difference with a confidence interval at the selected level</description></item>
            '''   <item><description>F-test p-value for equality of variances</description></item>
            ''' </list>
            ''' </para>
            ''' </remarks>
            ''' <returns>A list of <c>ResultTable</c> objects.</returns>
            Public Function wrapResults() As List(Of ResultTable)
                Dim out = New List(Of ResultTable)
                Dim t = New ResultTable
                t.SetBody({{"Combined SE", Me.SE},
                        {"t", Me.TtestRes.TestStatistics1},
                        {"df", Me.TtestRes.DF1},
                        {"Two sided p-value", Me.TtestRes.Pvalue},
                        {"mean diff (" & Me.diffCI.CIlabel & ")", Me.diffCI.strConfidenceInterval}})
                t.AddPvalueCellToFormat(4, 2)
                t.AddHeaderTopRow({"Unpaired T-test", ""})
                t.AddHeaderTopRow({"Assuming equal variance", ""})
                out.Add(t)

                t = New ResultTable
                t.SetBody({{"Combined SE", Me.SEunq},
                        {"t", Me.TtestRes.TestStatistics2},
                        {"df", Me.TtestRes.DF2},
                        {"Two sided p-value", Me.TtestRes.Pvalue2},
                        {"mean diff (" & Me.diffCIunq.CIlabel & ")", Me.diffCIunq.strConfidenceInterval},
                        {"F test p-value", FTest(data(0), data(1))}})
                t.AddPvalueCellToFormat(4, 2)
                t.AddPvalueCellToFormat(6, 2)
                t.AddHeaderTopRow({"Assuming unequal variance", ""})
                out.Add(t)
                Return out
            End Function

            ''' <summary>
            ''' Performs the two-sample unpaired t-test, computing:
            ''' <list type="bullet">
            '''   <item><description>Group means</description></item>
            '''   <item><description>Pooled standard error (equal variances)</description></item>
            '''   <item><description>Welch standard error (unequal variances)</description></item>
            '''   <item><description>Pooled t-statistic and degrees of freedom</description></item>
            '''   <item><description>Welch t-statistic and degrees of freedom</description></item>
            '''   <item><description>Two-sided p-values for both tests</description></item>
            '''   <item><description>Mean-difference confidence intervals (equal and unequal variances)</description></item>
            ''' </list>
            ''' </summary>
            ''' <param name="alpha">
            ''' Optional two-sided significance level used for both mean-difference confidence intervals.
            ''' The default is <c>0.05</c>, corresponding to a 95% confidence interval.
            ''' </param>
            ''' <returns>
            ''' A <c>TestResult</c> object containing:
            ''' <list type="bullet">
            '''   <item><description><c>TestStatistics1</c> — pooled t-statistic</description></item>
            '''   <item><description><c>TestStatistics2</c> — Welch t-statistic</description></item>
            '''   <item><description><c>Pvalue</c> — pooled two-sided p-value</description></item>
            '''   <item><description><c>Pvalue2</c> — Welch two-sided p-value</description></item>
            '''   <item><description><c>DF1</c> — pooled degrees of freedom</description></item>
            '''   <item><description><c>DF2</c> — Welch degrees of freedom</description></item>
            ''' </list>
            ''' </returns>
            ''' <summary>Copies the selected already computed inference, including numeric CI endpoints.</summary>
            Public Function PreparedResult(assumeEqualVariances As Boolean) As UnpairedTTestSnapshot
                If TtestRes Is Nothing Then Throw New InvalidOperationException("Compute the unpaired t-test before requesting prepared inference.")
                If assumeEqualVariances Then
                    Return New UnpairedTTestSnapshot(TtestRes.TestStatistics1, TtestRes.Pvalue, TtestRes.DF1, SE, diffCI)
                End If
                Return New UnpairedTTestSnapshot(TtestRes.TestStatistics2, TtestRes.Pvalue2, TtestRes.DF2, SEunq, diffCIunq)
            End Function

            Public Function compute(Optional alpha As Double = 0.05) As TestResult
                Dim out = New TestResult
                Dim n1 As Integer = data(0).Length
                Dim n2 As Integer = data(1).Length
                Dim mean1 As Double = data(0).Average()
                Dim mean2 As Double = data(1).Average()
                Dim diff As Double = mean1 - mean2
                Me.SE = Math.Sqrt((DevSq(data(0)) + DevSq(data(1))) / (n1 + n2 - 2.0) * (1.0 / n1 + 1.0 / n2))
                Dim s1 As Double = variance(data(0))
                Dim s2 As Double = variance(data(1))
                Me.SEunq = Math.Sqrt(s1 / n1 + s2 / n2)
                Dim df_unq As Double = (SEunq) ^ 4 / (((s1 / n1) ^ 2 / (n1 - 1.0)) + ((s2 / n2) ^ 2 / (n2 - 1.0)))

                out.TestStatistics1 = diff / SE
                out.TestStatistics2 = diff / SEunq
                out.Pvalue = Global.BESHStatNG.Core.distributions.T_2T(Math.Abs(diff / SE), n1 + n2 - 2)
                out.Pvalue2 = Global.BESHStatNG.Core.distributions.T_2T(Math.Abs(diff / SEunq), df_unq)
                out.DF1 = n1 + n2 - 2
                out.DF2 = df_unq

                Me.diffCI = New ConfidenceIntervalResult With {
                        .alpha = alpha,
                        .Estimate = diff,
                        .LowerLimit = diff - (Global.BESHStatNG.Core.distributions.T_Inv_2T(alpha, out.DF1) * SE),
                        .UpperLimit = diff + (Global.BESHStatNG.Core.distributions.T_Inv_2T(alpha, out.DF1) * SE)
                    }

                Me.diffCIunq = New ConfidenceIntervalResult With {
                        .alpha = alpha,
                        .Estimate = diff,
                        .LowerLimit = diff - (Global.BESHStatNG.Core.distributions.T_Inv_2T(alpha, out.DF2) * SEunq),
                        .UpperLimit = diff + (Global.BESHStatNG.Core.distributions.T_Inv_2T(alpha, out.DF2) * SEunq)
                    }

                Me.TtestRes = out
                Return out
            End Function
        End Class



        ''' <summary>
        ''' Implements the classical paired‑samples t‑test for comparing the means of
        ''' two dependent measurements taken on the same subjects (e.g., before/after,
        ''' left/right, matched pairs). Computes:
        ''' <list type="bullet">
        '''   <item><description>Pairwise differences</description></item>
        '''   <item><description>Mean difference</description></item>
        '''   <item><description>Standard deviation and standard error of differences</description></item>
        '''   <item><description>t‑statistic and degrees of freedom</description></item>
        '''   <item><description>Two‑sided p‑value</description></item>
        ''' </list>
        ''' 
        ''' Results are returned as a formatted <c>ResultTable</c> suitable for reporting.
        ''' </summary>
        Public Class PairedTtest
            Private data(,) As Double
            Private varNames() As String
            Private pDifferences() As Double
            Private TtestRes As TestResult
            Private SE As Double
            Private pDiffMean As Double

            ''' <summary>
            ''' Initializes the paired t‑test with paired observations.
            ''' </summary>
            ''' <param name="x">
            ''' A 2D matrix where each row represents a subject and:
            ''' <list type="bullet">
            '''   <item><description><c>x(i,0)</c> is the first measurement</description></item>
            '''   <item><description><c>x(i,1)</c> is the second measurement</description></item>
            ''' </list>
            ''' </param>
            ''' <param name="varNames">Names of the two paired variables.</param>
            Public Sub New(x(,) As Double, varNames() As String)
                Me.data = x
                Me.varNames = varNames
            End Sub

            ''' <summary>
            ''' Returns the vector of paired differences:
            '''     d_i = x_i − y_i
            ''' computed during <c>compute()</c>.
            ''' </summary>
            Public ReadOnly Property Differences() As Double()
                Get
                    Return pDifferences
                End Get
            End Property

            ''' <summary>
            ''' Wraps the paired t‑test results into a <c>ResultTable</c> object containing:
            ''' <list type="bullet">
            '''   <item><description>Number of valid data pairs</description></item>
            '''   <item><description>Mean of differences</description></item>
            '''   <item><description>Standard deviation of differences</description></item>
            '''   <item><description>Standard error of the mean difference</description></item>
            '''   <item><description>Degrees of freedom</description></item>
            '''   <item><description>t‑statistic</description></item>
            '''   <item><description>Two‑sided p‑value</description></item>
            ''' </list>
            ''' </summary>
            ''' <returns>A list containing one formatted <c>ResultTable</c>.</returns>
            Public Function wrapResults() As List(Of ResultTable)
                Dim out = New List(Of ResultTable)
                Dim t = New ResultTable
                t.SetBody({{"Number of valid data pairs", Me.pDifferences.Length},
                        {"Mean of differences", Me.pDiffMean},
                        {"Standard deviation", Me.SE * Math.Sqrt(Me.pDifferences.Length)},
                        {"Standard error", Me.SE},
                        {"df", Me.TtestRes.DF1},
                        {"t", Me.TtestRes.TestStatistics1},
                        {"Two-sided p-value", Me.TtestRes.Pvalue}
                       })
                t.AddPvalueCellToFormat(7, 2)
                t.AddHeaderTopRow({"Paired T-test", ""})
                out.Add(t)
                Return out
            End Function

            ''' <summary>
            ''' Performs the paired‑samples t‑test by computing:
            ''' <list type="bullet">
            '''   <item><description>Pairwise differences d_i = x_i − y_i</description></item>
            '''   <item><description>Mean difference</description></item>
            '''   <item><description>Variance and standard error of differences</description></item>
            '''   <item><description>t‑statistic:  t = mean(d) / (sd(d) / √n)</description></item>
            '''   <item><description>Degrees of freedom: n − 1</description></item>
            '''   <item><description>Two‑sided p‑value</description></item>
            ''' </list>
            ''' </summary>
            ''' <returns>
            ''' A <c>TestResult</c> containing the t‑statistic, degrees of freedom,
            ''' and two‑sided p‑value.
            ''' </returns>
            Public Function compute() As TestResult
                Dim out = New TestResult
                Dim n As Integer = data.GetLength(0)
                ReDim pDifferences(n - 1)
                For i = 0 To n - 1
                    pDifferences(i) = data(i, 0) - data(i, 1)
                Next

                pDiffMean = pDifferences.Average()
                Dim var As Double = variance(pDifferences)
                Me.SE = Math.Sqrt(var) / Math.Sqrt(n)
                out.DF1 = n - 1
                out.TestStatistics1 = pDiffMean / Math.Sqrt(var / n)
                out.Pvalue = Global.BESHStatNG.Core.distributions.T_2T(Math.Abs(out.TestStatistics1), Convert.ToDouble(out.DF1))

                Me.TtestRes = out
                Return out
            End Function
        End Class


        ''' <summary>
        ''' Implements Hotelling’s two‑sample T² test for comparing the multivariate
        ''' means of two independent groups. Supports:
        ''' <list type="bullet">
        '''   <item><description>Equal‑covariance Hotelling’s T² test</description></item>
        '''   <item><description>Unequal‑covariance (generalized) Hotelling’s T² test</description></item>
        '''   <item><description>Simultaneous confidence intervals for mean differences</description></item>
        '''   <item><description>Standard errors for each variable</description></item>
        '''   <item><description>Multivariate F‑test conversion and p‑values</description></item>
        ''' </list>
        ''' 
        ''' Results are returned as formatted <c>ResultTable</c> objects suitable for
        ''' multivariate reporting.
        ''' </summary>
        Public Class HotelingsT_independent

            Private pMeans() As Double = Nothing
            Private pSE() As Double = Nothing
            Private pCIs As List(Of String) = Nothing
            Private data1(,) As Double
            Private data2(,) As Double
            Private pVarNames() As String
            Private pAlpha As Double = 0.05
            Private HT_eq As TestResult = Nothing
            Private HT_uneq As TestResult = Nothing
            Public ReadOnly CIs As New List(Of ConfidenceIntervalResult)

            ''' <summary>
            ''' Initializes the Hotelling’s T² test with two independent multivariate samples.
            ''' </summary>
            ''' <param name="x1">First dataset (n₁ × p matrix).</param>
            ''' <param name="x2">Second dataset (n₂ × p matrix).</param>
            ''' <param name="varNames">Names of the p variables.</param>
            Public Sub New(x1(,) As Double, x2(,) As Double, varNames() As String)
                Me.data1 = x1
                Me.data2 = x2
                Me.pVarNames = varNames
            End Sub


            ''' <summary>
            ''' Wraps the Hotelling’s T² results into two <c>ResultTable</c> objects:
            ''' <list type="bullet">
            '''   <item><description>Simultaneous confidence intervals for each variable</description></item>
            '''   <item><description>Equal‑covariance Hotelling’s T² test</description></item>
            '''   <item><description>Unequal‑covariance Hotelling’s T² test</description></item>
            ''' </list>
            ''' </summary>
            ''' <remarks>
            ''' <para>
            ''' The first table contains per‑variable summaries:
            ''' <list type="bullet">
            '''   <item><description>Null mean differences (0)</description></item>
            '''   <item><description>Observed mean differences</description></item>
            '''   <item><description>Standard errors</description></item>
            '''   <item><description>Simultaneous confidence intervals at the selected level</description></item>
            ''' </list>
            ''' </para>
            ''' 
            ''' <para>
            ''' The second table contains multivariate test results for both:
            ''' <list type="bullet">
            '''   <item><description>Equal covariance assumption</description></item>
            '''   <item><description>Unequal covariance assumption</description></item>
            ''' </list>
            ''' </para>
            ''' </remarks>
            ''' <returns>A list of formatted <c>ResultTable</c> objects.</returns>
            Public Function wrapResults() As List(Of ResultTable)
                Dim out = New List(Of ResultTable)
                Dim t = New ResultTable
                Dim ciLabel As String = $"{(1.0 - Me.pAlpha) * 100.0:0.##}% CI (Simultaneous)"

                If Me.pCIs Is Nothing Then Me.CI(Me.pAlpha) 'if no CIs then calculate them
                Dim o(3, Me.pVarNames.Length - 1) As Object
                For i = 0 To Me.pVarNames.Length - 1
                    o(0, i) = 0
                    o(1, i) = pMeans(i)
                    o(2, i) = pSE(i)
                    o(3, i) = Me.pCIs(i)
                Next
                t.SetBody(o)
                t.AddHeaderTopRow(Me.pVarNames)
                t.AddHeaderLeftRow({"H0 Mean Diffs", "Mean of Differences", "StdErr", ciLabel})
                out.Add(t)

                'Test result
                If Me.HT_eq Is Nothing Then Me.HT_eq = Me.calculate(True)
                If Me.HT_uneq Is Nothing Then Me.HT_uneq = Me.calculate(False)
                t = New ResultTable
                t.SetBody({{data1.GetLength(0)}, {data2.GetLength(0)}, {data1.GetLength(1)},
                           {Me.HT_eq.TestStatistics1}, {Me.HT_eq.Pvalue}, {Me.pAlpha}, {""},
                           {Me.HT_uneq.TestStatistics1}, {Me.HT_uneq.DF1}, {Me.HT_uneq.Pvalue}})
                t.AddPvalueCellToFormat(5, 1)
                t.AddPvalueCellToFormat(10, 1)
                t.AddHeaderTopRow({"Two independent samples Hotelling's T-squared", "Equal Covariance Structure Assumed"})
                t.AddHeaderLeftRow({"Number of records Grp1", "Number of records Grp2", "Number of Variables",
                                   "T2", "Two-sided p-value", "Alpha", "",
                                   "T2", "Df2", "Two-sided p-value"})
                out.Add(t)

                Return out
            End Function

            ''' <summary>
            ''' Computes Hotelling’s two‑sample T² statistic under either:
            ''' <list type="bullet">
            '''   <item><description>Equal covariance matrices (pooled covariance)</description></item>
            '''   <item><description>Unequal covariance matrices (generalized T²)</description></item>
            ''' </list>
            ''' </summary>
            ''' <param name="bCovEqual">
            ''' If True, uses pooled covariance and classical Hotelling’s T².
            ''' If False, uses separate covariance matrices and adjusted degrees of freedom.
            ''' </param>
            ''' <returns>
            ''' A <c>TestResult</c> containing:
            ''' <list type="bullet">
            '''   <item><description><c>TestStatistics1</c> — Hotelling’s T² value</description></item>
            '''   <item><description><c>Pvalue</c> — multivariate F‑test p‑value</description></item>
            '''   <item><description><c>DF1</c> — adjusted degrees of freedom (unequal covariance only)</description></item>
            ''' </list>
            ''' </returns>
            ''' <remarks>
            ''' <para><b>Equal covariance case:</b></para>
            ''' <para>
            '''     T² = (x̄₁ − x̄₂)' S_p⁻¹ (x̄₁ − x̄₂)
            '''     F = ((n₁ + n₂ − 1 − p) / (p (n₁ + n₂ − 2))) T²
            ''' </para>
            ''' 
            ''' <para><b>Unequal covariance case:</b></para>
            ''' <para>
            ''' Uses the generalized T² statistic with adjusted degrees of freedom based on
            ''' the method of Nel and Van der Merwe (1986).
            ''' </para>
            ''' </remarks>
            Public Function calculate(bCovEqual As Boolean) As TestResult
                Dim n1 As Integer = data1.GetLength(0)
                Dim n2 As Integer = data2.GetLength(0)
                Dim p As Integer = data1.GetLength(1)
                If p <> data2.GetLength(1) Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException("Error: Hotelling's T-squared requied The same number of columns in the Input Datasets."))
                End If

                If pMeans Is Nothing Then
                    ReDim pMeans(p - 1)
                    For i = 0 To p - 1
                        Dim tmp1 = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data1, i)
                        Dim tmp2 = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data2, i)
                        pMeans(i) = tmp1.Average() - tmp2.Average()
                    Next
                End If

                'Convariance MatrixType of 1st Group
                Dim covar1(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixStatisticsCore.SampleCovariance(data1)
                If bCovEqual Then
                    covar1 = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(covar1, n1 - 1)
                Else
                    covar1 = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(covar1, 1 / n1)
                End If

                'Convariance MatrixType of 2nd Group
                Dim covar2(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixStatisticsCore.SampleCovariance(data2)
                If bCovEqual Then
                    covar2 = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(covar2, n2 - 1)
                Else
                    covar2 = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(covar2, 1 / n2)
                End If

                'Pooled Convariance MatrixType
                Dim covar(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(covar1, covar2)
                Dim tot_covar(p - 1, p - 1) As Double
                If bCovEqual Then
                    tot_covar = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(covar, (1.0 / n1 + 1.0 / n2) * (1.0 / (n1 + n2 - 2)))
                Else
                    tot_covar = covar
                End If

                Dim covarinv(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.InvertMatrix(tot_covar, "CHOL")
                Dim H(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(pMeans, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(covarinv, pMeans))
                Dim out As New TestResult
                If bCovEqual Then
                    out.TestStatistics1 = H(0, 0)
                    out.Pvalue = Global.BESHStatNG.Core.distributions.F_RT((n1 + n2 - 1 - p) * out.TestStatistics1 / (p * (n1 + n2 - 2)), Convert.ToDouble(p), n1 + n2 - 1 - p)
                    Me.HT_eq = out
                Else
                    'compute adjusted DF
                    Dim k1(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(pMeans, covarinv)
                    Dim k2(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(covarinv, pMeans)
                    Dim h1(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(k1, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(covar1, k2))
                    Dim h2(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(k1, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(covar2, k2))
                    H = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(k1, pMeans) 're-using the h array

                    Dim df As Double = 1.0 / ((h1(0, 0) / H(0, 0)) ^ 2 / (n1 - 1) + (h2(0, 0) / H(0, 0)) ^ 2 / (n2 - 1))
                    out.DF1 = df
                    out.TestStatistics1 = H(0, 0)
                    out.Pvalue = Global.BESHStatNG.Core.distributions.F_RT((n1 + n2 - 1 - p) * out.TestStatistics1 / (p * (n1 + n2 - 2)), Convert.ToDouble(p), df)
                    Me.HT_uneq = out
                End If

                Return out
            End Function

            ''' <summary>
            ''' Computes simultaneous (1 − α) confidence intervals for the vector of mean
            ''' differences between two independent multivariate samples using Hotelling’s
            ''' T² methodology.
            ''' </summary>
            ''' <remarks>
            ''' <para>
            ''' For p variables, the simultaneous confidence intervals are based on the
            ''' multivariate F‑distribution:
            ''' </para>
            ''' 
            ''' <para>
            '''     CI_j = d_j ± sqrt( c * Var(d_j) )
            ''' </para>
            ''' 
            ''' <para>
            ''' where:
            ''' <list type="bullet">
            '''   <item><description><c>d_j</c> is the mean difference for variable j</description></item>
            '''   <item><description><c>Var(d_j)</c> is the j‑th diagonal element of the covariance matrix
            '''       of the mean differences</description></item>
            '''   <item><description><c>c</c> is the simultaneous critical value derived from Hotelling’s T²:
            '''       <br/>c = (p (n₁ + n₂ − 2) / (n₁ + n₂ − p − 1)) F_{p, n₁+n₂−p−1}(1 − α)</description></item>
            ''' </list>
            ''' </para>
            ''' 
            ''' <para>
            ''' The method populates:
            ''' <list type="bullet">
            '''   <item><description><c>pMeans()</c> — mean differences</description></item>
            '''   <item><description><c>pSE()</c> — standard errors for each variable</description></item>
            '''   <item><description><c>pCIs</c> — formatted confidence‑interval strings</description></item>
            ''' </list>
            ''' </para>
            ''' 
            ''' <para>
            ''' These intervals are simultaneous across all variables and therefore control
            ''' the family‑wise error rate at the specified α level.
            ''' </para>
            ''' </remarks>
            ''' <param name="alpha">
            ''' Two-sided significance level used to construct the simultaneous confidence intervals.
            ''' Must satisfy <c>0 &lt; alpha &lt; 1</c>.
            ''' The default convention <c>alpha = 0.05</c> corresponds to simultaneous 95% confidence intervals.
            ''' </param>
            Public Function CI(alpha As Double) As List(Of ConfidenceIntervalResult)
                Me.pAlpha = alpha
                Dim n1 As Integer = data1.GetLength(0)
                Dim n2 As Integer = data2.GetLength(0)
                Dim p As Integer = data1.GetLength(1)
                If p <> data2.GetLength(1) Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException("Error: Hotelling's T-squared requied The same number of columns in the Input Datasets."))
                End If
                If alpha < 0.0 Or alpha > 1.0 Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException("Error: Independent samples version of Hotelling's T-squared alpha must be (0 to 1)."))
                End If
                Dim diffs(p - 1) As Double
                Me.pCIs = New List(Of String)
                ReDim pMeans(p - 1), pSE(p - 1)

                Dim Tcrit As Double = Math.Sqrt(Global.BESHStatNG.Core.distributions.F_Inv_RT(alpha, Convert.ToDouble(p), n1 + n2 - 1 - p) * p * (n1 + n2 - 2) / (n1 + n2 - 1 - p))

                For i = 0 To p - 1
                    Dim tmp1 = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data1, i)
                    Dim tmp2 = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data2, i)
                    pMeans(i) = tmp1.Average() - tmp2.Average()
                    pSE(i) = Math.Sqrt(((n1 - 1) * variance(tmp1) + (n2 - 1) * variance(tmp2)) / (n1 + n2 - 2)) * Math.Sqrt(1.0 / n1 + 1.0 / n2)

                    Dim CIres As New ConfidenceIntervalResult With {
                            .alpha = alpha,
                            .Estimate = pMeans(i),
                            .LowerLimit = pMeans(i) - Tcrit * pSE(i),
                            .UpperLimit = pMeans(i) + Tcrit * pSE(i)
                        }
                    Me.pCIs.Add(CIres.strConfidenceInterval(CIformat.LL_to_UL))
                    Me.CIs.Add(CIres)
                Next

                Return Me.CIs

            End Function

        End Class


        ''' <summary>
        ''' Implements Hotelling’s one‑sample T² test for assessing whether the
        ''' multivariate mean vector of a single sample differs from a specified
        ''' null mean vector H₀. Supports:
        ''' <list type="bullet">
        '''   <item><description>Hotelling’s T² statistic</description></item>
        '''   <item><description>Multivariate F‑test conversion and p‑value</description></item>
        '''   <item><description>Simultaneous confidence intervals for each variable</description></item>
        '''   <item><description>Individual univariate t‑tests for comparison</description></item>
        ''' </list>
        ''' 
        ''' Results are returned as formatted <c>ResultTable</c> objects suitable for
        ''' multivariate reporting.
        ''' </summary>
        Public Class HotelingsT_single

            Private data(,) As Double
            Private H0() As Double
            Private pVarNames() As String
            Private pMeans() As Double = Nothing
            Private pSE() As Double = Nothing
            Private pCIs As List(Of String)
            Private pAlpha As Double = 0.05
            Private pHT As TestResult = Nothing
            Public ReadOnly CIs As New List(Of ConfidenceIntervalResult)

            ''' <summary>
            ''' Initializes the one‑sample Hotelling’s T² test.
            ''' </summary>
            ''' <param name="x">Data matrix (n × p), where rows are observations and columns are variables.</param>
            ''' <param name="H0">Null mean vector of length p.</param>
            ''' <param name="varNames">Names of the p variables.</param>
            Public Sub New(x(,) As Double, H0() As Double, varNames() As String)
                Me.data = x
                Me.H0 = H0
                Me.pVarNames = varNames
            End Sub

            ''' <summary>
            ''' Wraps the Hotelling’s T² results into two <c>ResultTable</c> objects:
            ''' <list type="bullet">
            '''   <item><description>Per‑variable summaries (mean differences, SE, individual t‑tests, simultaneous CIs)</description></item>
            '''   <item><description>Overall Hotelling’s T² test result</description></item>
            ''' </list>
            ''' </summary>
            ''' <param name="bPaired">
            ''' If True, labels the output as “Paired Samples Hotelling’s T‑squared”.
            ''' Otherwise, labels it as “Single Sample Hotelling’s T‑squared”.
            ''' </param>
            ''' <returns>A list of formatted <c>ResultTable</c> objects.</returns>
            Public Function wrapResults(Optional bPaired As Boolean = False) As List(Of ResultTable)
                Dim out = New List(Of ResultTable)
                Dim t = New ResultTable
                Dim ciLabel As String = $"{(1.0 - Me.pAlpha) * 100.0:0.##}% CI (Simultaneous)"

                If Me.pCIs Is Nothing Then Me.CI(Me.pAlpha) 'if no CIs then calculate them
                Dim o(5, Me.pVarNames.Length - 1) As Object, n As Integer = Me.data.GetLength(0)
                For i = 0 To Me.pVarNames.Length - 1
                    o(0, i) = H0(i)
                    o(1, i) = pMeans(i)
                    o(2, i) = pSE(i)
                    o(3, i) = (pMeans(i) - H0(i)) / pSE(i) 'Individual T-test test statistic
                    o(4, i) = Global.BESHStatNG.Core.distributions.T_2T(Math.Abs(Convert.ToDouble(o(3, i))), n - 1) 'p-value of Individual T-test
                    o(5, i) = Me.pCIs(i)
                Next

                t.SetBody(o)
                For i = 0 To Me.pVarNames.Length - 1
                    t.AddPvalueCellToFormat(5, i + 1)
                Next
                t.AddHeaderTopRow(Me.pVarNames)
                t.AddHeaderLeftRow({"H0 Mean Diffs", "Mean of Differences", "StdErr", "Individual T-test", "T-test two-sided p-value", ciLabel})
                out.Add(t)

                'Test result
                If Me.pHT Is Nothing Then Me.pHT = Me.calculate()
                t = New ResultTable
                t.SetBody({{Me.data.GetLength(0)}, {Me.data.GetLength(1)},
                           {Me.pHT.TestStatistics1}, {Me.pHT.Pvalue}, {Me.pAlpha}})
                t.AddPvalueCellToFormat(4, 1)
                Dim strT As String = If(bPaired, "Paired Samples Hotelling's T-squared", "Single Sample Hotelling's T-squared")
                t.AddHeaderTopRow({strT, ""})
                t.AddHeaderLeftRow({"Number of records", "Number of Variables", "T2", "Two-sided p-value", "Alpha"})
                out.Add(t)
                Return out
            End Function

            ''' <summary>
            ''' Computes Hotelling’s one‑sample T² statistic:
            ''' 
            '''     T² = n ( x̄ − H₀ )' S⁻¹ ( x̄ − H₀ )
            ''' 
            ''' where:
            ''' <list type="bullet">
            '''   <item><description><c>x̄</c> is the sample mean vector</description></item>
            '''   <item><description><c>S</c> is the sample covariance matrix</description></item>
            '''   <item><description><c>n</c> is the sample size</description></item>
            ''' </list>
            ''' 
            ''' The statistic is converted to an F‑value using:
            ''' 
            '''     F = ((n − p) / (p (n − 1))) T²
            ''' 
            ''' with df₁ = p and df₂ = n − p.
            ''' </summary>
            ''' <returns>
            ''' A <c>TestResult</c> containing Hotelling’s T² statistic and its
            ''' corresponding multivariate F‑test p‑value.
            ''' </returns>
            Public Function calculate() As TestResult
                'computed according to https://www.ncss.com/wp-content/themes/ncss/pdf/Procedures/NCSS/Hotellings_One-Sample_T2.pdf
                Dim n As Integer = data.GetLength(0)
                Dim p As Integer = data.GetLength(1)
                If p <> H0.Length Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException("Error: Single sample version of Hotelling's T-squared requied The same number of columns in the Input Datasets."))
                End If

                Dim diffs(p - 1) As Double
                ReDim pMeans(p - 1)

                For i = 0 To p - 1
                    Dim tmp = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data, i)
                    pMeans(i) = tmp.Average()
                    diffs(i) = pMeans(i) - H0(i)
                Next

                Dim covar(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixStatisticsCore.SampleCovariance(data)
                Dim covarinv(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.InvertMatrix(covar, "CHOL")
                Dim H(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(diffs, covarinv), diffs)

                Dim out As New TestResult
                out.TestStatistics1 = H(0, 0) * n
                out.Pvalue = Global.BESHStatNG.Core.distributions.F_RT((n - p) * out.TestStatistics1 / (p * (n - 1)), Convert.ToDouble(p), n - p)
                Me.pHT = out
                Return out
            End Function

            ''' <summary>
            ''' Computes simultaneous (1 − α) confidence intervals for each component
            ''' of the mean vector using Hotelling’s T² methodology.
            ''' </summary>
            ''' <remarks>
            ''' <para>
            ''' For each variable j, the simultaneous confidence interval is:
            ''' </para>
            ''' 
            ''' <para>
            '''     CI_j = x̄_j ± Tcrit · SE_j
            ''' </para>
            ''' 
            ''' <para>
            ''' where:
            ''' <list type="bullet">
            '''   <item><description><c>x̄_j</c> is the sample mean of variable j</description></item>
            '''   <item><description><c>SE_j = s_j / √n</c> is the standard error</description></item>
            '''   <item><description><c>Tcrit</c> is the Hotelling simultaneous critical value:</description></item>
            ''' </list>
            ''' </para>
            ''' 
            ''' <para>
            '''     Tcrit = √( p (n − 1) / (n − p) · F_{p, n−p}(1 − α) )
            ''' </para>
            ''' 
            ''' <para>
            ''' These intervals control the family‑wise error rate across all p variables.
            ''' </para>
            ''' </remarks>
            ''' <param name="alpha">
            ''' Two-sided significance level used to construct the simultaneous confidence intervals.
            ''' Must satisfy <c>0 &lt; alpha &lt; 1</c>.
            ''' The default convention <c>alpha = 0.05</c> corresponds to simultaneous 95% confidence intervals.
            ''' </param>
            ''' <returns>
            ''' A list of <see cref="ConfidenceIntervalResult"/> objects, one per variable,
            ''' each carrying the estimate, interval bounds, and the supplied alpha level.
            ''' </returns>
            Public Function CI(alpha As Double) As List(Of ConfidenceIntervalResult)
                'computes simultaneous confidence intervals for Single sample Hotelling's T-squared test
                Me.pAlpha = alpha
                Dim n As Integer = data.GetLength(0)
                Dim p As Integer = data.GetLength(1)
                If p <> H0.Length Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException("Error: Single sample version of Hotelling's T-squared requied The same number of columns in the Input Datasets."))
                End If
                If alpha < 0.0 Or alpha > 1.0 Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException("Error: Single sample version of Hotelling's T-squared alpha must be (0 to 1)."))
                End If

                Dim diffs(p - 1) As Double
                ReDim pMeans(p - 1), pSE(p - 1)

                Dim Tcrit As Double = Math.Sqrt(p * (n - 1) / (n - p) * Global.BESHStatNG.Core.distributions.F_Inv_RT(alpha, Convert.ToDouble(p), n - p))
                Me.pCIs = New List(Of String)
                For i = 0 To p - 1
                    Dim tmp = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data, i)
                    pMeans(i) = tmp.Average()
                    pSE(i) = stDev(tmp) / Math.Sqrt(n)
                    diffs(i) = pMeans(i) - H0(i)

                    Dim CIres As New ConfidenceIntervalResult With {
                            .alpha = alpha,
                            .Estimate = pMeans(i),
                            .LowerLimit = pMeans(i) - Tcrit * pSE(i),
                            .UpperLimit = pMeans(i) + Tcrit * pSE(i)
                        }
                    Me.pCIs.Add(CIres.strConfidenceInterval(CIformat.LL_to_UL))
                    Me.CIs.Add(CIres)
                Next

                Return Me.CIs
            End Function

        End Class


        ''' <summary>
        ''' Implements Hotelling’s paired‑samples T² test for comparing the multivariate
        ''' means of two dependent datasets. This test evaluates whether the mean vector
        ''' of paired differences differs from a null vector of zeros.
        ''' </summary>
        ''' <remarks>
        ''' <para>
        ''' The paired Hotelling’s T² test is equivalent to:
        ''' </para>
        ''' 
        ''' <para>
        '''     • Computing the difference matrix D = X₁ − X₂  
        '''     • Applying the one‑sample Hotelling’s T² test to D with H₀ = 0  
        ''' </para>
        ''' 
        ''' <para>
        ''' This class is a thin wrapper around <c>HotelingsT_single</c>, automatically
        ''' constructing the difference matrix and zero null vector.
        ''' </para>
        ''' </remarks>
        Public Class HotelingsT_paired

            Private data1(,) As Double
            Private data2(,) As Double
            Private pVarNames() As String
            Private pHt As HotelingsT_single

            ''' <summary>
            ''' Initializes the paired Hotelling’s T² test with two multivariate datasets.
            ''' </summary>
            ''' <param name="x1">First dataset (n × p matrix).</param>
            ''' <param name="x2">Second dataset (n × p matrix).</param>
            ''' <param name="varNames">Names of the p variables.</param>
            ''' <exception cref="ArgumentException">
            ''' Thrown if the datasets do not have the same number of rows or columns.
            ''' </exception>
            Public Sub New(x1(,) As Double, x2(,) As Double, varNames() As String)
                Me.data1 = x1
                Me.data2 = x2
                Me.pVarNames = varNames
            End Sub

            ''' <summary>
            ''' Returns formatted <c>ResultTable</c> objects containing:
            ''' <list type="bullet">
            '''   <item><description>Per‑variable mean differences, SEs, individual t‑tests, and simultaneous CIs</description></item>
            '''   <item><description>Overall paired Hotelling’s T² statistic and p‑value</description></item>
            ''' </list>
            ''' </summary>
            ''' <returns>A list of <c>ResultTable</c> objects.</returns>
            Public Function wrapResults() As List(Of ResultTable)
                Return Me.pHt.wrapResults(True)
            End Function

            ''' <summary>
            ''' Computes the paired‑samples Hotelling’s T² statistic by:
            ''' <list type="bullet">
            '''   <item><description>Constructing the paired difference matrix D = X₁ − X₂</description></item>
            '''   <item><description>Passing D to <c>HotelingsT_single</c> with H₀ = 0</description></item>
            '''   <item><description>Returning the resulting T² statistic and p‑value</description></item>
            ''' </list>
            ''' </summary>
            ''' <returns>A <c>TestResult</c> containing T² and its multivariate p‑value.</returns>
            Public Function calculate() As TestResult
                If Me.pHt Is Nothing Then getHT()
                Return Me.pHt.calculate
            End Function

            ''' <summary>
            ''' Computes simultaneous (1 − α) confidence intervals for each variable’s
            ''' paired mean difference using Hotelling’s T² methodology.
            ''' </summary>
            ''' <param name="dAlpha">Significance level α.</param>
            ''' <returns>A list of ConfidenceIntervalResult objects.</returns>
            Public Function CI(dAlpha As Double) As List(Of ConfidenceIntervalResult)
                If Me.pHt Is Nothing Then getHT()
                Return Me.pHt.CI(dAlpha)
            End Function

            ''' <summary>
            ''' Constructs the internal <c>HotelingsT_single</c> instance by:
            ''' <list type="bullet">
            '''   <item><description>Validating that both datasets have identical dimensions</description></item>
            '''   <item><description>Computing the paired difference matrix D = X₁ − X₂</description></item>
            '''   <item><description>Creating a zero null vector H₀ of length p</description></item>
            '''   <item><description>Initializing <c>HotelingsT_single</c> with (D, H₀)</description></item>
            ''' </list>
            ''' </summary>
            ''' <exception cref="ArgumentException">
            ''' Thrown if the datasets differ in number of rows or columns.
            ''' </exception>
            Private Sub getHT()
                If Me.pHt Is Nothing Then
                    Dim n As Integer = data1.GetLength(0)
                    Dim p As Integer = data1.GetLength(1)
                    If n <> data2.GetLength(0) Then
                        CoreServices.Errors.LogAndThrow(New ArgumentException("Error: Paired version of Hotelling's T-squared requied The same number of rows in the Input Datasets."))
                    End If
                    If p <> data2.GetLength(1) Then
                        CoreServices.Errors.LogAndThrow(New ArgumentException("Error: Paired version of Hotelling's T-squared requied The same number of columns in the Input Datasets."))
                    End If

                    Dim zeros() As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.ConstantVector(p - 1, 0)
                    Dim diff(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Subtract(data1, data2)

                    Me.pHt = New HotelingsT_single(diff, zeros, Me.pVarNames)
                End If
            End Sub
        End Class

    End Module
End Namespace
