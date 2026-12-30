Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.WorksheetCompatibility
Imports BESHStatNG.Excel.Common

Imports System
Imports System.Collections.Generic
Imports ExcelDna.Integration
Imports BESHStatNG.Core.assumptions
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure

Namespace WorksheetFunctions

    ''' <summary>
    ''' Worksheet functions exposing assumption and diagnostic tests used across the add-in.
    ''' </summary>
    Public Module AssumptionsUDFs

        ' -------------------------------------------------------------------------------------------------------------
        ' Normality tests
        ' -------------------------------------------------------------------------------------------------------------

        ''' <summary>
        ''' Shapiro–Wilk test for assessing univariate normality.
        ''' </summary>
        ''' <param name="data">
        ''' A single-column Excel range containing the sample values.
        ''' Non-numeric cells are ignored. If the first cell is a non-numeric label and numeric values follow,
        ''' it is treated as a header and excluded from the calculation.
        ''' </param>
        ''' <returns>
        ''' A labeled result table containing the Shapiro–Wilk W statistic and the corresponding two-sided p-value.
        ''' Returns <c>#VALUE!</c> if the input is not a single-column range.
        ''' Returns <c>#NUM!</c> if fewer than 3 usable observations remain, more than 5000 usable observations are supplied,
        ''' or the test cannot be evaluated because the data have zero range.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' The Shapiro–Wilk test is one of the most widely used tests of normality for small to moderate sample sizes.
        ''' It compares the ordered sample values with the corresponding expected order statistics under a normal distribution.
        ''' </para>
        ''' <para>
        ''' Small p-values indicate evidence against the assumption of normality.
        ''' The implementation is intended for sample sizes from 3 to 5000 usable observations.
        ''' </para>
        ''' </remarks>
        ''' <example>
        ''' <code>
        ''' =BESH.ASM.SHAPIRO_WILK(A2:A51)
        ''' =BESH.ASM.SHAPIRO_WILK(A1:A51)
        ''' </code>
        ''' </example>
        <ExcelFunction(
            Name:="BESH.ASM.SHAPIRO_WILK",
            Category:="BESHStatNG - Assumptions",
            Description:="Shapiro-Wilk normality test for a single sample.",
            HelpTopic:=HelpLinks.BaseUrlRoot & "/latest/udf/assumptions/")>
        Public Function SHAPIRO_WILK(
            <ExcelArgument(Name:="data", Description:="Sample values in one column. Non-numeric cells ignored; first cell may be a header.")> data As Object
        ) As Object
            Try
                Dim x() As Double = Nothing
                Dim detectedName As String = Nothing
                If Not Global.BESHStatNG.UdfDataImport.TryGetSingleNumericColumn(data, x, detectedName) Then Return ExcelError.ExcelErrorValue
                If x Is Nothing OrElse x.Length < 3 OrElse x.Length > 5000 Then Return ExcelError.ExcelErrorNum

                Return MaterializePortableReport(Global.BESHStatNG.Excel.Common.AssumptionsUDFsReports.PrepareShapiroWilk(x))
            Catch ex As Exception
                Return LoggedUdfError("BESH.ASSUMP.SHAPIRO_WILK", ex, ExcelError.ExcelErrorValue)
            End Try
        End Function

        ''' <summary>
        ''' D'Agostino–Pearson omnibus normality test based on skewness and kurtosis.
        ''' </summary>
        ''' <param name="data">
        ''' A single-column Excel range containing the sample values.
        ''' Non-numeric cells are ignored. If the first cell is a non-numeric label and numeric values follow,
        ''' it is treated as a header and excluded from the calculation.
        ''' </param>
        ''' <returns>
        ''' A labeled result table containing the K² statistic and its two-sided p-value.
        ''' Returns <c>#VALUE!</c> if the input is not a single-column range.
        ''' Returns <c>#NUM!</c> if fewer than 9 usable observations remain.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' This omnibus normality test combines evidence from sample skewness and sample kurtosis.
        ''' It is useful when departures from normality may arise through asymmetry, heavy tails, or both.
        ''' </para>
        ''' <para>
        ''' The reported statistic follows an approximate chi-square distribution with 2 degrees of freedom under the null hypothesis of normality.
        ''' </para>
        ''' </remarks>
        ''' <example>
        ''' <code>
        ''' =BESH.ASM.DAGOSTINO_PEARSON(A2:A100)
        ''' </code>
        ''' </example>
        <ExcelFunction(
            Name:="BESH.ASM.DAGOSTINO_PEARSON",
            Category:="BESHStatNG - Assumptions",
            Description:="D'Agostino-Pearson K² normality test for a single sample.",
            HelpTopic:=HelpLinks.BaseUrlRoot & "/latest/udf/assumptions/")>
        Public Function DAGOSTINO_PEARSON(
            <ExcelArgument(Name:="data", Description:="Sample values in one column. Non-numeric cells ignored; first cell may be a header.")> data As Object
        ) As Object
            Try
                Dim x() As Double = Nothing
                Dim detectedName As String = Nothing
                If Not Global.BESHStatNG.UdfDataImport.TryGetSingleNumericColumn(data, x, detectedName) Then Return ExcelError.ExcelErrorValue
                If x Is Nothing OrElse x.Length < 9 Then Return ExcelError.ExcelErrorNum

                Return MaterializePortableReport(Global.BESHStatNG.Excel.Common.AssumptionsUDFsReports.PrepareDAgostino(x))
            Catch ex As Exception
                Return LoggedUdfError("BESH.ASSUMP.DAGOSTINO_PEARSON", ex, ExcelError.ExcelErrorValue)
            End Try
        End Function

        ''' <summary>
        ''' Anderson–Darling normality test for a single sample.
        ''' </summary>
        ''' <param name="data">
        ''' A single-column Excel range containing the sample values.
        ''' Non-numeric cells are ignored. If the first cell is a non-numeric label and numeric values follow,
        ''' it is treated as a header and excluded from the calculation.
        ''' </param>
        ''' <returns>
        ''' A three-row, two-column result table containing the modified fitted-normal AD statistic and a numeric approximate upper-tail p-value when calibrated.
        ''' Returns <c>#VALUE!</c> if the input is not a single-column range.
        ''' Returns <c>#NUM!</c> unless 8-8192 usable observations give a finite fitted-normal statistic; constant data have no fitted-normal inference. A valid statistic above 1.159 is retained with Beyond the approximate 0.005 critical value and explicit calibration-unavailable text in the existing p cell.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' The Anderson–Darling test compares the empirical distribution of the sample with the fitted normal distribution.
        ''' Relative to some other normality tests, it is especially sensitive to discrepancies in the tails.
        ''' </para>
        ''' <para>
        ''' The Case 3 approximation uses the fitted mean and sample SD (variance divisor n-1), and the modified statistic z=A2*(1+0.75/n+2.25/n^2). The supported practical calibration domain is 0 &lt;= z &lt;= 1.159, inclusive. For a finite certified returned statistic strictly above 1.159, Beyond the approximate 0.005 critical value is an informational comparison with a rounded tabulated point, not a rigorous p &lt; 0.005 bound, a numeric p-value or a significance decision. Invalid or missing statistics do not receive that status. No extrapolated tail or p floor is supplied. The piecewise approximation has small discontinuities at its published branch joins; it is not an exact probability law.
        ''' </para>
        ''' <para>
        ''' Nonconstant ties retain all admitted observations and, within the calibration domain, the nominal continuous-reference p-value.
        ''' The p-label warns about rounding/discreteness; outside the domain the existing unavailable-p cell carries that qualification with the critical-value status. No jitter, deduplication or tie-specific calibration is inferred.
        ''' See D'Agostino and Stephens (1986), Stephens Chapter 4, Case 3, Tables 4.7 and 4.9.
        ''' The worksheet importer still ignores non-numeric cells and an optional first header; this differs from the finite-vector Core contract.
        ''' </para>
        ''' </remarks>
        ''' <example>
        ''' <code>
        ''' =BESH.ASM.ANDERSON_DARLING(A2:A100)
        ''' </code>
        ''' </example>
        <ExcelFunction(
            Name:="BESH.ASM.ANDERSON_DARLING",
            Category:="BESHStatNG - Assumptions",
            Description:="Anderson-Darling normality test for a single sample.",
            HelpTopic:=HelpLinks.BaseUrlRoot & "/latest/udf/assumptions/")>
        Public Function ANDERSON_DARLING(
            <ExcelArgument(Name:="data", Description:="Sample values in one column. Non-numeric cells ignored; first cell may be a header.")> data As Object
        ) As Object
            Try
                Dim x() As Double = Nothing
                Dim detectedName As String = Nothing
                If Not Global.BESHStatNG.UdfDataImport.TryGetSingleNumericColumn(data, x, detectedName) Then Return ExcelError.ExcelErrorValue
                If x Is Nothing OrElse x.Length < 2 Then Return ExcelError.ExcelErrorNum

                Return MaterializePortableReport(Global.BESHStatNG.Excel.Common.AssumptionsUDFsReports.PrepareAndersonDarling(x))
            Catch ex As Exception
                Return LoggedUdfError("BESH.ASSUMP.ANDERSON_DARLING", ex, ExcelError.ExcelErrorValue)
            End Try
        End Function

        ' -------------------------------------------------------------------------------------------------------------
        ' Homogeneity of variances and covariance matrices
        ' -------------------------------------------------------------------------------------------------------------

        ''' <summary>
        ''' Box's M test for equality of covariance matrices across two or more groups.
        ''' </summary>
        ''' <param name="data">
        ''' Numeric data matrix with one row per observation and one column per variable.
        ''' The first row may contain variable headers. Rows with any non-numeric value are excluded.
        ''' </param>
        ''' <param name="groups">
        ''' A single-column range of group labels aligned row-for-row with <paramref name="data"/>.
        ''' Labels may be text or numbers. An optional header cell may be included above the labels
        ''' and is excluded automatically when present.
        ''' Blank labels are ignored.
        ''' </param>
        ''' <returns>
        ''' A labeled result table containing Box's M statistic and its p-value.
        ''' Returns <c>#VALUE!</c> if the inputs are not a valid matrix-plus-group specification.
        ''' Returns <c>#NUM!</c> if fewer than two groups remain or if any retained group has fewer than two complete observations.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' Box's M test evaluates whether the within-group covariance matrices are equal across groups.
        ''' It is commonly used as an assumption check before multivariate procedures such as Hotelling's two-sample test or MANOVA.
        ''' </para>
        ''' <para>
        ''' Rows are filtered jointly: a row is used only when it has a nonblank group label and complete numeric data across all variables.
        ''' </para>
        ''' <para>
        ''' Each group must contain enough complete observations to produce a non-singular covariance matrix. In practice, the number 
        ''' of complete observations in every group should exceed the number of variables. If any within-group covariance matrix is 
        ''' singular, the function returns <c>#NUM!</c>.
        ''' </para>
        ''' </remarks>
        ''' <example>
        ''' <code>
        ''' =BESH.ASM.BOX_M(A1:C101, D1:D101)
        ''' </code>
        ''' </example>
        <ExcelFunction(
            Name:="BESH.ASM.BOX_M",
            Category:="BESHStatNG - Assumptions",
            Description:="Box's M test for equality of covariance matrices across groups.",
            HelpTopic:=HelpLinks.BaseUrlRoot & "/latest/udf/assumptions/")>
        Public Function BOX_M(
            <ExcelArgument(Name:="data", Description:="Numeric data matrix. Rows are observations; columns are variables. First row may be headers.")> data As Object,
            <ExcelArgument(Name:="groups", Description:="Single-column group labels aligned with the rows of the data matrix.")> groups As Object
        ) As Object
            Try
                Dim groupMats As List(Of Double(,)) = Nothing
                Dim groupNames As List(Of String) = Nothing
                If Not Global.BESHStatNG.UdfDataImport.TryGetGroupedCompleteMatrix(data, groups, groupMats, groupNames) Then Return ExcelError.ExcelErrorValue
                If groupMats Is Nothing OrElse groupMats.Count < 2 Then Return ExcelError.ExcelErrorNum

                Dim covCube(,,) As Double = Nothing
                Dim sampleSizes() As Integer = Nothing
                If Not Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.TryBuildBoxCovariances(groupMats, covCube, sampleSizes) Then Return ExcelError.ExcelErrorNum

                Dim res As TestResult = Global.BESHStatNG.Core.assumptions.BoxM(covCube, sampleSizes)
                If res Is Nothing OrElse Not IsFinite(res.TestStatistics1) OrElse Not IsFinite(res.Pvalue) Then
                    Return ExcelError.ExcelErrorNum
                End If

                Return BuildTwoValueTable("Box's Test of Equality of Covariance Matrices", "M statistic", res.TestStatistics1, "P-value", res.Pvalue)
            Catch ex As Exception
                Return LoggedUdfError("BESH.ASSUMP.BOX_M", ex, ExcelError.ExcelErrorValue)
            End Try
        End Function

        ''' <summary>
        ''' Fligner–Killeen test for equality of variances across grouped samples.
        ''' </summary>
        ''' <param name="groups">
        ''' Multi-column Excel range where each column represents one group.
        ''' Non-numeric cells inside a group column are ignored. Columns with no numeric observations are ignored.
        ''' If the first row contains non-numeric labels, it is treated as a header row and excluded.
        ''' </param>
        ''' <returns>
        ''' A labeled result table containing the chi-square statistic and p-value.
        ''' Returns <c>#VALUE!</c> if the input is not a valid grouped range.
        ''' Returns <c>#NUM!</c> if fewer than two non-empty groups remain.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' The Fligner–Killeen test is a robust, rank-based procedure for comparing group variances.
        ''' It is often preferred when the normality assumption is doubtful.
        ''' </para>
        ''' </remarks>
        ''' <example>
        ''' <code>
        ''' =BESH.ASM.FLIGNER_KILLEEN(A1:C25)
        ''' </code>
        ''' </example>
        <ExcelFunction(
            Name:="BESH.ASM.FLIGNER_KILLEEN",
            Category:="BESHStatNG - Assumptions",
            Description:="Fligner-Killeen test for homogeneity of variances across groups.",
            HelpTopic:=HelpLinks.BaseUrlRoot & "/latest/udf/assumptions/")>
        Public Function FLIGNER_KILLEEN(
            <ExcelArgument(Name:="groups", Description:="Multi-column grouped data. One column per group; first row may be headers.")> groups As Object
        ) As Object
            Try
                Dim data()() As Double = Nothing
                Dim detectedNames() As String = Nothing
                If Not Global.BESHStatNG.UdfDataImport.TryGetGroupedNumericColumns(groups, data, detectedNames) Then Return ExcelError.ExcelErrorValue
                If data Is Nothing OrElse data.Length < 2 Then Return ExcelError.ExcelErrorNum

                Return MaterializePortableReport(Global.BESHStatNG.Excel.Common.AssumptionsUDFsReports.PrepareFlignerKilleen(data))
            Catch ex As Exception
                Return LoggedUdfError("BESH.ASSUMP.FLIGNER_KILLEEN", ex, ExcelError.ExcelErrorValue)
            End Try
        End Function

        ''' <summary>
        ''' Levene's test or Brown–Forsythe modification for equality of variances across grouped samples.
        ''' </summary>
        ''' <param name="groups">
        ''' Multi-column Excel range where each column represents one group.
        ''' Non-numeric cells inside a group column are ignored. Columns with no numeric observations are ignored.
        ''' If the first row contains non-numeric labels, it is treated as a header row and excluded.
        ''' </param>
        ''' <param name="center">
        ''' Optional centering rule:
        ''' <list type="bullet">
        ''' <item><description><c>"mean"</c> or <c>"levene"</c> — classical Levene test (default)</description></item>
        ''' <item><description><c>"median"</c>, <c>"brown-forsythe"</c>, or <c>"bf"</c> — Brown–Forsythe modification</description></item>
        ''' </list>
        ''' </param>
        ''' <returns>
        ''' A labeled result table containing the F statistic and p-value.
        ''' Returns <c>#VALUE!</c> if the input is not a valid grouped range or if <paramref name="center"/> is not recognized.
        ''' Returns <c>#NUM!</c> if fewer than two non-empty groups remain.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' Classical Levene's test centers observations around the group mean.
        ''' The Brown–Forsythe variant centers them around the group median and is more robust when group distributions are skewed or heavy-tailed.
        ''' </para>
        ''' <para>The Homogeneity of Variance editors use the median-centered Brown–Forsythe route. This worksheet function retains its separate center argument and mean-centered default.</para>
        ''' </remarks>
        ''' <example>
        ''' <code>
        ''' =BESH.ASM.LEVENE(A1:C25)
        ''' =BESH.ASM.LEVENE(A1:C25, "brown-forsythe")
        ''' </code>
        ''' </example>
        <ExcelFunction(
            Name:="BESH.ASM.LEVENE",
            Category:="BESHStatNG - Assumptions",
            Description:="Levene or Brown-Forsythe test for homogeneity of variances across groups.",
            HelpTopic:=HelpLinks.BaseUrlRoot & "/latest/udf/assumptions/")>
        Public Function LEVENE(
            <ExcelArgument(Name:="groups", Description:="Multi-column grouped data. One column per group; first row may be headers.")> groups As Object,
            <ExcelArgument(Name:="center", Description:="Optional: mean/levene (default) or median/brown-forsythe.")> Optional center As Object = Nothing
        ) As Object
            Try
                Dim data()() As Double = Nothing
                Dim detectedNames() As String = Nothing
                If Not Global.BESHStatNG.UdfDataImport.TryGetGroupedNumericColumns(groups, data, detectedNames) Then Return ExcelError.ExcelErrorValue
                If data Is Nothing OrElse data.Length < 2 Then Return ExcelError.ExcelErrorNum

                Dim useMedian As Boolean = False
                Dim label As String = Nothing
                If Not TryParseLeveneCenter(center, useMedian, label) Then Return ExcelError.ExcelErrorValue

                Return MaterializePortableReport(Global.BESHStatNG.Excel.Common.AssumptionsUDFsReports.PrepareLevene(data, useMedian, label))
            Catch ex As Exception
                Return LoggedUdfError("BESH.ASSUMP.LEVENE", ex, ExcelError.ExcelErrorValue)
            End Try
        End Function

        ''' <summary>
        ''' Bartlett's test for equality of variances across grouped samples.
        ''' </summary>
        ''' <param name="groups">
        ''' Multi-column Excel range where each column represents one group.
        ''' Non-numeric cells inside a group column are ignored. Columns with no numeric observations are ignored.
        ''' If the first row contains non-numeric labels, it is treated as a header row and excluded.
        ''' </param>
        ''' <returns>
        ''' A labeled result table containing K-squared, degrees of freedom (df), and the p-value.
        ''' Returns <c>#VALUE!</c> if the input is not a valid grouped range.
        ''' Returns <c>#NUM!</c> if fewer than two usable groups remain or if any retained group has fewer than two observations.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' Bartlett's test is powerful under normality but can be sensitive to non-normal data.
        ''' When normality is doubtful, more robust alternatives such as Fligner–Killeen or the Brown–Forsythe variant of Levene's test may be preferable.
        ''' </para>
        ''' </remarks>
        ''' <example>
        ''' <code>
        ''' =BESH.ASM.BARTLETT(A1:C25)
        ''' </code>
        ''' </example>
        <ExcelFunction(
            Name:="BESH.ASM.BARTLETT",
            Category:="BESHStatNG - Assumptions",
            Description:="Bartlett test for homogeneity of variances across groups.",
            HelpTopic:=HelpLinks.BaseUrlRoot & "/latest/udf/assumptions/")>
        Public Function BARTLETT(
            <ExcelArgument(Name:="groups", Description:="Multi-column grouped data. One column per group; first row may be headers.")> groups As Object
        ) As Object
            Try
                Dim data()() As Double = Nothing
                Dim detectedNames() As String = Nothing
                If Not Global.BESHStatNG.UdfDataImport.TryGetGroupedNumericColumns(groups, data, detectedNames) Then Return ExcelError.ExcelErrorValue
                If data Is Nothing OrElse data.Length < 2 Then Return ExcelError.ExcelErrorNum
                Return MaterializePortableReport(Global.BESHStatNG.Excel.Common.AssumptionsUDFsReports.PrepareBartlett(data))
            Catch ex As Exception
                Return LoggedUdfError("BESH.ASSUMP.BARTLETT", ex, ExcelError.ExcelErrorValue)
            End Try
        End Function

        ''' <summary>
        ''' Squared-ranks test for equality of variances across grouped samples.
        ''' </summary>
        ''' <param name="groups">
        ''' Multi-column Excel range where each column represents one group.
        ''' Non-numeric cells inside a group column are ignored. Columns with no numeric observations are ignored.
        ''' If the first row contains non-numeric labels, it is treated as a header row and excluded.
        ''' </param>
        ''' <returns>
        ''' A labeled result table containing the chi-square statistic and p-value.
        ''' Returns <c>#VALUE!</c> if the input is not a valid grouped range.
        ''' Returns <c>#NUM!</c> if fewer than two non-empty groups remain.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' The squared-ranks test is a nonparametric procedure for comparing variability across groups.
        ''' It is based on ranks of absolute deviations and provides a robust alternative when normality is questionable.
        ''' </para>
        ''' </remarks>
        ''' <example>
        ''' <code>
        ''' =BESH.ASM.SQUARED_RANKS(A1:C25)
        ''' </code>
        ''' </example>
        <ExcelFunction(
            Name:="BESH.ASM.SQUARED_RANKS",
            Category:="BESHStatNG - Assumptions",
            Description:="Squared-ranks test for homogeneity of variances across groups.",
            HelpTopic:=HelpLinks.BaseUrlRoot & "/latest/udf/assumptions/")>
        Public Function SQUARED_RANKS(
            <ExcelArgument(Name:="groups", Description:="Multi-column grouped data. One column per group; first row may be headers.")> groups As Object
        ) As Object
            Try
                Dim data()() As Double = Nothing
                Dim detectedNames() As String = Nothing
                If Not Global.BESHStatNG.UdfDataImport.TryGetGroupedNumericColumns(groups, data, detectedNames) Then Return ExcelError.ExcelErrorValue
                If data Is Nothing OrElse data.Length < 2 Then Return ExcelError.ExcelErrorNum

                Return MaterializePortableReport(Global.BESHStatNG.Excel.Common.AssumptionsUDFsReports.PrepareSquaredRanks(data))
            Catch ex As Exception
                Return LoggedUdfError("BESH.ASSUMP.SQUARED_RANKS", ex, ExcelError.ExcelErrorValue)
            End Try
        End Function

        ' -------------------------------------------------------------------------------------------------------------
        ' Repeated-measures and symmetry diagnostics
        ' -------------------------------------------------------------------------------------------------------------

        ''' <summary>
        ''' Mauchly's test of sphericity for repeated-measures data.
        ''' </summary>
        ''' <param name="data">
        ''' Numeric matrix where rows are subjects and columns are repeated-measure conditions.
        ''' Rows containing any missing or non-numeric value are excluded so that the retained matrix is complete.
        ''' If the first row contains non-numeric labels, it is treated as a header row and excluded.
        ''' </param>
        ''' <returns>
        ''' A labeled result table containing the chi-square statistic and p-value for the sphericity test.
        ''' Returns <c>#VALUE!</c> if the input is not a valid numeric matrix.
        ''' Returns <c>#NUM!</c> if too few complete rows remain or if fewer than three conditions are supplied.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' Mauchly's test assesses the sphericity assumption used by classical repeated-measures ANOVA.
        ''' A small p-value indicates evidence that the covariance structure departs from sphericity,
        ''' in which case corrections such as Greenhouse–Geisser or Huynh–Feldt are commonly considered.
        ''' </para>
        ''' </remarks>
        ''' <example>
        ''' <code>
        ''' =BESH.ASM.MAUCHLY(A1:D25)
        ''' </code>
        ''' </example>
        <ExcelFunction(
            Name:="BESH.ASM.MAUCHLY",
            Category:="BESHStatNG - Assumptions",
            Description:="Mauchly's test of sphericity for repeated-measures data.",
            HelpTopic:=HelpLinks.BaseUrlRoot & "/latest/udf/assumptions/")>
        Public Function MAUCHLY(
            <ExcelArgument(Name:="data", Description:="Complete repeated-measures matrix. Rows are subjects; columns are conditions. First row may be headers.")> data As Object
        ) As Object
            Try
                Dim mat(,) As Double = Nothing
                Dim names() As String = Nothing
                If Not Global.BESHStatNG.UdfDataImport.TryGetCompleteNumericMatrixWithHeaders(data, mat, names) Then Return ExcelError.ExcelErrorValue
                If mat Is Nothing OrElse mat.GetLength(0) < 2 OrElse mat.GetLength(1) < 3 Then Return ExcelError.ExcelErrorNum

                Return MaterializePortableReport(Global.BESHStatNG.Excel.Common.AssumptionsUDFsReports.PrepareMauchly(mat))
            Catch ex As Exception
                Return LoggedUdfError("BESH.ASSUMP.MAUCHLY", ex, ExcelError.ExcelErrorValue)
            End Try
        End Function

        ''' <summary>
        ''' Symmetry test about an unknown median for a single sample.
        ''' </summary>
        ''' <param name="data">
        ''' A single-column Excel range containing the sample values.
        ''' Non-numeric cells are ignored. If the first cell is a non-numeric label and numeric values follow,
        ''' it is treated as a header and excluded from the calculation.
        ''' </param>
        ''' <param name="method">
        ''' Optional symmetry test to use:
        ''' <list type="bullet">
        ''' <item><description><c>"mgg"</c>, <c>"miao-gel-gastwirth"</c> — Miao–Gel–Gastwirth test (default)</description></item>
        ''' <item><description><c>"cm"</c> or <c>"cabilio-masaro"</c> — Cabilio–Masaro test</description></item>
        ''' </list>
        ''' </param>
        ''' <returns>
        ''' A labeled result table containing the test statistic and two-sided p-value.
        ''' Returns <c>#VALUE!</c> if the input is not a single-column range or if <paramref name="method"/> is not recognized.
        ''' Returns <c>#NUM!</c> if fewer than two usable observations remain.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' These tests assess whether the sample distribution is symmetric around an unknown median.
        ''' The Miao–Gel–Gastwirth option uses a robust scale estimate, while the Cabilio–Masaro option is based on the difference between the mean and the median.
        ''' </para>
        ''' <para>The Symmetry editors share these two asymptotic tests. This worksheet function retains its separate admission rule requiring at least two usable observations.</para>
        ''' </remarks>
        ''' <example>
        ''' <code>
        ''' =BESH.ASM.SYMMETRY(A2:A51)
        ''' =BESH.ASM.SYMMETRY(A2:A51, "cm")
        ''' </code>
        ''' </example>
        <ExcelFunction(
            Name:="BESH.ASM.SYMMETRY",
            Category:="BESHStatNG - Assumptions",
            Description:="Symmetry test about an unknown median: MGG (default) or Cabilio-Masaro.",
            HelpTopic:=HelpLinks.BaseUrlRoot & "/latest/udf/assumptions/")>
        Public Function SYMMETRY(
            <ExcelArgument(Name:="data", Description:="Sample values in one column. Non-numeric cells ignored; first cell may be a header.")> data As Object,
            <ExcelArgument(Name:="method", Description:="Optional symmetry test: mgg (default) or cm.")> Optional method As Object = Nothing
        ) As Object
            Try
                Dim x() As Double = Nothing
                Dim detectedName As String = Nothing
                If Not Global.BESHStatNG.UdfDataImport.TryGetSingleNumericColumn(data, x, detectedName) Then Return ExcelError.ExcelErrorValue
                If x Is Nothing OrElse x.Length < 2 Then Return ExcelError.ExcelErrorNum

                Dim methodInternal As String = Nothing
                Dim title As String = Nothing
                If Not TryParseSymmetryMethod(method, methodInternal, title) Then Return ExcelError.ExcelErrorValue

                Return MaterializePortableReport(Global.BESHStatNG.Excel.Common.AssumptionsUDFsReports.PrepareSymmetry(x, methodInternal, title))
            Catch ex As Exception
                Return LoggedUdfError("BESH.ASSUMP.SYMMETRY", ex, ExcelError.ExcelErrorValue)
            End Try
        End Function

        ' -------------------------------------------------------------------------------------------------------------
        ' Outlier diagnostics
        ' -------------------------------------------------------------------------------------------------------------

        ''' <summary>
        ''' Grubbs' test for detecting a single outlying observation in a univariate sample.
        ''' </summary>
        ''' <param name="data">
        ''' A single-column Excel range containing the sample values.
        ''' Non-numeric cells are ignored. If the first cell is a non-numeric label and numeric values follow,
        ''' it is treated as a header and excluded from the calculation.
        ''' </param>
        ''' <param name="alpha">
        ''' Optional significance level in the open interval <c>(0,1)</c>.
        ''' The default is <c>0.05</c>.
        ''' </param>
        ''' <returns>
        ''' A labeled result table containing alpha, the critical statistic, the observed statistic, and a textual conclusion.
        ''' Returns <c>#VALUE!</c> if the input is not a single-column range.
        ''' Returns <c>#NUM!</c> if too few usable observations remain or if <paramref name="alpha"/> is invalid.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' Grubbs' test evaluates whether the most extreme observation is inconsistent with the remainder of the sample under approximate normality.
        ''' It is intended for detecting at most one outlier at a time.
        ''' Every admitted observation, including the first, participates in the maximum; earlier versions omitted index zero.
        ''' </para>
        ''' </remarks>
        ''' <example>
        ''' <code>
        ''' =BESH.ASM.GRUBBS(A2:A30)
        ''' =BESH.ASM.GRUBBS(A2:A30, 0.01)
        ''' </code>
        ''' </example>
        <ExcelFunction(
            Name:="BESH.ASM.GRUBBS",
            Category:="BESHStatNG - Assumptions",
            Description:="Grubbs test for a single outlier in a univariate sample.",
            HelpTopic:=HelpLinks.BaseUrlRoot & "/latest/udf/assumptions/")>
        Public Function GRUBBS(
            <ExcelArgument(Name:="data", Description:="Sample values in one column. Non-numeric cells ignored; first cell may be a header.")> data As Object,
            <ExcelArgument(Name:="alpha", Description:="Optional significance level. Default 0.05.")> Optional alpha As Object = Nothing
        ) As Object
            Try
                Dim x() As Double = Nothing
                Dim detectedName As String = Nothing
                If Not Global.BESHStatNG.UdfDataImport.TryGetSingleNumericColumn(data, x, detectedName) Then Return ExcelError.ExcelErrorValue
                If x Is Nothing OrElse x.Length < 3 Then Return ExcelError.ExcelErrorNum

                Dim alphaValue As Double = 0.05
                If Not TryParseAlpha(alpha, alphaValue) Then Return ExcelError.ExcelErrorNum

                Return MaterializePortableReport(Global.BESHStatNG.Excel.Common.AssumptionsUDFsReports.PrepareGrubbs(x, alphaValue))
            Catch ex As Exception
                Return LoggedUdfError("BESH.ASSUMP.GRUBBS", ex, ExcelError.ExcelErrorValue)
            End Try
        End Function

        ''' <summary>
        ''' Rosner generalized ESD test for detecting multiple outliers in a univariate sample.
        ''' </summary>
        ''' <param name="data">
        ''' A single-column Excel range containing the sample values.
        ''' Non-numeric cells are ignored. If the first cell is a non-numeric label and numeric values follow,
        ''' it is treated as a header and excluded from the calculation.
        ''' </param>
        ''' <param name="alpha">
        ''' Optional significance level in the open interval <c>(0,1)</c>.
        ''' The default is <c>0.05</c>.
        ''' </param>
        ''' <returns>
        ''' A labeled result table containing alpha, the number of detected outliers, and the detected outlying values.
        ''' Returns <c>#VALUE!</c> if the input is not a single-column range.
        ''' Returns <c>#NUM!</c> if fewer than 15 usable observations remain or if <paramref name="alpha"/> is invalid.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' Rosner's two-sided generalized ESD uses the remaining sample size at each step and takes the largest significant step as the outlier count.
        ''' The returned values follow provisional removal order, up to ten. Earlier versions used the original sample size in the critical-value numerator and counted the initial consecutive significant steps, which can produce different results.
        ''' </para>
        ''' <para>
        ''' Interpret samples of 15 to 24 with caution. A constant sample has unavailable inference and the compatibility table displays a count of zero.
        ''' </para>
        ''' </remarks>
        ''' <example>
        ''' <code>
        ''' =BESH.ASM.ROSNER(A2:A50)
        ''' =BESH.ASM.ROSNER(A2:A50, 0.1)
        ''' </code>
        ''' </example>
        <ExcelFunction(
            Name:="BESH.ASM.ROSNER",
            Category:="BESHStatNG - Assumptions",
            Description:="Rosner generalized ESD test for multiple outliers in a univariate sample.",
            HelpTopic:=HelpLinks.BaseUrlRoot & "/latest/udf/assumptions/")>
        Public Function ROSNER(
            <ExcelArgument(Name:="data", Description:="Sample values in one column. Non-numeric cells ignored; first cell may be a header.")> data As Object,
            <ExcelArgument(Name:="alpha", Description:="Optional significance level. Default 0.05.")> Optional alpha As Object = Nothing
        ) As Object
            Try
                Dim x() As Double = Nothing
                Dim detectedName As String = Nothing
                If Not Global.BESHStatNG.UdfDataImport.TryGetSingleNumericColumn(data, x, detectedName) Then Return ExcelError.ExcelErrorValue
                If x Is Nothing OrElse x.Length < 15 Then Return ExcelError.ExcelErrorNum

                Dim alphaValue As Double = 0.05
                If Not TryParseAlpha(alpha, alphaValue) Then Return ExcelError.ExcelErrorNum

                Dim outliers() As Double = Global.BESHStatNG.Core.assumptions.Rosner(x, alphaValue)
                Return BuildRosnerTable(alphaValue, outliers, x.Length < 25)
            Catch ex As Exception
                Return LoggedUdfError("BESH.ASSUMP.ROSNER", ex, ExcelError.ExcelErrorValue)
            End Try
        End Function

        ' -------------------------------------------------------------------------------------------------------------
        ' Local helpers
        ' -------------------------------------------------------------------------------------------------------------

        Private Function BuildTwoValueTable(title As String, label1 As String, value1 As Object, label2 As String, value2 As Object) As Object(,)
            Return DirectCast(MaterializePortableReport(Global.BESHStatNG.Excel.Common.UdfSpillPreparation.TwoValueTable(title, label1, label2), New Object() {value1, value2}), Object(,))
        End Function

        Private Function BuildGrubbsTable(alpha As Double, res As TestResult) As Object(,)
            Return DirectCast(MaterializePortableReport(Global.BESHStatNG.Excel.Common.AssumptionsUDFsReports.BuildGrubbsTable(alpha, res)), Object(,))
        End Function

        Private Function BuildRosnerTable(alpha As Double, outliers() As Double, addCaution As Boolean) As Object(,)
            Return DirectCast(MaterializePortableReport(Global.BESHStatNG.Excel.Common.AssumptionsUDFsReports.BuildRosnerTable(alpha, outliers, addCaution)), Object(,))
        End Function

        Private Function TryParseLeveneCenter(arg As Object, ByRef useMedian As Boolean, ByRef title As String) As Boolean
            ' Retain the original writes even before allocating the host reader.
            useMedian = False
            title = "Levene Test"
            Return Global.BESHStatNG.Excel.Common.AssumptionsUDFsOptions.TryParseLeveneCenterFromReader(
                Function() Global.BESHStatNG.WorksheetFunctions.ExcelArgReaders.AsString(arg), useMedian, title)
        End Function

        Private Function TryParseSymmetryMethod(arg As Object, ByRef methodInternal As String, ByRef title As String) As Boolean
            Return Global.BESHStatNG.Excel.Common.AssumptionsUDFsOptions.TryParseSymmetryMethod(Global.BESHStatNG.WorksheetFunctions.ExcelArgReaders.AsString(arg), methodInternal, title)
        End Function

    End Module
End Namespace
