Option Explicit On
Option Strict On
Imports BESHStatNG.Core.WorksheetCompatibility

Imports ExcelDna.Integration

Namespace WorksheetFunctions


    ''' <summary>
    ''' Worksheet functions that expose selected distribution utilities from the BESHStatNG library.
    ''' </summary>
    Public Module DistributionUDFs

        ' -------------------------------------------------------------------------------------------------------------
        ' Studentized range distribution
        ' -------------------------------------------------------------------------------------------------------------

        ''' <summary>
        ''' Studentized range distribution CDF: returns <c>P(0 ≤ Q ≤ q)</c>.
        ''' </summary>
        ''' <param name="q">
        ''' Studentized range value (must be &gt; 0).
        ''' </param>
        ''' <param name="v">
        ''' Degrees of freedom (must be ≥ 1). Non-integer values are supported.
        ''' </param>
        ''' <param name="r">
        ''' Number of groups/samples (must be ≥ 2).
        ''' </param>
        ''' <returns>
        ''' The probability <c>P(0 ≤ Q ≤ q)</c>. If inputs are invalid or the internal routine reports failure,
        ''' returns <c>#NUM!</c>.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' This is a worksheet-friendly wrapper around the internal implementation
        ''' <c>distributions.Distributions.PRTRNG(q, v, r, iFault)</c>, using the
        ''' supported finite-degree scale mixture and direct distribution identities.
        ''' </para>
        ''' <para>
        ''' The Studentized range distribution is commonly used for Tukey-style multiple comparison
        ''' procedures (e.g., Tukey HSD) after ANOVA.
        ''' </para>
        ''' </remarks>
        ''' <example>
        ''' <code>
        ''' =BESH.DIST.PRTRNG(3.5, 20, 5)
        ''' </code>
        ''' </example>
        <ExcelFunction(
            Name:="BESH.DIST.PRTRNG",
            Category:="BESHStatNG - Distributions",
            Description:="Studentized range CDF: returns P(0 ≤ Q ≤ q) for df=v and r groups (AS190).",
            HelpTopic:=HelpLinks.BaseUrlRoot & "/latest/udf/distributions/",
            IsThreadSafe:=True)>
        Public Function PRTRNG(
            <ExcelArgument(Name:="q", Description:="Studentized range value (q ≥ 0).")>
            ByVal q As Double,
            <ExcelArgument(Name:="v", Description:="Degrees of freedom (v > 0).")>
            ByVal v As Double,
            <ExcelArgument(Name:="r", Description:="Number of samples / groups (r ≥ 2).")>
            ByVal r As Double
        ) As Object

            Dim result As Double? = Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.PrepareStudentizedRangeCdf(q, v, r)
            If Not result.HasValue Then Return ExcelError.ExcelErrorNum
            Return result.Value
        End Function

        ''' <summary>
        ''' Studentized range distribution upper tail: returns <c>P(Q &gt; q)</c>.
        ''' </summary>
        ''' <param name="q">
        ''' Studentized range value (must be &gt; 0).
        ''' </param>
        ''' <param name="v">
        ''' Degrees of freedom (must be ≥ 1).
        ''' </param>
        ''' <param name="r">
        ''' Number of groups/samples (must be ≥ 2).
        ''' </param>
        ''' <returns>
        ''' The probability <c>P(Q &gt; q)</c>. If inputs are invalid, returns <c>#NUM!</c>.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' This function evaluates the upper tail directly. The mathematical
        ''' complement relation does not require bit identity with subtracting a
        ''' separately rounded lower CDF; direct evaluation preserves small positive tails.
        ''' </para>
        ''' </remarks>
        ''' <example>
        ''' <code>
        ''' =BESH.DIST.PRTRNG.TAIL(3.5, 20, 5)
        ''' </code>
        ''' </example>
        <ExcelFunction(
            Name:="BESH.DIST.PRTRNG.TAIL",
            Category:="BESHStatNG - Distributions",
            Description:="Studentized range upper-tail: returns P(Q > q) = 1 - BESH.DIST.PRTRNG(q,v,r).",
            HelpTopic:=HelpLinks.BaseUrlRoot & "/latest/udf/distributions/",
            IsThreadSafe:=True)>
        Public Function PRTRNG_TAIL(
            <ExcelArgument(Name:="q", Description:="Studentized range value (q ≥ 0).")>
            ByVal q As Double,
            <ExcelArgument(Name:="v", Description:="Degrees of freedom (v > 0).")>
            ByVal v As Double,
            <ExcelArgument(Name:="r", Description:="Number of samples / groups (r ≥ 2).")>
            ByVal r As Double
        ) As Object

            Dim result As Double? = Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.PrepareStudentizedRangeTail(q, v, r)
            If Not result.HasValue Then Return ExcelError.ExcelErrorNum
            Return result.Value
        End Function


        ''' <summary>
        ''' Computes the probability density function (PDF) of the F distribution.
        ''' </summary>
        ''' <param name="x">
        ''' Point at which to evaluate the density (must be ≥ 0).
        ''' </param>
        ''' <param name="df1">
        ''' Numerator degrees of freedom (must be &gt; 0). Non-integer values are supported.
        ''' </param>
        ''' <param name="df2">
        ''' Denominator degrees of freedom (must be &gt; 0). Non-integer values are supported.
        ''' </param>
        ''' <returns>
        ''' The value of the F distribution PDF at <paramref name="x"/>.
        ''' If inputs are invalid or the density is not finite, returns <c>#NUM!</c>.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' This is the worksheet-friendly wrapper around
        ''' <c>distributions.Distributions.F_PDF(x, df1, df2)</c>.
        ''' </para>
        ''' <para>
        ''' <b>Relation to Excel</b>:<br/>
        ''' <c>F.DIST(x, df1, df2, FALSE)</c> ↔ <c>BESH.DIST.F_PDF(x, df1, df2)</c>
        ''' </para>
        ''' <para>
        ''' <b>Relation to R</b>:<br/>
        ''' <c>df(x, df1, df2)</c> ↔ <c>BESH.DIST.F_PDF(x, df1, df2)</c>
        ''' </para>
        ''' <para>
        ''' <b>Behavior at x = 0</b>: the F density behaves like <c>x^(df1/2 - 1)</c> as <c>x → 0</c>.
        ''' Therefore:
        ''' </para>
        ''' <list type="bullet">
        ''' <item><description>If <c>df1 &gt; 2</c>, then <c>f(0) = 0</c>.</description></item>
        ''' <item><description>If <c>df1 = 2</c>, then <c>f(0) = 1</c>.</description></item>
        ''' <item><description>If <c>df1 &lt; 2</c>, the density diverges (infinite) and this UDF returns <c>#NUM!</c>.</description></item>
        ''' </list>
        ''' </remarks>
        ''' <example>
        ''' <code>
        ''' =BESH.DIST.F_PDF(1.25, 5, 10)
        ''' </code>
        ''' </example>
        <ExcelFunction(
            Name:="BESH.DIST.F_PDF",
            Category:="BESHStatNG - Distributions",
            Description:="F distribution PDF (equivalent to F.DIST(x, df1, df2, FALSE)).",
            HelpTopic:=HelpLinks.BaseUrlRoot & "/latest/udf/distributions/")>
        Public Function F_PDF(
            <ExcelArgument(Name:="x", Description:="Point at which to evaluate the density (x ≥ 0).")> x As Double,
            <ExcelArgument(Name:="df1", Description:="Numerator degrees of freedom (df1 > 0).")> df1 As Double,
            <ExcelArgument(Name:="df2", Description:="Denominator degrees of freedom (df2 > 0).")> df2 As Double
        ) As Object

            Dim result As Double? = Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.PrepareFDistributionDensity(x, df1, df2)
            If Not result.HasValue Then Return ExcelError.ExcelErrorNum
            Return result.Value
        End Function
    End Module

End Namespace
