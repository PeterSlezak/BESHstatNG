Option Strict On
Option Explicit On

Imports System
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class BinomialSeparationCertificateTests
    Private Shared ReadOnly Orders As Integer()() =
        (From first In Enumerable.Range(0, 4)
         From second In Enumerable.Range(0, 4)
         From third In Enumerable.Range(0, 4)
         From fourth In Enumerable.Range(0, 4)
         Where first <> second AndAlso first <> third AndAlso first <> fourth AndAlso
               second <> third AndAlso second <> fourth AndAlso third <> fourth
         Select New Integer() {first, second, third, fourth}).ToArray()

    <DataTestMethod>
    <DataRow(-5)><DataRow(-4)><DataRow(-3)><DataRow(-2)><DataRow(-1)><DataRow(0)>
    <DataRow(1)><DataRow(2)><DataRow(3)><DataRow(4)><DataRow(5)><DataRow(6)>
    Public Sub AllIntegerBoundaryTriplesAreQuasiComplete(first As Integer)
        For middle As Integer = first + 1 To 7
            For last As Integer = middle + 1 To 8
                ' The opposite outcomes at middle force the direction to vanish
                ' there. A positive slope improves both outer observations.
                For Each order In Orders
                    Dim design As Double(,) = Nothing, y As Double() = Nothing
                    BuildRows({CDbl(first), CDbl(middle), CDbl(middle), CDbl(last)}, order, design, y)
                    Assert.AreEqual(BinomialSeparationKind.QuasiComplete, BinomialSeparation.Classify(design, y, Nothing),
                                    $"({first},{middle},{last}) order {String.Join(",", order)}")
                Next
            Next
        Next
    End Sub

    <DataTestMethod>
    <DataRow(False, "en-US")><DataRow(False, "sk-SK")>
    <DataRow(True, "en-US")><DataRow(True, "sk-SK")>
    Public Sub RepresentedGapsAndTiesTakeDifferentFitBranches(probit As Boolean, culture As String)
        Dim originalCulture = CultureInfo.CurrentCulture, originalUi = CultureInfo.CurrentUICulture
        Dim link As Link = If(probit, DirectCast(New Probit(), Link), New Logit())
        Dim fit As New GLM(New Binomial(), link)
        Dim continueFit = False
        Dim prompts = 0
        GLMHostInteraction.ConfigureQuasiSeparationDecision(
            Function(message, title)
                prompts += 1
                Return continueFit
            End Function)
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo(culture)
            For Each order In Orders
                continueFit = (order(0) Mod 2 = 0)
                CheckFit({1.0R, 3.0R, 3.0R, 5.0R}, order, BinomialSeparationKind.QuasiComplete, fit)
                CheckFit({-1.0R, 0.0R, 0.0R, 1.0R}, order, BinomialSeparationKind.QuasiComplete, fit)
                For Each gap In {1.0E-8R, 1.0E-10R, 1.0E-11R, 1.0E-12R}
                    CheckFit({-1.0R, 0.0R, gap, 1.0R}, order, BinomialSeparationKind.Complete, fit)
                    CheckFit({-1.0R, gap, 0.0R, 1.0R}, order, BinomialSeparationKind.Overlap, fit)
                Next
            Next
            Assert.AreEqual(2 * Orders.Length, prompts)
        Finally
            GLMHostInteraction.ClearQuasiSeparationDecision()
            CultureInfo.CurrentCulture = originalCulture
            CultureInfo.CurrentUICulture = originalUi
        End Try
    End Sub

    <DataTestMethod>
    <DataRow(1.0R, 0.0R, False)><DataRow(8.0R, 2.0R, True)><DataRow(-0.25R, -1.0R, False)>
    Public Sub ExactDesignTransformationsPreserveClassification(scale As Double, translation As Double, mirror As Boolean)
        For Each gap In {1.0E-8R, 1.0E-12R}
            For Each kind In {BinomialSeparationKind.Complete, BinomialSeparationKind.QuasiComplete, BinomialSeparationKind.Overlap}
                Dim failure = If(kind = BinomialSeparationKind.Overlap, gap, 0.0R)
                Dim success = If(kind = BinomialSeparationKind.Complete, gap, 0.0R)
                Dim x = {-1.0R, failure, success, 1.0R}.Select(Function(value) value * scale + translation).ToArray()
                Assert.AreEqual(kind = BinomialSeparationKind.QuasiComplete, x(1) = x(2))
                Dim design As Double(,) = Nothing, y As Double() = Nothing
                BuildRows(x, {2, 0, 3, 1}, design, y)
                If mirror Then y = y.Select(Function(value) 1.0R - value).ToArray()
                Assert.AreEqual(kind, BinomialSeparation.Classify(design, y, Nothing))
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub RotatedDirectionAndLargeDuplicatedDesignHaveExactCertificates()
        Dim rotated As Double(,) = {{1.0R, -2.0R, 2.0R}, {1.0R, -1.0R, 1.0R}, {1.0R, 1.0R, -1.0R},
                                     {1.0R, 2.0R, -2.0R}, {1.0R, 0.5R, 0.5R}}
        Assert.AreEqual(BinomialSeparationKind.QuasiComplete, BinomialSeparation.Classify(rotated, {0.0R, 1.0R, 1.0R, 0.0R, 1.0R}, Nothing))
        Dim design(127, 2) As Double, y(127) As Double
        ' With duplicated columns, a null direction exists. Only the actual
        ' fitted margins determine whether a weak improvement is possible.
        For Each gap In {Double.Epsilon, 1.0E-12R, 0.0R, -1.0E-12R}
            Dim x = {-1.0R, Math.Max(-gap, 0.0R), Math.Max(gap, 0.0R), 1.0R}
            For row As Integer = 0 To 127
                Dim i = row Mod 4
                design(row, 0) = 1.0R
                design(row, 1) = x(i)
                design(row, 2) = x(i)
                y(row) = If(i < 2, 0.0R, 1.0R)
            Next
            Dim kind = If(gap > 0, BinomialSeparationKind.Complete,
                          If(gap < 0, BinomialSeparationKind.Overlap, BinomialSeparationKind.QuasiComplete))
            Assert.AreEqual(kind, BinomialSeparation.Classify(design, y, Nothing))
        Next
    End Sub

    Private Shared Sub BuildRows(x As Double(), order As Integer(), ByRef design As Double(,), ByRef y As Double())
        ReDim design(3, 1)
        ReDim y(3)
        For row As Integer = 0 To 3
            design(row, 0) = 1.0R
            design(row, 1) = x(order(row))
            y(row) = If(order(row) < 2, 0.0R, 1.0R)
        Next
    End Sub

    Private Shared Sub CheckFit(x As Double(), order As Integer(), kind As BinomialSeparationKind, fit As GLM)
        Dim design As Double(,) = Nothing, y As Double() = Nothing
        BuildRows(x, order, design, y)
        Assert.AreEqual(kind, BinomialSeparation.Classify(design, y, Nothing), String.Join(",", order))
        Dim data(3, 1) As Double
        For row As Integer = 0 To 3
            data(row, 0) = y(row)
            data(row, 1) = design(row, 1)
        Next
        fit.data(data, Offset:={-0.125R, 0.25R, 0.5R, 1.0R})
        fit.startParams = {0.25R, -0.5R}
        fit.settingInputs(0.05R, 1, 1.0E-8R)
        fit.Fit(1, order(0) Mod 2 = 0)
        Assert.AreEqual(kind = BinomialSeparationKind.Complete, fit.bSeparation, fit.strError)
        Assert.AreEqual(kind = BinomialSeparationKind.QuasiComplete, fit.bQuasiSeparation, fit.strError)
        If kind = BinomialSeparationKind.Overlap Then
            StringAssert.Contains(fit.strError, "exhausted the iteration limit")
        ElseIf kind = BinomialSeparationKind.Complete Then
            StringAssert.Contains(fit.strError, "Complete separation")
        Else
            StringAssert.Contains(fit.strError, "Quasi-complete separation")
        End If
        Assert.IsFalse(fit.Converged OrElse fit.HasReportData)
        Assert.IsNull(fit.VarCovar)
        Assert.IsNull(fit.PredictedResponses)
        Assert.IsTrue(fit.results.Coeffs_SEs.All(AddressOf Double.IsNaN))
    End Sub
End Class
