Option Explicit On
Option Strict On
Imports System
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG, BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class GeeIndependencePrecisionCorrectionTests
    ' Independent active-boundary score root and exact free-design covariance limit.
    ' This checks numerical covariance, not calibration of normal-Wald inference.
    Private Shared ReadOnly Rows As String() = {
        "0,0.8,0,1,1",
        "1,1.2,0,1,2",
        "0,1.6,0,1,3",
        "0,2,0,1,4",
        "0,0.8,1,2,1",
        "0,1.2,1,2,2",
        "3,1.6,1,2,3",
        "0,2,1,2,4",
        "0,0.8,0,3,1",
        "0,1.2,0,3,2",
        "0,1.6,0,3,3",
        "0,2,0,3,4",
        "2,0.8,1,4,1",
        "0,1.2,1,4,2",
        "0,1.6,1,4,3",
        "0,2,1,4,4",
        "0,0.8,0,5,1",
        "4,1.2,0,5,2",
        "0,1.6,0,5,3",
        "0,2,0,5,4",
        "0,0.8,1,6,1",
        "0,1.2,1,6,2",
        "0,1.6,1,6,3",
        "2,2,1,6,4",
        "0,0.8,0,7,1",
        "0,1.2,0,7,2",
        "0,1.6,0,7,3",
        "0,2,0,7,4",
        "6,0.8,1,8,1",
        "0,1.2,1,8,2",
        "0,1.6,1,8,3",
        "0,2,1,8,4",
        "0,0.8,0,9,1",
        "0,1.2,0,9,2",
        "1,1.6,0,9,3",
        "0,2,0,9,4",
        "0,0.8,1,10,1",
        "0,1.2,1,10,2",
        "0,1.6,1,10,3",
        "3,2,1,10,4",
        "0,0.8,0,11,1",
        "0,1.2,0,11,2",
        "0,1.6,0,11,3",
        "0,2,0,11,4",
        "0,0.8,1,12,1",
        "5,1.2,1,12,2",
        "0,1.6,1,12,3",
        "0,2,1,12,4",
        "0,0.8,0,13,1",
        "0,1.2,0,13,2",
        "2,1.6,0,13,3",
        "0,2,0,13,4",
        "0,0.8,1,14,1",
        "0,1.2,1,14,2",
        "0,1.6,1,14,3",
        "0,2,1,14,4",
        "4,0.8,0,15,1",
        "0,1.2,0,15,2",
        "0,1.6,0,15,3",
        "0,2,0,15,4",
        "0,0.8,1,16,1",
        "2,1.2,1,16,2",
        "0,1.6,1,16,3",
        "0,2,1,16,4"
    }
    <DataTestMethod>
    <DataRow(0.3R)>
    <DataRow(0.8R)>
    Public Sub IndependenceCovariancePreservesWeightedDesignPrecision(alpha As Double)
        Dim input As Double()() = Rows.Select(Function(row) row.Split(","c).Select(Function(v) Double.Parse(v, CultureInfo.InvariantCulture)).ToArray()).ToArray()
        Dim data(input.Length - 1, 2) As Double
        For i As Integer = 0 To input.Length - 1
            For j As Integer = 0 To 2 : data(i, j) = input(i)(j) : Next
        Next
        Dim fit As New GEE(FamilyUtils.createFamily("NegativeBinomial", alpha), New Identity(), New Independence(), "Robust")
        fit.data(data, input.Select(Function(row) DirectCast(row(3), Object)).ToArray(), time:=input.Select(Function(row) row(4)).ToArray())
        fit.setVarNames({"y", "x1", "x2"}, "subject", Nothing, Nothing, "visit")
        fit.settingInputs(0.05R, 1000, 0.0000000001R, False) : fit.Fit(False)
        Dim expectedRobust As Double() = Nothing, expectedNaive As Double() = Nothing
        If alpha = 0.3R Then
            expectedRobust = New Double() {0.21176957062541901R, -0.10588478531271001R, 0.052942392656354802R, -0.054625033537454903R, 0.0273125167687275R, 0.031973171798918898R}
            expectedNaive = New Double() {0.233425184376194R, -0.116712592188097R, 0.0583562960940485R, -0.0481071406210999R, 0.024053570310549999R, 0.063245867448432996R}
        End If
        If alpha = 0.8R Then
            expectedRobust = New Double() {0.20636924049267899R, -0.103184620246339R, 0.051592310123169602R, -0.055227976792644601R, 0.0276139883963223R, 0.0340719701944572R}
            expectedNaive = New Double() {0.23109071585352201R, -0.115545357926761R, 0.057772678963380397R, -0.044325212637846001R, 0.022162606318923R, 0.062114027980475398R}
        End If

        For Each name As String In New String() {"Robust", "Naive"}
            Dim expected As Double() = If(name = "Robust", expectedRobust, expectedNaive)
            Dim actual As Double(,) = fit.GetParameterCovarianceMatrix(name)
            Dim index As Integer = 0
            For j As Integer = 0 To 2
                For k As Integer = 0 To j
                    Dim tolerance As Double = 0.000001R + 0.00001R * Math.Abs(expected(index))
                    Assert.AreEqual(expected(index), actual(j, k), tolerance, name & " covariance")
                    index += 1
                Next
            Next
        Next
    End Sub
End Class
