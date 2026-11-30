Option Strict On
Imports BESHStatNG.Core.assumptions
Imports System
Imports BESHStatNG, BESHStatNG.Core
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class GrubbsFirstObservationTests
    <DataTestMethod> <DataRow(True)> <DataRow(False)>
    Public Sub FirstObservationParticipatesInTheObservedMaximum(high As Boolean)
        Dim values As Double()=If(high,New Double(){50,10,12,11,13},New Double(){-50,10,12,11,13})
        Dim result=Global.BESHStatNG.Core.assumptions.Grubbs(values,0.05)
        Assert.AreEqual(If(high,1.785094858736063,1.787378210054608),result.TestStatistics2,2E-12)
        Assert.AreEqual(1.715037312343364,result.TestStatistics1,2E-12)
    End Sub
End Class
