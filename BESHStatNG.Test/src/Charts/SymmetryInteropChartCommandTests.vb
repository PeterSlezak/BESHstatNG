Option Explicit On
Option Strict On
Imports System
Imports BESHStatNG
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel=Microsoft.Office.Interop.Excel

<TestClass><DoNotParallelize>
Public Class SymmetryInteropChartCommandTests
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualSymmetryCommandsMatchUpperXLowerYAndOwnedAnnotationFailure(annotationFault As Boolean)
        Dim sorted=New Double(){0,2,4,10,20},projection=SymmetrySeriesData.FromSorted(sorted,4.0R)
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands With {.FailAlternativeText=annotationFault}
        Dim prior As New LegacyInteropChartCommandTests.NativeCommands,creates=0
        Dim run As Action=Sub() graphics.SymetryPlot.RenderSymmetry(projection,"Synthetic symmetry",-1,-1,
            Function(top,left)
                creates+=1
                Assert.AreEqual(100,top) : Assert.AreEqual(100,left)
                Return commands.Native(Of InteropExcel.Shape)()
            End Function)
        If annotationFault Then
            Assert.ThrowsException(Of InvalidOperationException)(run)
            Assert.AreEqual(1,commands.Deletes)
        Else
            run()
            Assert.AreEqual(2,commands.Series.Count)
            LegacyInteropChartCommandTests.Bits({16.0R,6},commands.Series(0).X)
            LegacyInteropChartCommandTests.Bits({4.0R,2},commands.Series(0).Y)
            LegacyInteropChartCommandTests.Bits({16.0R,0},commands.Series(1).X)
            LegacyInteropChartCommandTests.Bits({16.0R,0},commands.Series(1).Y)
            Assert.AreEqual("Upper distance to median",commands.AxisTitleValues(-1))
            Assert.AreEqual("Lower distance to median",commands.AxisTitleValues(-2))
            StringAssert.Contains(commands.Description,"Upper distance to median")
            StringAssert.Contains(commands.Description,"Lower distance to median")
            StringAssert.Contains(commands.Description,"y = x")
            Assert.AreEqual(0,commands.Deletes)
            LegacyInteropChartCommandTests.Capture("symmetry-native-axis-roles.txt",commands)
        End If
        Assert.AreEqual(1,creates)
        Assert.AreEqual(0,prior.Deletes)
        CollectionAssert.AreEqual(New Double(){0,2,4,10,20},sorted)
        Assert.IsNull(AppGlobals.app)
    End Sub
End Class
