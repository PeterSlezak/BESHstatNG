Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel=Microsoft.Office.Interop.Excel

<TestClass><DoNotParallelize>
Public Class KiteLabelCommandTests
    <DataTestMethod><DataRow("Text",True)><DataRow("Position",True)><DataRow("Font",True)><DataRow("Text",False)>
    Public Sub ActualKiteRequestedIdentityLabelsAreMandatoryAndDisabledLabelsRemainDisabled(member As String,showLabels As Boolean)
        Dim prepared=KiteChartCore.Compute(New Double(,){{1,4},{9,16}},{"first","second"},New String(){"A","B"})
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands With {.FailLabelMember=member},prior As New LegacyInteropChartCommandTests.NativeCommands
        Dim appearance As New KiteChartAppearance With {.ShowSeriesLabels=showLabels}
        Assert.IsFalse(appearance.ShowLegend,"The shipping default relies on requested direct labels for visible per-series identity.")
        If showLabels Then
            Dim failure=Assert.ThrowsException(Of InvalidOperationException)(Sub() KiteChartExcel.AddChart(commands.Native(Of InteropExcel.Worksheet)(),prepared,appearance))
            StringAssert.Contains(failure.Message,"synthetic label " & member & " failure")
            Assert.AreEqual(1,commands.Deletes)
            Assert.AreEqual(0,commands.AlternativeWrites,"No success annotation is written after a mandatory label failure.")
            Assert.AreEqual(5,commands.Series.Count,"Failure is in the first kite's actual allocated label series.")
            Assert.AreEqual(If(member="Text",1,If(member="Position",2,3)),commands.LabelSetterAttempts)
        Else
            KiteChartExcel.AddChart(commands.Native(Of InteropExcel.Worksheet)(),prepared,appearance)
            Assert.AreEqual(8,commands.Series.Count)
            Assert.IsFalse(commands.Series.Any(Function(item) item.Name.EndsWith(" label",StringComparison.Ordinal)))
            Assert.AreEqual(0,commands.LabelSetterAttempts)
            Assert.AreEqual(0,commands.Deletes)
            Assert.AreEqual(1,commands.AlternativeWrites)
            StringAssert.Contains(commands.Description,"first") : StringAssert.Contains(commands.Description,"second")
        End If
        LegacyInteropChartCommandTests.Bits(prepared.Series(0).UpperBoundary,commands.Series(0).Y)
        LegacyInteropChartCommandTests.Bits(prepared.Series(0).LowerBoundary,commands.Series(1).Y)
        LegacyInteropChartCommandTests.Bits(prepared.Series(0).CenterLineValues,commands.Series(3).Y)
        Assert.AreEqual(1,commands.Allocations)
        Assert.AreEqual(0,prior.Deletes)
        Assert.AreEqual(0,commands.SeriesLookups.Count)
        LegacyInteropChartCommandTests.Capture("kite-label-" & member & "-" & showLabels & ".txt",commands)
        Assert.IsNull(AppGlobals.app)
    End Sub
End Class
