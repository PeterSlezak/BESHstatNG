Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports FrozenMultivariateChart
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel=Microsoft.Office.Interop.Excel

<TestClass><DoNotParallelize>
Public Class CorrespondenceCaptionCommandTests
    Private Shared Function Tables(inputTables As IEnumerable(Of ResultTable)) As String()
        Dim cells As New List(Of String)
        For Each table In inputTables
            Dim prepared=table.ToOutputModel(),values=prepared.Values
            cells.Add("table:" & prepared.TitleRows & ":" & prepared.HeaderTopRows & ":" & prepared.HeaderLeftColumns & ":" & prepared.FooterRows & ":" & values.GetLength(0) & ":" & values.GetLength(1))
            cells.Add("pcols:" & String.Join(",",prepared.PvalueColumns))
            For Each address In prepared.PvalueCells
                cells.Add("pcell:" & address.BodyRow & ":" & address.BodyColumn)
            Next
            For Each value As Object In values
                If value Is Nothing Then
                    cells.Add("Nothing")
                ElseIf TypeOf value Is Double Then
                    cells.Add("Double:" & BitConverter.DoubleToInt64Bits(CDbl(value)).ToString("X16",CultureInfo.InvariantCulture))
                Else
                    cells.Add(value.GetType().FullName & ":" & Convert.ToString(value,CultureInfo.InvariantCulture))
                End If
            Next
        Next
        Return cells.ToArray()
    End Function
    Private Shared Function CoreBits(model As CA) As Long()
        Dim values As New List(Of Double)
        values.AddRange(model.Eigenvalues) : values.AddRange(model.Percents.Cast(Of Double)())
        For axis=0 To model.FactorCount-1
            values.AddRange(model.RowFactors(axis)) : values.AddRange(model.ColFactors(axis))
            values.AddRange(model.RowContribution(axis)) : values.AddRange(model.ColContribution(axis))
        Next
        Return values.Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray()
    End Function

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualCorrespondenceAxesUseOwningIndividualPercentAndPreserveTwoAxisAvailability(actualTwoAxis As Boolean)
        Dim model As CA
        If actualTwoAxis Then
            Dim data=MultivariateOutputFixture.CaData(0)
            Dim labels=Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2strArray(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data.FinalData,0))
            Dim input=WindowsMultivariateWorkflowAdapter.CaptureLabelledCa(data,labels)
            Dim counts=WindowsMultivariateWorkflowAdapter.ConvertLabelledCaCounts(data,input)
            model=New CA : model.data(counts,labels,data.varNames.Skip(1).ToArray()) : model.Calculate()
            Assert.AreEqual(2,model.FactorCount)
            Assert.AreEqual(2,model.Percents.GetLength(0),"This accepted actual result has no third percent row to read or require.")
        Else
            Dim data=MultivariateOutputFixture.McaData(5),input=WindowsMultivariateWorkflowAdapter.Capture(MultivariateAnalysisKind.MCA,data)
            model=New CA : model.DataMultiple(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2strArray(data.FinalData),input.VariableNames) : model.Calculate()
            Assert.IsTrue(model.IsMultiple) : Assert.IsTrue(model.FactorCount>=3)
        End If
        Dim percent=model.Percents,coreBefore=CoreBits(model),owningTables=model.wrapResults(),tablesBefore=Tables(owningTables)
        Dim inertia=owningTables(If(model.IsMultiple,1,0)).ToOutputModel(),bodyFirst=inertia.TitleRows+inertia.HeaderTopRows
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(percent(0,0)),BitConverter.DoubleToInt64Bits(CDbl(inertia.Values(bodyFirst,2))),"The owning statistical table individual Percent column supplies Factor 1.")
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(percent(1,0)),BitConverter.DoubleToInt64Bits(CDbl(inertia.Values(bodyFirst+1,2))),"The owning statistical table individual Percent column supplies Factor 2.")
        Dim expectedX=MultivariateChartPresentation.CorrespondenceCaption(percent(0,0),1)
        Dim expectedY=MultivariateChartPresentation.CorrespondenceCaption(percent(1,0),2)
        Assert.AreNotEqual(MultivariateChartPresentation.CorrespondenceCaption(percent(1,1),1),expectedX,"The independent fixture distinguishes individual factor-1 percent from cumulative factor-2 percent.")
        Dim columns=MultivariateChartPresentation.CorrespondenceSeries(model,False),rows=MultivariateChartPresentation.CorrespondenceSeries(model,True)
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands,prior As New LegacyInteropChartCommandTests.NativeCommands
        Try
            graphics.CorrespondenceAnalysisPlotExcel.CorrespondencePlot(model,commands.Native(Of InteropExcel.Worksheet)())
        Finally
            LegacyInteropChartCommandTests.Capture("ca-owning-individual-percent-" & actualTwoAxis & ".txt",commands)
        End Try
        Assert.AreEqual(expectedX,commands.AxisTitleValues(-1),"Factor 1 caption uses owning table individual Percent (row0,col0), not cumulative percent.")
        Assert.AreEqual(expectedY,commands.AxisTitleValues(-2),"Factor 2 caption uses owning table individual Percent (row1,col0), not cumulative percent or a third factor.")
        LegacyInteropChartCommandTests.Bits(columns.XValues,commands.Series(0).X) : LegacyInteropChartCommandTests.Bits(columns.YValues,commands.Series(0).Y)
        If actualTwoAxis Then
            LegacyInteropChartCommandTests.Bits(rows.XValues,commands.Series(1).X) : LegacyInteropChartCommandTests.Bits(rows.YValues,commands.Series(1).Y)
        Else
            Assert.AreEqual(1,commands.Series.Where(Function(series) series.Marker>0).Count(),"MCA continues to suppress row points.")
        End If
        CollectionAssert.AreEqual(coreBefore,CoreBits(model))
        CollectionAssert.AreEqual(tablesBefore,Tables(model.wrapResults()))
        Assert.AreEqual(1,commands.Allocations) : Assert.AreEqual(0,commands.Deletes) : Assert.AreEqual(0,prior.Deletes)
        Assert.IsNull(AppGlobals.app)
    End Sub

    <TestMethod>
    Public Sub ActualCorrespondenceMapBindsAllFourSeriesBeforeRequiredDomains()
        'The accepted frozen geometry model has three axes and supplies all map fields.
        'This probe isolates command ordering; caption meaning has separate actual-result probes.
        Dim model=MultivariateGeometryCases.CaModel(3),before=CoreBits(model)
        Dim columns=MultivariateChartPresentation.CorrespondenceSeries(model,False),rows=MultivariateChartPresentation.CorrespondenceSeries(model,True)
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands
        Try
            graphics.CorrespondenceAnalysisPlotExcel.CorrespondencePlot(model,commands.Native(Of InteropExcel.Worksheet)())
        Finally
            LegacyInteropChartCommandTests.Capture("ca-map-data-before-required-domains.txt",commands)
        End Try
        Assert.AreEqual(4,commands.Series.Count)
        Dim lastData=commands.Events.FindLastIndex(Function(item) item.EndsWith(".set_Values",StringComparison.Ordinal))
        Dim firstDomain=commands.Events.FindIndex(Function(item) item.EndsWith(".set_MinimumScale",StringComparison.Ordinal))
        Assert.IsTrue(lastData>=0 AndAlso firstDomain>lastData,"Actual column, row and both zero-reference series bind before any required domain setter.")
        LegacyInteropChartCommandTests.Bits(columns.XValues,commands.Series(0).X) : LegacyInteropChartCommandTests.Bits(columns.YValues,commands.Series(0).Y)
        LegacyInteropChartCommandTests.Bits(rows.XValues,commands.Series(1).X) : LegacyInteropChartCommandTests.Bits(rows.YValues,commands.Series(1).Y)
        CollectionAssert.AreEqual(before,CoreBits(model))
        Assert.AreEqual(1,commands.Allocations) : Assert.AreEqual(0,commands.Deletes)
        Assert.IsNull(AppGlobals.app)
    End Sub
End Class
