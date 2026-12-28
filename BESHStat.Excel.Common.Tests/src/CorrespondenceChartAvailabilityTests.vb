Option Explicit On
Option Strict On
Option Infer On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class CorrespondenceChartAvailabilityTests
    Private Shared Function NumericSnapshot(model As CA) As String()
        Dim values As New List(Of String)
        Dim arrays As New List(Of Array) From {model.Eigenvalues, model.Percents}
        For axis=0 To model.FactorCount-1
            arrays.Add(model.RowFactors(axis)) : arrays.Add(model.ColFactors(axis))
            arrays.Add(model.RowContribution(axis)) : arrays.Add(model.ColContribution(axis))
        Next
        For Each payload As Array In arrays
            values.Add(payload.GetType().FullName & ":" & String.Join(",",Enumerable.Range(0,payload.Rank).Select(Function(axis) payload.GetLength(axis))))
            For Each value As Double In payload
                values.Add(BitConverter.DoubleToInt64Bits(value).ToString("X16",CultureInfo.InvariantCulture))
            Next
        Next
        Return values.ToArray()
    End Function

    Private Shared Function TableSnapshot(tables As IEnumerable(Of ResultTable)) As String()
        Dim result As New List(Of String)
        For Each table In tables
            Dim prepared=table.ToOutputModel(),values=prepared.Values
            result.Add("table:" & prepared.IsResultTable & ":" & prepared.TitleRows & ":" & prepared.HeaderTopRows & ":" & prepared.HeaderLeftColumns & ":" & prepared.FooterRows & ":" & values.GetLength(0) & ":" & values.GetLength(1))
            result.Add("pcols:" & String.Join(",",prepared.PvalueColumns))
            For Each address In prepared.PvalueCells
                result.Add("pcell:" & address.BodyRow & ":" & address.BodyColumn)
            Next
            For Each value As Object In values
                If value Is Nothing Then
                    result.Add("Nothing")
                ElseIf TypeOf value Is Double Then
                    result.Add("Double:" & BitConverter.DoubleToInt64Bits(CDbl(value)).ToString("X16",CultureInfo.InvariantCulture))
                Else
                    result.Add(value.GetType().FullName & ":" & Convert.ToString(value,CultureInfo.InvariantCulture))
                End If
            Next
        Next
        Return result.ToArray()
    End Function

    <DataTestMethod><DataRow(0,0)><DataRow(5,3)>
    Public Sub AcceptedMcaFieldsDetermineOnlyActuallyAvailableViewsWithoutMutatingResults(caseNumber As Integer, expectedAvailable As Integer)
        Dim data=MultivariateOutputFixture.McaData(caseNumber),model As New CA
        Dim input=MultivariateOutputFixture.Input(MultivariateAnalysisKind.MCA,data)
        model.DataMultiple(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2strArray(data.FinalData),input.VariableNames)
        model.CalculatePortable(System.Threading.CancellationToken.None)
        Dim projection=MultivariateComponentProjectionPolicy.Mca(New MultivariateMcaTransformIntent(input,False),model,data.FinalData)
        Dim tables=projection.ToReport(model.wrapResults()).LegacyTables()
        Dim numbers=NumericSnapshot(model),cells=TableSnapshot(tables)
        Dim diagnostics=projection.PlotData.Select(Function(binding) MultivariateChartPresentation.CorrespondencePlotDiagnostic(binding.Request,model,binding)).ToArray()
        Assert.AreEqual(3,diagnostics.Length)
        Assert.AreEqual(expectedAvailable,diagnostics.Count(Function(message) message=String.Empty))
        If caseNumber=0 Then
            Assert.AreEqual(1,model.FactorCount)
            CollectionAssert.AreEqual(New String(){"Correspondence map unavailable: total inertia is zero.",
                "Column contribution axis 1 unavailable: total inertia is zero.",
                "Column contribution axis 2 unavailable: total inertia is zero."},diagnostics)
            Assert.IsFalse(projection.PlotData(2).RowPointShape.Available)
            Assert.AreEqual(0, model.ResolvedFactorCount)
            Assert.AreEqual(0.0R, model.Eigenvalues.Single())
        Else
            Assert.IsTrue(model.FactorCount>=2)
            Assert.IsTrue(diagnostics.All(Function(message) message=String.Empty))
        End If
        CollectionAssert.AreEqual(numbers,NumericSnapshot(model))
        CollectionAssert.AreEqual(cells,TableSnapshot(tables))
    End Sub

    <TestMethod>
    Public Sub AcceptedSimpleCaTwoAxesAreAvailableUsingIndividualInertiaCaptionFields()
        Dim data=MultivariateOutputFixture.CaData(0)
        Dim counts=LegacyMultivariateOutputLayout.LabelledCounts(data)
        Dim labels=Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2strArray(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data.FinalData,0))
        Dim input=MultivariateCorrespondenceInputPolicy.Labelled(data.nRows,data.nCols,data.varNames,data.RowIds,labels),model As New CA
        model.data(counts,labels,data.varNames.Skip(1).ToArray()) : model.Calculate()
        Dim projection=MultivariateComponentProjectionPolicy.SimpleCa(input,model,counts)
        Dim tables=MultivariateComponentProjectionPolicy.CaReport(projection,counts,model.wrapResults()).LegacyTables()
        Dim numbers=NumericSnapshot(model),cells=TableSnapshot(tables),percent=model.Percents
        Assert.AreEqual(2,model.FactorCount)
        Assert.AreEqual(2,percent.GetLength(0),"A valid two-axis map must not require a fabricated third percent row.")
        Assert.AreEqual(5,projection.PlotData.Count)
        For Each binding In projection.PlotData
            Assert.AreEqual(String.Empty,MultivariateChartPresentation.CorrespondencePlotDiagnostic(binding.Request,model,binding))
        Next
        Assert.AreEqual(String.Empty,MultivariateChartPresentation.CorrespondenceMapDiagnostic(model))
        Assert.IsFalse(Double.IsNaN(percent(0,0))) : Assert.IsFalse(Double.IsNaN(percent(1,0)))
        Assert.AreNotEqual(BitConverter.DoubleToInt64Bits(percent(1,0)),BitConverter.DoubleToInt64Bits(percent(1,1)),"Individual second-axis percent differs from cumulative percent.")
        CollectionAssert.AreEqual(numbers,NumericSnapshot(model))
        CollectionAssert.AreEqual(cells,TableSnapshot(tables))
    End Sub
End Class
