Option Explicit On
Option Strict On
Option Infer On
Imports BESHStatNG.Core.survival
Imports System
Imports System.Linq
Imports System.Globalization
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.StatisticalProcessControl
Imports SurvivalControlChartReference
<TestClass> Public Class SurvivalControlChartPresentationTests
Public Shared Function Snapshot(plan As SpcPanelPresentation) As Object()
Return plan.Series.Select(Function(v) CType(New Object(){v.Role.ToString(),v.Name,v.Values.Select(Function(x) If(x.HasValue,CType(x.Value,Object),Nothing)).ToArray(),v.LastValueOrdinal,v.ShowLimitLabel,v.HideLegend},Object)).ToArray()
End Function
<DataTestMethod><DataRow("")><DataRow("sk-SK")>
Public Sub AllFrozenSpcOptionsOrderAdmissionAndLastLabels(culture As String)
Dim saved=CultureInfo.CurrentCulture
Try
CultureInfo.CurrentCulture=CultureInfo.GetCultureInfo(culture)
For i=0 To 191
Dim p As SpcPanelSeriesProjection=Nothing
Try
p=OriginalControlChartSignalPresentation.Panel(i)
Catch ex As ArgumentException
Assert.AreEqual("points",ex.ParamName)
Assert.IsFalse(SurvivalAndControlChartGeometryCases.Points(i).Any(Function(v) v IsNot Nothing),"Frozen Core empty-panel rejection")
Continue For
End Try
Dim spec=OriginalControlChartSignalPresentation.Specifications(i),plan As New SpcPanelPresentation(p,spec,i Mod 4,(i And 4)<>0,(i And 8)<>0,(i And 16)<>0,(i And 32)<>0,(i And 64)<>0)
Dim expected=OriginalControlChartSignalPresentation.Series(p,spec,i Mod 4,(i And 4)<>0,(i And 8)<>0,(i And 16)<>0,(i And 32)<>0,(i And 64)<>0)
Assert.AreEqual(SurvivalAndControlChartGeometryCases.Snapshot(expected),SurvivalAndControlChartGeometryCases.Snapshot(Snapshot(plan)),"profile " & i)
Assert.AreEqual(i Mod 4=2 OrElse i Mod 4=3,plan.IncludesBands)
Dim before=SurvivalAndControlChartGeometryCases.Snapshot(Snapshot(plan))
For Each plotted As SpcSeriesIntent In plan.Series
Dim values=plotted.Values
If values.Length>0 Then values(0)=99
Next
Assert.AreEqual(before,SurvivalAndControlChartGeometryCases.Snapshot(Snapshot(plan)))
Assert.ThrowsException(Of NotSupportedException)(Sub() DirectCast(plan.Series,Collections.Generic.IList(Of SpcSeriesIntent)).Clear())
Next
Finally
CultureInfo.CurrentCulture=saved
End Try
End Sub
<DataTestMethod><DataRow(0)><DataRow(1)><DataRow(2)><DataRow(3)><DataRow(4)><DataRow(5)><DataRow(6)><DataRow(7)><DataRow(8)><DataRow(9)><DataRow(10)><DataRow(11)><DataRow(12)><DataRow(13)><DataRow(14)>
Public Sub ExistingUnivariateEngineFamiliesFeedPresentation(chart As Integer)
Dim result=SpcEngine.Fit(ControlChartPreparationProfile.Request(chart,True))
For Each useSequenceFlag As Boolean In New Boolean(){False,True}
Dim projection=SpcUnivariateChartProjectionPolicy.Project(result,useSequenceFlag)
For Each projectedPanel As SpcPanelSeriesProjection In projection.Panels
CheckPanel(projectedPanel,result.Request.SpecificationLimits)
Next:Next
End Sub
Public Shared Sub CheckPanel(panel As SpcPanelSeriesProjection,spec As SpcSpecificationLimits)
For mode=0 To 3
Dim before=MultivariateControlChartPreparationFixture.Hash(panel)
Dim p As New SpcPanelPresentation(panel,spec,mode,True,True,True,True,False)
Assert.AreEqual(SurvivalAndControlChartGeometryCases.Snapshot(OriginalControlChartSignalPresentation.Series(panel,spec,mode,True,True,True,True,False)),SurvivalAndControlChartGeometryCases.Snapshot(Snapshot(p)))
Dim legacyOptions As New ControlChartRenderingLegacyRenderer.SpcControlChartAppearanceOptions With {.ShowSpecificationLimits=True,.ShowTargetLine=True}
Dim fit As New SpcFitResult(ControlChartRenderingFixture.Request(),New SpcPanelResult(){panel.Panel})
Dim oldAxis=ControlChartRenderingLegacyRenderer.BuildSharedAxisContext(fit,legacyOptions)
Dim oldBounds=ControlChartRenderingLegacyRenderer.ComputeYAxisBounds(panel.Panel,ControlChartRenderingLegacyRenderer.BuildPanelChartData(panel.Panel,oldAxis),spec,legacyOptions)
Dim bounds=SpcPanelPresentation.AxisBounds(panel,spec,True,True)
Assert.AreEqual(BitConverter.DoubleToInt64Bits(oldBounds.Minimum),BitConverter.DoubleToInt64Bits(bounds.Min))
Assert.AreEqual(BitConverter.DoubleToInt64Bits(oldBounds.Maximum),BitConverter.DoubleToInt64Bits(bounds.Max))
Assert.AreEqual(before,MultivariateControlChartPreparationFixture.Hash(panel),"No engine/result/point mutation")
Next
End Sub
<DataTestMethod><DataRow(0)><DataRow(1)><DataRow(2)><DataRow(3)><DataRow(4)><DataRow(5)>
Public Sub ExistingMultivariateEnginesUseSameSharedPresentation(index As Integer)
Dim input=MultivariateControlChartProjectionFixture.Input(index),request=MultivariateControlChartPreparationFixture.Prepare(input,True),result=SpcMultivariate.Fit(request)
Dim report As New SpcMultivariateReportProjection(result)
Dim payload=SpcMultivariateChartProjectionPolicy.Prepare(report,New SpcMultivariateChartIntent("", "",report.Family.Caption))
For Each projectedPanel As SpcPanelSeriesProjection In payload.ProjectSeries(index Mod 2=0).Panels:CheckPanel(projectedPanel,payload.RenderingResult.Request.SpecificationLimits):Next
End Sub
<DataTestMethod><DataRow("")><DataRow("sk-SK")>
Public Sub CaptionsRemainLateAndLocalized(culture As String)
Dim saved=CultureInfo.CurrentCulture
Try
CultureInfo.CurrentCulture=CultureInfo.GetCultureInfo(culture)
Dim d=SurvivalAndControlChartGeometryCases.KM(19)
For i=0 To d.GroupLabels.Length-1
Assert.AreEqual(d.GroupLabels(i),SurvivalChartPresentation.SeriesName(d,i,KaplanMeierSeriesRole.Survival))
Assert.AreEqual("Censored " & d.GroupLabels(i),SurvivalChartPresentation.SeriesName(d,i,KaplanMeierSeriesRole.Censor))
Assert.AreEqual($"{100.0*(1.0-d.Alpha):0.##}% CI " & d.GroupLabels(i),SurvivalChartPresentation.SeriesName(d,i,KaplanMeierSeriesRole.UpperConfidence))
Next
d.GroupLabels(0)="changed":d.Alpha=0.123
Assert.AreEqual($"{100.0*(1.0-d.Alpha):0.##}% CI changed",SurvivalChartPresentation.SeriesName(d,0,KaplanMeierSeriesRole.LowerConfidence))
Assert.AreEqual("Time ()",SurvivalChartPresentation.KmTimeTitle(Nothing))
Assert.IsTrue(SurvivalChartPresentation.DeleteLegend(1,True)):Assert.IsFalse(SurvivalChartPresentation.DeleteLegend(2,True))
Finally
CultureInfo.CurrentCulture=saved
End Try
End Sub
<TestMethod> Public Sub ExistingResidualBlocksRetainOrderAndNoUnsupportedJoin()
Dim intent=SurvivalWorkflowRequests.Cox("Cox|Breslow|base"),ids=intent.Input.Time.RowIds,times=intent.Input.Time.Values
Dim score As Object(,)={{"Score Residuals",Nothing},{"Row ID","x1"},{ids(1),2.5},{ids(0),Double.NaN}}
Dim scalar As Object(,)={{Nothing},{"Martingale Residuals"},{-0.0},{2.0}}
Dim nested As Object()={New Double(){1,-0.0}}
scalar(0,0)=nested
Dim old=CoxReportPolicy.Residuals(intent,New Collections.Generic.List(Of Object(,)) From {score,scalar}),spec=old.ResidualPlotAvailability()
Assert.IsFalse(spec.NativeControlAvailable):Assert.AreEqual(2,spec.Blocks.Count)
Dim a=spec.Blocks(0):Assert.AreEqual("AVAILABLE_DATA_NATIVE_CONTROL_DISABLED",a.PlotAvailability)
Assert.AreEqual("NOT_SUPPORTED_BY_EXISTING_SOURCE",spec.Blocks(1).PlotAvailability)
Dim s=a.Series.Single()
CollectionAssert.AreEqual(New Integer(){ids(1),ids(0)},s.RowIds)
CollectionAssert.AreEqual(New Integer(){1,0},s.ObservationOrdinals)
CollectionAssert.AreEqual(New Double(){times(1),times(0)},s.XValues)
score(2,1)=99:scalar(2,0)=88
Dim raw=a.LegacyValues:raw(2,1)=12
Dim numeric=a.NumericBody:numeric(0,1)=24
Dim x=s.XValues:x(0)=77
Dim y=s.YValues:y(0)=77
Dim rows=s.RowIds:rows(0)=777
Dim predictors=spec.Predictors:predictors(0,0)=777
DirectCast(nested(0),Double())(0)=99
Dim detached=DirectCast(spec.Blocks(1).LegacyValues(0,0),Object())
DirectCast(detached(0),Double())(0)=88
Assert.AreEqual(1.0,DirectCast(DirectCast(spec.Blocks(1).LegacyValues(0,0),Object())(0),Double())(0))
Assert.AreEqual(2.5,s.YValues(0)):Assert.AreEqual(ids(1),s.RowIds(0)):Assert.AreEqual(2.5,CDbl(old.LegacyBlocks()(0)(2,1)))
Assert.AreEqual(Long.MinValue,BitConverter.DoubleToInt64Bits(CDbl(spec.Blocks(1).LegacyValues(2,0))))
End Sub
<TestMethod> Public Sub ActualCoxResidualBlocksAndFirstStratumCurvesRemainAccepted()
Dim intent=SurvivalWorkflowRequests.Cox("Cox|Breslow|strata"),model=intent.CreateCoreModel()
model.Fit(intent.Options.Ties)
Dim blocks=model.wrapResiduals(),data=CoxReportPolicy.Residuals(intent,blocks),before=SurvivalAndControlChartGeometryCases.Snapshot(blocks.ToArray()),payload=data.ResidualPlotAvailability()
Assert.AreEqual(blocks.Count,payload.Blocks.Count)
For i=0 To blocks.Count-1
Assert.AreEqual(SurvivalAndControlChartGeometryCases.Snapshot(blocks(i)),SurvivalAndControlChartGeometryCases.Snapshot(payload.Blocks(i).LegacyValues))
For Each residualSeries As CoxResidualSeries In payload.Blocks(i).Series
For row=0 To residualSeries.RowIds.Length-1
Assert.AreEqual(data.RowIds(residualSeries.ObservationOrdinals(row)),residualSeries.RowIds(row))
Assert.AreEqual(BitConverter.DoubleToInt64Bits(data.Time(residualSeries.ObservationOrdinals(row))),BitConverter.DoubleToInt64Bits(residualSeries.XValues(row)))
Next:Next:Next
Assert.AreEqual(before,SurvivalAndControlChartGeometryCases.Snapshot(data.LegacyBlocks().ToArray()))
Assert.IsFalse(payload.NativeControlAvailable)
End Sub
End Class
