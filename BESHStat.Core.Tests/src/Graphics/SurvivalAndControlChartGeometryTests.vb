Option Explicit On
Option Strict On
Option Infer On
Imports BESHStatNG.Core.survival
Imports System
Imports System.Linq
Imports System.Globalization
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG, BESHStatNG.Core
Imports SurvivalControlChartReference
<TestClass> Public Class SurvivalControlChartGeometryTests
Public Shared Function Result(action As Func(Of Object)) As String
Try
Return SurvivalAndControlChartGeometryCases.Snapshot(action())
Catch ex As Exception
Dim a=TryCast(ex,ArgumentException)
Return ex.GetType().FullName & ":" & If(a Is Nothing,"",a.ParamName)
End Try
End Function
Public Shared Function Project(data As Global.BESHStatNG.Core.survival.KaplanMeierPlotData,group As Integer,role As Integer) As KaplanMeierSeries
Select Case role
Case 0:Return KaplanMeierSeriesGeometry.Survival(data,group)
Case 1:Return KaplanMeierSeriesGeometry.Censor(data,group)
Case Else:Return KaplanMeierSeriesGeometry.Confidence(data,group,role=2)
End Select
End Function
<DataTestMethod><DataRow(0)><DataRow(1)><DataRow(2)><DataRow(3)>
Public Sub FrozenOriginalKMLoopsAndExceptions(role As Integer)
Dim old=GetType(SurvivalAndControlChartGeometryReference).GetMethod("KM" & role)
For i=0 To 151
            For group = 0 To 3
                Dim ingroup As Integer = group
                Dim data = SurvivalAndControlChartGeometryCases.KM(i)
                Dim ii As Integer = i
                Dim expected = Result(Function()
                                          Try
                                              Dim captured = DirectCast(old.Invoke(Nothing, New Object() {data, ingroup}), Object())
                                              If role >= 2 AndAlso ii Mod 19 = 9 Then
                                                  Dim oldX = DirectCast(captured(0), Double()), oldY = DirectCast(captured(1), Double())
                                                  If oldX.Length <> oldY.Length Then
                                                      'Only the extra input-time fixture had an unwritten X
                                                      'slot without any Y/CI value. Preserve every real vertex.
                                                      Assert.AreEqual(oldY.Length + 1, oldX.Length)
                                                      Assert.AreEqual(0L, BitConverter.DoubleToInt64Bits(oldX.Last()))
                                                      captured(0) = oldX.Take(oldY.Length).ToArray()
                                                  End If
                                              End If
                                              Return captured
                                          Catch ex As Reflection.TargetInvocationException
                                              Throw ex.InnerException
                                          End Try
                                      End Function)
                Dim actual = Result(Function()
                                        Dim p = Project(data, ingroup, role)
                                        Return New Object() {p.XValues, p.YValues, p.AssignValues}
                                    End Function)
                Assert.AreEqual(expected, actual, "case " & i & " group " & group & " role " & role)
            Next : Next
End Sub
<DataTestMethod><DataRow(0)><DataRow(1)><DataRow(2)><DataRow(3)>
Public Sub EveryKMVectorSnapshotAndLiveNextRead(role As Integer)
Dim data=SurvivalAndControlChartGeometryCases.KM(19), p=Project(data,0,role)
Dim before=SurvivalAndControlChartGeometryCases.Snapshot(New Object(){p.XValues,p.YValues,p.XSourceSlots,p.YSourceSlots})
For Each prop In p.GetType().GetProperties().Where(Function(v) v.PropertyType.IsArray)
Dim a=DirectCast(prop.GetValue(p,Nothing),Array)
If a.Length>0 Then a.SetValue(Convert.ChangeType(99,a.GetType().GetElementType()),0)
Next
data.SurvivalProbability(0,0)=99:data.SurvivalTime(0)=77:data.UpperConfidenceLimit(0,0)=88:data.CensorMarkerProbability(0,0)=66
Assert.AreEqual(before,SurvivalAndControlChartGeometryCases.Snapshot(New Object(){p.XValues,p.YValues,p.XSourceSlots,p.YSourceSlots}))
Assert.AreEqual(0,p.SourceGroupOrdinal)
End Sub
<TestMethod> Public Sub LegacyOriginCensorBlankAndUnassignedCITrailingSlots()
Dim d=SurvivalAndControlChartGeometryCases.KM(19)
d.CensoredCountByGroup=New Integer(){0,1}:d.SurvivalTime=d.SurvivalTime.Concat(New Double(){10}).ToArray()
Dim curve=KaplanMeierSeriesGeometry.Survival(d,0),ci=KaplanMeierSeriesGeometry.Confidence(d,0,True),censor=KaplanMeierSeriesGeometry.Censor(d,0)
Assert.AreEqual(0.0,curve.XValues(0)):Assert.AreEqual(1.0,curve.YValues(0)):Assert.AreEqual(-1,curve.XSourceSlots(0))
CollectionAssert.AreEqual(curve.XValues,ci.XValues)
CollectionAssert.AreEqual(curve.XSourceSlots,ci.XSourceSlots)
Assert.AreEqual(ci.XValues.Length,ci.YValues.Length)
Assert.AreEqual(d.SurvivalProbability.GetLength(0)-1,ci.XSourceSlots.Last())
Assert.AreEqual(BitConverter.DoubleToInt64Bits(d.UpperConfidenceLimit(3,0)),BitConverter.DoubleToInt64Bits(ci.YValues.Last()))
Assert.IsFalse(censor.AssignValues):Assert.AreEqual(1,censor.XValues.Length):Assert.AreEqual(-2,censor.XSourceSlots(0))
End Sub
<DataTestMethod><DataRow(0, "")><DataRow(0, "sk-SK")><DataRow(1, "")><DataRow(1, "sk-SK")><DataRow(2, "")><DataRow(2, "sk-SK")><DataRow(3, "")><DataRow(3, "sk-SK")>
Public Sub CensorMarkersAtTiedTimesFollowPostEventRiskSet(scenario As Integer, culture As String)
Dim saved=CultureInfo.CurrentCulture
Try
CultureInfo.CurrentCulture=CultureInfo.GetCultureInfo(culture)
Dim times As Double(),status As Integer(),expected As Double()
Select Case scenario
Case 0
times={0.5,1,1,2}:status={1,1,0,0}:expected={0.5,0.5}
Case 1
times={1,1,1,2}:status={1,1,0,0}:expected={0.5,0.5}
Case 2
times={0,0,1}:status={1,0,1}:expected={2.0/3.0}
Case Else
times={1,1,2,3}:status={1,0,1,0}:expected={0.75,0.375}
End Select
Dim records As New Collections.Generic.List(Of SurvivalRecord)
For i=0 To times.Length-1
records.Add(New SurvivalRecord With {.Time=times(i),.Censorship=status(i),.Group=0,.strGroup="Žluťoučký",.Stratum="0",.strStratum="0",.Index=101+i*6})
Next
Dim before=records.Select(Function(r) r.Index).ToArray(),model As New Survival_KM_LR(records),plot=model.GetKaplanMeierPlotData()
Assert.AreEqual(expected.Length,plot.CensoredCountByGroup(0))
Dim marker=KaplanMeierSeriesGeometry.Censor(plot,0),slot=0
For i=0 To records.Count-1
If records(i).Censorship<>0 Then Continue For
Assert.AreEqual(records(i).Time,marker.XValues(slot))
Assert.AreEqual(expected(slot),marker.YValues(slot),0.000000000001,"Independent post-event product-limit probability")
Assert.AreEqual(BitConverter.DoubleToInt64Bits(plot.CensorMarkerProbability(slot,0)),BitConverter.DoubleToInt64Bits(marker.YValues(slot)),"Exact prepared result projection")
slot+=1
Next
CollectionAssert.AreEqual(before,records.Select(Function(r) r.Index).ToArray())
CollectionAssert.AreEqual(Enumerable.Range(0,expected.Length).ToArray(),marker.XSourceSlots)
Assert.AreEqual("Žluťoučký",plot.GroupLabels(0))
Finally
CultureInfo.CurrentCulture=saved
End Try
End Sub
<TestMethod> Public Sub SparseCensorCountFailureStaysAtCensorPhase()
Dim d=SurvivalAndControlChartGeometryCases.KM(20)
d.CensoredCountByGroup=New Integer(){1}
KaplanMeierSeriesGeometry.Survival(d,1)
Assert.ThrowsException(Of IndexOutOfRangeException)(Sub() KaplanMeierSeriesGeometry.Censor(d,1))
End Sub
<TestMethod> Public Sub CoxOriginalScalingVectorsAndValidation()
For i=0 To 151
Dim x=SurvivalAndControlChartGeometryCases.Numbers(i),y=SurvivalAndControlChartGeometryCases.Numbers(If(i Mod 3=0,i+1,i))
Assert.AreEqual(Result(Function() SurvivalAndControlChartGeometryReference.Cox(x,y)),Result(Function()
CoxCurveGeometry.Validate(x,y)
If x.Length=0 Then Return Nothing
Dim scale=CoxCurveGeometry.Axis(x)
Return New Object(){CoxCurveGeometry.Snapshot(x),CoxCurveGeometry.Snapshot(y),scale.Min,scale.Max,scale.Scale,0.0,1.0,0.2,"Baseline","Cox - Survival plot","Survival Probability","Time"}
End Function),"Cox " & i)
Next
Dim input As Double()={-0.0,1},p=CoxCurveGeometry.Snapshot(input)
input(0)=42:Assert.AreEqual(Long.MinValue,BitConverter.DoubleToInt64Bits(p(0)))
End Sub
<TestMethod> Public Sub FrozenOriginalZonesAndDeepCopies()
For i=0 To 151
Dim points=SurvivalAndControlChartGeometryCases.Points(i),minimum=New Double(){-5,-0.0,0,Double.NaN,Double.NegativeInfinity}(i Mod 5), bands As New SpcZoneBands(points,minimum)
Dim expected=SurvivalAndControlChartGeometryReference.Bands(points,minimum),actual As New Collections.Generic.List(Of Object) From {bands.ValidPointCount}
For Each vector In bands.Values:actual.Add(vector.Select(Function(v) If(v.HasValue,CType(v.Value,Object),Nothing)).ToArray()):Next
Assert.AreEqual(SurvivalAndControlChartGeometryCases.Snapshot(expected),SurvivalAndControlChartGeometryCases.Snapshot(actual.ToArray()),"bands " & i)
Dim before=SurvivalAndControlChartGeometryCases.Snapshot(bands.Values),first=bands.Values
If first(0).Length>0 Then first(0)(0)=99:first(1)=Nothing
If points.Length>0 Then points(0)=Nothing
Assert.AreEqual(before,SurvivalAndControlChartGeometryCases.Snapshot(bands.Values))
Next
End Sub
<TestMethod> Public Sub RepeatedConcurrentGettersAreDeterministic()
Dim points=SurvivalAndControlChartGeometryCases.Points(19),bands As New SpcZoneBands(points,-5)
Dim d=SurvivalAndControlChartGeometryCases.KM(19),curve=KaplanMeierSeriesGeometry.Survival(d,0)
Dim expected=SurvivalAndControlChartGeometryCases.Snapshot(New Object(){bands.Values,curve.XValues,curve.YValues,curve.XSourceSlots})
Threading.Tasks.Parallel.For(0,32,Sub(i)
Assert.AreEqual(expected,SurvivalAndControlChartGeometryCases.Snapshot(New Object(){bands.Values,curve.XValues,curve.YValues,curve.XSourceSlots}))
End Sub)
End Sub
End Class
