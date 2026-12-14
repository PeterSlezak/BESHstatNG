Option Strict On
Imports System
Imports System.Linq
Imports System.Collections.Generic
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.Office.Interop.Excel

''' <summary>The native Normality report-first route. The form supplies Excel boundary operations.</summary>
Friend NotInheritable Class WindowsNormalityOutput
    Private Sub New()
    End Sub

    Friend Shared Sub Execute(prepared As WindowsPreparedAssumptionReport, acquire As Func(Of ExcelDnaResultWriter),
                              approve As Func(Of ExcelDnaResultWriter, Integer, Integer, Boolean),
                              addBox As Action(Of ExcelDnaResultWriter))
        Dim writer = acquire()
        Dim tables = prepared.Tables
        Dim report As New ProcessListofResultTables(tables)
        If Not approve(writer, report.TotRows + tables.Count - 1, report.TotCols) Then Return
        report.writeToSheet(writer, True)
        If prepared.Box IsNot Nothing Then addBox(writer)
    End Sub
End Class

''' <summary>MW's accepted chart-first policy, applied to an explicitly owned KS batch.
''' Neither the working MW policy nor the shared Cochran report-first policy changes.</summary>
Friend NotInheritable Class KolmogorovSmirnovChartOutput
    Private Sub New()
    End Sub
    Friend Shared Sub Execute(Of T As Class)(guard As OptionalChartInputGuard,
                                            prepare As Func(Of WindowsPreparedAssumptionReport),
                                            acquire As Func(Of ExcelDnaResultWriter),
                                            bind As Action(Of OptionalChartInputGuard, ExcelDnaResultWriter),
                                            approve As Func(Of ExcelDnaResultWriter, Integer, Integer, Boolean),
                                            create As Func(Of ExcelDnaResultWriter, KolmogorovSmirnovPlotSpec, Integer, T),
                                            addBox As Func(Of ExcelDnaResultWriter, WindowsPreparedAssumptionReport, Double),
                                            reportBottom As Func(Of ExcelDnaResultWriter, Double),
                                            move As Func(Of ExcelDnaResultWriter, T, Double, Double),
                                            discard As Action(Of T), failure As Action(Of Exception))
        guard.EnsureCurrent()
        Dim prepared = prepare(), tables = prepared.Tables
        Dim charts = KolmogorovSmirnovChartPreparation.Prepare(prepared.Computation.KolmogorovSmirnov)
        tables.Add(charts.StatusTable.ToLegacyTable())
        guard.EnsureCurrent()
        guard.FreezeInput()
        Dim writer = acquire()
        bind(guard, writer)
        Dim report As New ProcessListofResultTables(tables)
        Dim approved As Func(Of Boolean) = Function()
            guard.EnsureCurrent()
            Dim consent = approve(writer, report.TotRows + tables.Count - 1, report.TotCols)
            guard.EnsureCurrent()
            Return consent
        End Function
        Dim box As Func(Of Double) = Nothing
        If prepared.Box IsNot Nothing Then box = Function() addBox(writer, prepared)
        Execute(guard, charts, approved, Function(spec, index) create(writer, spec, index),
                Sub() report.writeToSheet(writer, True), box, Function() reportBottom(writer),
                Function(item, top) move(writer, item, top), discard, failure)
    End Sub

    Friend Shared Sub Execute(Of T As Class)(guard As OptionalChartInputGuard,prepared As KolmogorovSmirnovPreparedCharts,approved As Func(Of Boolean),createOne As Func(Of KolmogorovSmirnovPlotSpec,Integer,T),write As System.Action,box As Func(Of Double),reportBottom As Func(Of Double),moveOne As Func(Of T,Double,Double),discardOne As Action(Of T),failure As Action(Of Exception))
        Dim wrote=False,notified=False
        Dim checkpoint As System.Action=Sub() guard?.EnsureCurrent()
        Dim discard As Action(Of IReadOnlyList(Of T))=Sub(items)
            For Each item In items
                Try : discardOne(item) : Catch : End Try
            Next
        End Sub
        Dim create As Func(Of IReadOnlyList(Of T))=Function()
            Dim specs=prepared.Specs.Where(Function(s) s.Available).ToArray()
            If specs.Length=0 Then Throw New InvalidOperationException(prepared.Diagnostic)
            Dim owned As New List(Of T)
            Try
                For index=0 To specs.Length-1
                    checkpoint()
                    Dim item=createOne(specs(index),index)
                    If item Is Nothing Then Throw New InvalidOperationException("KS chart factory returned no owned chart.")
                    owned.Add(item)
                    checkpoint()
                Next
                Return owned.AsReadOnly()
            Catch
                discard(owned)
                Throw
            End Try
        End Function
        Dim notice As Action(Of Exception)=Sub(ex)
            notified=True
            If failure Is Nothing Then Throw ex
            failure(ex)
        End Sub
        MannWhitneyChartOutput.Execute(approved,create,Sub()
            checkpoint() : write() : wrote=True
        End Sub,box,reportBottom,Sub(items,top)
            Dim nextTop=top
            For Each item In items
                checkpoint() : nextTop=moveOne(item,nextTop)+24 : checkpoint()
            Next
        End Sub,discard,Function() If(guard Is Nothing,False,guard.Checkpoint()),notice)
        If wrote AndAlso prepared.HasUnavailable AndAlso Not notified Then
            checkpoint() : notice(New InvalidOperationException(prepared.Diagnostic))
        End If
    End Sub
End Class

Friend NotInheritable Class KolmogorovSmirnovOwnedChart
    Private Sub New(shape As ChartObject,width As Double,height As Double)
        Me.Shape=shape : Me.Width=width : Me.Height=height
    End Sub
    Friend ReadOnly Property Shape As ChartObject
    Friend ReadOnly Property Width As Double
    Friend ReadOnly Property Height As Double
    Friend Shared Function Capture(chart As Chart) As KolmogorovSmirnovOwnedChart
        Try
            Dim shape=DirectCast(chart.Parent,ChartObject),width=shape.Width,height=shape.Height
            If Double.IsNaN(width) OrElse Double.IsInfinity(width) OrElse width<=0 OrElse Double.IsNaN(height) OrElse Double.IsInfinity(height) OrElse height<=0 Then Throw New InvalidOperationException("KS chart dimensions are unavailable.")
            Return New KolmogorovSmirnovOwnedChart(shape,width,height)
        Catch
            Try : DirectCast(chart.Parent,ChartObject).Delete() : Catch : End Try
            Throw
        End Try
    End Function
    Friend Function Move(left As Double,top As Double) As Double
        If Shape.Width<>Width Then Shape.Width=Width
        If Shape.Height<>Height Then Shape.Height=Height
        Shape.Left=left : Shape.Top=top
        Return top+Height
    End Function
End Class
