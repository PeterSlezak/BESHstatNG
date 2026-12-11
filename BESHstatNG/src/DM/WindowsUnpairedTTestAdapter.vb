Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.CompilerServices
Imports BESHStatNG.Excel.Common

''' <summary>Necessary native input identity and presentation boundary. Common owns all inference/reports.</summary>
Friend NotInheritable Class WindowsUnpairedTTestAdapter
    Private Sub New()
    End Sub
    Friend Shared Sub Remember(two As TwoGroupsData, admitted As MultiGroupsUnpairedData)
        WindowsIndependentInputIdentity.Remember(two, admitted)
    End Sub
    Friend Shared Sub Transfer(two As TwoGroupsData, data As MultiGroupsUnpairedData)
        WindowsIndependentInputIdentity.Transfer(two, data)
    End Sub
    Friend Shared Function Prepare(data As MultiGroupsUnpairedData, options As UnpairedTTestAnalysisOptions) As WindowsPreparedUnpairedTTest
        Dim prepared = UnpairedTTestApplicationService.Run(WindowsIndependentInputIdentity.Capture(data), options)
        Return New WindowsPreparedUnpairedTTest(prepared)
    End Function
End Class

Friend NotInheritable Class WindowsPreparedUnpairedTTest
    Friend Sub New(prepared As UnpairedTTestApplicationResult)
        Result = prepared
        Tables = prepared.Tables.Select(Function(t) t.ToLegacyTable()).ToList()
        If prepared.BoxPlot IsNot Nothing Then
            Box = New graphics.BoxPlot(prepared.BoxPlot, "")
            Box.Calculate()
            Box.CalcForPlotting()
        End If
    End Sub
    Friend ReadOnly Property Result As UnpairedTTestApplicationResult
    Friend ReadOnly Property Tables As List(Of Global.BESHStatNG.Core.ResultTable)
    Friend ReadOnly Property Box As graphics.BoxPlot
End Class

''' <summary>Shared native source identity boundary; no numerical preparation or host reads.</summary>
Friend NotInheritable Class WindowsIndependentInputIdentity
    Private Shared ReadOnly admissions As New ConditionalWeakTable(Of TwoGroupsData, AssumptionReportInput)
    Private Sub New()
    End Sub
    Friend Shared Sub Remember(two As TwoGroupsData, admitted As MultiGroupsUnpairedData)
        Dim original = WindowsUnivariateInputAdapter.GetOriginalSelection(admitted)
        If original IsNot Nothing Then admissions.Add(two, original)
    End Sub
    Friend Shared Sub Transfer(two As TwoGroupsData, data As MultiGroupsUnpairedData)
        Dim original As AssumptionReportInput = Nothing
        If admissions.TryGetValue(two, original) Then WindowsUnivariateInputAdapter.AttachOriginalSelection(data, original)
    End Sub
    Friend Shared Function Capture(data As MultiGroupsUnpairedData) As SourcedGroupedNumericData
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        Dim original = WindowsUnivariateInputAdapter.GetOriginalSelection(data)
        Dim sources As IEnumerable(Of UnivariateObservationSource) = Nothing
        If original IsNot Nothing Then
            Dim captured = original.Groups
            If Not data.varNames.SequenceEqual(original.Names) OrElse data.X.Length <> captured.Length OrElse
                Not Enumerable.Range(0, captured.Length).All(Function(g) data.X(g).Select(Function(v) BitConverter.DoubleToInt64Bits(v)).SequenceEqual(captured(g).Select(Function(v) BitConverter.DoubleToInt64Bits(v)))) Then Throw New ArgumentException("The independent input no longer matches its captured source observations.")
            sources = original.Sources
        End If
        Return New SourcedGroupedNumericData(data.varNames, data.X, sources)
    End Function
End Class
