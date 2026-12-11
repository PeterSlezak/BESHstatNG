Option Explicit On
Option Strict On
Imports System

''' <summary>Immutable native-compatible choices; histogram is automatic, never an election.</summary>
Public NotInheritable Class MannWhitneyOptions
    Inherits SpreadsheetAnalysisOptions
    Public Sub New(Optional includeShift As Boolean = True, Optional includeDescriptive As Boolean = True,
                   Optional includeBoxPlot As Boolean = True, Optional alpha As Double = 0.05,
                   Optional header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Required,
                   Optional orientation As SpreadsheetGroupedOrientation = SpreadsheetGroupedOrientation.GroupsInColumns)
        If Not [Enum].IsDefined(GetType(SpreadsheetHeaderMode), header) OrElse Not [Enum].IsDefined(GetType(SpreadsheetGroupedOrientation), orientation) Then Throw New ArgumentException("Unknown Mann-Whitney input option.")
        If Double.IsNaN(alpha) OrElse Double.IsInfinity(alpha) OrElse alpha <= 0 OrElse alpha >= 1 Then Throw New ArgumentOutOfRangeException(NameOf(alpha), "Alpha must be finite and between zero and one.")
        Me.IncludeShift = includeShift : Me.IncludeDescriptive = includeDescriptive : Me.IncludeBoxPlot = includeBoxPlot
        Me.Alpha = alpha : Me.Header = header : Me.Orientation = orientation
    End Sub
    Public ReadOnly Property IncludeShift As Boolean
    Public ReadOnly Property IncludeDescriptive As Boolean
    Public ReadOnly Property IncludeBoxPlot As Boolean
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property Header As SpreadsheetHeaderMode
    Public ReadOnly Property Orientation As SpreadsheetGroupedOrientation
End Class
