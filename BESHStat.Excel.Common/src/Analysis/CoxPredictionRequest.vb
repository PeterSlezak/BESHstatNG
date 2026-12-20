Option Strict On

Imports System
Imports System.Linq

''' <summary>New predictor observations and their ordered, possibly repeated evaluation times.</summary>
Public NotInheritable Class CoxPredictionRequest
    Public Const MaximumTimeSlots As Integer = 512
    Private ReadOnly _times As Double()

    Public Sub New(profiles As RegressionPredictionRequest, times As Double())
        If profiles Is Nothing Then Throw New ArgumentNullException(NameOf(profiles))
        If times Is Nothing OrElse times.Length = 0 OrElse times.Length > MaximumTimeSlots OrElse
            times.Any(Function(time) Not CoxFitAvailability.Finite(time) OrElse time < 0) Then
            Throw New ArgumentException("Supply 1 to 512 finite nonnegative Cox time slots.", NameOf(times))
        End If
        Me.Profiles = profiles
        _times = DirectCast(times.Clone(), Double())
    End Sub

    Public ReadOnly Property Profiles As RegressionPredictionRequest
    Public ReadOnly Property Times As Double()
        Get
            Return DirectCast(_times.Clone(), Double())
        End Get
    End Property
End Class
