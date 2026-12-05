Option Explicit On
Option Strict On
Imports System

Namespace parametric
    Public Enum GamesHowellUnavailableReason
        UnsupportedDesign
        UnsupportedDegreesOfFreedom
        FamilyWorkLimit
        ProbabilityWorkLimit
        NumericalAccuracy
        DegenerateVariance
        NonrepresentableResult
    End Enum

    ''' <summary>A complete Games-Howell family could not be certified. This is
    ''' method-specific unavailability, never a partial successful pair grid.</summary>
    Public NotInheritable Class GamesHowellUnavailableException
        Inherits ArithmeticException

        Friend Sub New(reason As GamesHowellUnavailableReason, message As String,
                       Optional workUsed As Integer = 0, Optional workLimit As Integer = 0,
                       Optional pairI As Integer = -1, Optional pairJ As Integer = -1)
            MyBase.New(message)
            Me.Reason = reason
            Me.WorkUsed = workUsed
            Me.WorkLimit = workLimit
            Me.PairI = pairI
            Me.PairJ = pairJ
        End Sub

        Public ReadOnly Property Reason As GamesHowellUnavailableReason
        Public ReadOnly Property WorkUsed As Integer
        Public ReadOnly Property WorkLimit As Integer
        Public ReadOnly Property PairI As Integer
        Public ReadOnly Property PairJ As Integer

        Public ReadOnly Property DiagnosticCode As String
            Get
                Select Case Reason
                    Case GamesHowellUnavailableReason.UnsupportedDesign, GamesHowellUnavailableReason.UnsupportedDegreesOfFreedom : Return "GAMES_HOWELL_UNSUPPORTED_DESIGN"
                    Case GamesHowellUnavailableReason.FamilyWorkLimit : Return "GAMES_HOWELL_FAMILY_WORK_LIMIT"
                    Case GamesHowellUnavailableReason.ProbabilityWorkLimit : Return "GAMES_HOWELL_PROBABILITY_WORK_LIMIT"
                    Case GamesHowellUnavailableReason.DegenerateVariance : Return "GAMES_HOWELL_DEGENERATE_VARIANCE"
                    Case GamesHowellUnavailableReason.NonrepresentableResult : Return "GAMES_HOWELL_NONREPRESENTABLE_RESULT"
                    Case Else : Return "GAMES_HOWELL_NUMERICAL_ACCURACY"
                End Select
            End Get
        End Property

        Public ReadOnly Property SafeReason As String
            Get
                Select Case Reason
                    Case GamesHowellUnavailableReason.UnsupportedDesign, GamesHowellUnavailableReason.UnsupportedDegreesOfFreedom : Return "The group design is outside the bounded Games-Howell domain."
                    Case GamesHowellUnavailableReason.FamilyWorkLimit : Return "The Games-Howell family work budget was exhausted."
                    Case GamesHowellUnavailableReason.ProbabilityWorkLimit : Return "A Games-Howell probability work budget was exhausted."
                    Case GamesHowellUnavailableReason.DegenerateVariance : Return "Games-Howell inference requires a positive variance for every compared pair."
                    Case GamesHowellUnavailableReason.NonrepresentableResult : Return "A Games-Howell result is not representable at the input scale."
                    Case Else : Return "Games-Howell could not certify the requested numerical accuracy."
                End Select
            End Get
        End Property
    End Class
End Namespace
