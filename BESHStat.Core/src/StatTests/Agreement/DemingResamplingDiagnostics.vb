Option Explicit On
Option Strict On

Namespace Agreement
    ''' <summary>Completed paired bootstrap and BCa leave-one-out census.</summary>
    Public NotInheritable Class DemingResamplingDiagnostics
        Friend Sub New(requested As Integer, attempted As Integer, usable As Integer, seedUsed As Integer,
                       jackknifeAttempted As Integer, jackknifeUsable As Integer, reason As String)
            Me.Requested = requested
            Me.Attempted = attempted
            Me.Usable = usable
            Me.SeedUsed = seedUsed
            Me.JackknifeAttempted = jackknifeAttempted
            Me.JackknifeUsable = jackknifeUsable
            Me.Reason = reason
        End Sub

        Public ReadOnly Property Requested As Integer
        Public ReadOnly Property Attempted As Integer
        Public ReadOnly Property Usable As Integer
        Public ReadOnly Property SeedUsed As Integer
        Public ReadOnly Property JackknifeAttempted As Integer
        Public ReadOnly Property JackknifeUsable As Integer
        Public ReadOnly Property Reason As String
        Public ReadOnly Property Rejected As Integer
            Get
                Return Attempted - Usable
            End Get
        End Property
        Public ReadOnly Property IntervalAvailable As Boolean
            Get
                Return Reason Is Nothing
            End Get
        End Property

        Friend Shared Function MeetsBootstrapThreshold(usable As Integer, requested As Integer) As Boolean
            Return usable >= 200 AndAlso 10L * usable >= 9L * requested
        End Function
    End Class
End Namespace
