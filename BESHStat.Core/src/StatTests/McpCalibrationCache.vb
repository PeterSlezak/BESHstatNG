Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Text

Namespace parametric
    'Only immutable design-dependent scalars. No groups, labels, observations or tokens.
    Friend NotInheritable Class McpCalibrationCertificate
        Friend Sub New(lower As Double, upper As Double, critical As Double,
                       Optional probability As Double = 0, Optional errorBound As Double = 0,
                       Optional evaluations As Integer = 0)
            Me.Lower = lower : Me.Upper = upper : Me.Critical = critical
            Me.Probability = probability : Me.ErrorBound = errorBound : Me.Evaluations = evaluations
        End Sub
        Friend ReadOnly Lower As Double, Upper As Double, Critical As Double
        Friend ReadOnly Probability As Double, ErrorBound As Double
        Friend ReadOnly Evaluations As Integer
    End Class

    ''' <summary>Process-local FIFO of at most 64 completed calibration certificates.
    ''' Keys have at most 512 UTF-16 units; accounted payload is bounded by 73728 bytes
    ''' (key bytes plus 128 per entry), excluding bounded CLR collection overhead.
    ''' Concurrent misses solve independently with their original caller budgets;
    ''' no in-flight state, waiting, lock during quadrature or shared evaluator.</summary>
    Friend NotInheritable Class McpCalibrationCache
        Private Sub New()
        End Sub
        Friend Const Capacity As Integer = 64
        Private Shared ReadOnly gate As New Object()
        Private Shared ReadOnly entries As New Dictionary(Of String, McpCalibrationCertificate)(StringComparer.Ordinal)
        Private Shared ReadOnly order As New Queue(Of String)()
        Private Shared hits As Long, misses As Long, evictions As Long
        Friend Shared ReadOnly Property Enabled As Boolean
            Get
                Dim disabled As Boolean
                If AppContext.TryGetSwitch("BESHStatNG.DisableMcpOptimizations", disabled) AndAlso disabled Then Return False
                Return Not (AppContext.TryGetSwitch("BESHStatNG.DisableMcpCalibrationCache", disabled) AndAlso disabled)
            End Get
        End Property
        Friend Shared Function Key(method As String, counts As Integer(), nc As Integer, df As Double, alpha As Double) As String
            'Policy/tail names are supplied only by the two owning engines. Preserve
            'Dunnett order, and Hsu's already-sorted multiset including multiplicity.
            Dim text As New StringBuilder(method)
            text.Append(":"c).Append(nc.ToString(CultureInfo.InvariantCulture))
            text.Append(":"c).Append(BitConverter.DoubleToInt64Bits(df).ToString("X16", CultureInfo.InvariantCulture))
            text.Append(":"c).Append(BitConverter.DoubleToInt64Bits(alpha).ToString("X16", CultureInfo.InvariantCulture))
            For Each count In counts
                text.Append(":"c).Append(count.ToString(CultureInfo.InvariantCulture))
            Next
            Return text.ToString()
        End Function
        Friend Shared Function TryGet(key As String, ByRef value As McpCalibrationCertificate) As Boolean
            value = Nothing
            If Not Enabled Then Return False
            SyncLock gate
                If entries.TryGetValue(key, value) Then
                    hits += 1 : Return True
                End If
                misses += 1 : Return False
            End SyncLock
        End Function
        Friend Shared Sub Publish(key As String, value As McpCalibrationCertificate)
            If Not Enabled OrElse key Is Nothing OrElse key.Length > 512 OrElse value Is Nothing Then Return
            SyncLock gate
                If entries.ContainsKey(key) Then Return
                If entries.Count = Capacity Then
                    entries.Remove(order.Dequeue()) : evictions += 1
                End If
                entries.Add(key, value) : order.Enqueue(key)
            End SyncLock
        End Sub
        Friend Shared Sub Clear()
            SyncLock gate
                entries.Clear() : order.Clear() : hits = 0 : misses = 0 : evictions = 0
            End SyncLock
        End Sub
        'Defensive copy, for managed tests/profiling only: entries, hits, misses, evictions.
        Friend Shared Function Statistics() As Long()
            SyncLock gate
                Return {CLng(entries.Count), hits, misses, evictions}
            End SyncLock
        End Function
    End Class

    ''' <summary>Bounded cache for completed strict repeated-measures Tukey roots.
    ''' Separate storage keeps Dunnett and Hsu eviction and diagnostics unchanged.</summary>
    Friend NotInheritable Class RepeatedMeasuresCriticalCache
        Friend Const Capacity As Integer = 64
        Private Shared ReadOnly production As New RepeatedMeasuresCriticalCache()
        Private ReadOnly gate As New Object()
        Private ReadOnly values As New Dictionary(Of String, Double)(StringComparer.Ordinal)
        Private ReadOnly order As New Queue(Of String)()

        Friend Shared Function Solve(alpha As Double, df As Double, groups As Integer, ByRef fault As Integer) As Double
            distributions.StudentizedRangeIntegration.CheckCancellation()
            Dim disableStorage As Boolean
            AppContext.TryGetSwitch("BESHStatNG.DisableMcpOptimizations", disableStorage)
            Dim enabled = McpCalibrationCache.Enabled
            Dim key = If(enabled, MakeKey(alpha, df, groups), Nothing)
            Dim value As Double
            fault = 0
            If enabled AndAlso production.TryGet(key, value) Then Return value

            ' Compute outside the lock. Cancellation, incomplete brackets and
            ' nonfinite results cannot enter the cache.
            value = distributions.StudentizedRangeCriticalValue(alpha, df, groups, fault, reuseStorage:=Not disableStorage)
            If enabled AndAlso fault = 0 AndAlso value > 0 AndAlso Not Double.IsInfinity(value) Then
                distributions.StudentizedRangeIntegration.CheckCancellation()
                production.Publish(key, value)
            End If
            Return value
        End Function

        Friend Shared Function MakeKey(alpha As Double, df As Double, groups As Integer) As String
            ' The version binds the existing tail policy (including alpha > .5),
            ' numerical budgets, and bracket acceptance rules.
            Return McpCalibrationCache.Key("TukeyRM:strict-inverse-v1", {groups}, 0, df, alpha)
        End Function

        Friend Function TryGet(key As String, ByRef value As Double) As Boolean
            SyncLock gate
                Return values.TryGetValue(key, value)
            End SyncLock
        End Function

        Friend Sub Publish(key As String, value As Double)
            SyncLock gate
                If values.ContainsKey(key) Then Return
                If values.Count = Capacity Then values.Remove(order.Dequeue())
                values.Add(key, value)
                order.Enqueue(key)
            End SyncLock
        End Sub
    End Class

    ''' <summary>Request-owned coefficient storage for exactly the existing PNorm
    ''' arithmetic. The public distribution path and all quadrature budgets stay intact.</summary>
    Friend NotInheritable Class McpNormalProbability
        Private ReadOnly reference As Boolean
        Private coefficients As Global.BESHStatNG.Core.distributions.ErrorFunctionCoefficientWorkspace
        Friend Sub New()
            Dim disabled As Boolean
            AppContext.TryGetSwitch("BESHStatNG.DisableMcpOptimizations", disabled)
            reference = disabled
        End Sub
        Friend Function Evaluate(q As Double) As Double
            If reference Then Return Global.BESHStatNG.Core.distributions.PNorm(q)
            If Double.IsNaN(q) Then Return Double.NaN
            Dim x = (q - 0.0) / 1.0
            If x = 0.0 Then Return 0.5
            Dim z = x / Math.Sqrt(2.0)
            If coefficients Is Nothing Then coefficients = New Global.BESHStatNG.Core.distributions.ErrorFunctionCoefficientWorkspace()
            If z < 0.0 Then Return 0.5 * Global.BESHStatNG.Core.distributions.ErfcWithCoefficientWorkspace(-z, coefficients)
            Return 1.0 - 0.5 * Global.BESHStatNG.Core.distributions.ErfcWithCoefficientWorkspace(z, coefficients)
        End Function
    End Class
End Namespace
