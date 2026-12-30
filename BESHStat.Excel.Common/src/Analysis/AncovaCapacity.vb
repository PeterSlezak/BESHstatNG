Option Strict On

Imports System

Friend NotInheritable Class AncovaCapacity
    ' Reserve space for the host, source snapshots, serialization and non-contiguous
    ' allocations in the managed address space, especially in x86 Excel and WASM.
    Friend Shared ReadOnly DefaultBudget As Long = If(IntPtr.Size = 4, 256L, 1024L) * 1024 * 1024

    Private Sub New()
    End Sub

    Friend Shared Function ProjectionBytes(rows As Long, commonWidth As Long, width As Long) As Decimal
        ' Raw design (8 bytes), scaled design and both retained QR factors
        ' (16 bytes each), plus two nested-comparison factors in flight.
        Dim factors = CDec(commonWidth) + CDec(width) * 3
        Dim model = CDec(rows) * (CDec(width) * 24 + factors * 16 + 192)
        ' A dense hypothesis stores its design rows, transformed rows and triangle.
        Return model + CDec(width) * width * 40 + CDec(width) * 96
    End Function

    Friend Shared Function GridBytes(cells As Long, width As Long, covariates As Integer) As Decimal
        Return CDec(cells) * (16 * CDec(width) + 576 + 320 * CDec(covariates))
    End Function

    Friend Shared Function ComparisonBytes(count As Long) As Decimal
        Return CDec(count) * 800
    End Function

    Friend Shared Function ChartBytes(points As Long, series As Long, helperRows As Long, helperSeries As Long) As Decimal
        Dim helpers = If(helperSeries <= 255, CDec(helperRows + 1) * helperSeries * 96, 0D)
        Return CDec(points) * 640 + CDec(series) * 2048 + helpers
    End Function
End Class
