Option Strict On
Imports System
Imports System.Linq
Imports System.Globalization
Imports BESHStatNG.Excel.Common

Friend NotInheritable Class WindowsKolmogorovSmirnovNormality
    Private Sub New()
    End Sub
    Friend Shared Function CaptureInput(data As MultiGroupsUnpairedData) As AssumptionReportInput
        Dim original=WindowsUnivariateInputAdapter.GetOriginalSelection(data)
        Dim sources As Collections.Generic.IEnumerable(Of UnivariateObservationSource)=Nothing
        If original IsNot Nothing AndAlso data.X IsNot Nothing AndAlso data.varNames IsNot Nothing Then
            Dim groups=original.Groups,names=original.Names
            If data.X.Length=groups.Length AndAlso data.varNames.SequenceEqual(names) AndAlso Enumerable.Range(0,groups.Length).All(Function(g) data.X(g) IsNot Nothing AndAlso groups(g) IsNot Nothing AndAlso data.X(g).SequenceEqual(groups(g))) Then sources=original.Sources
        End If
        Return New AssumptionReportInput(data.X,data.varNames,sources)
    End Function
    Friend Shared Function CaptureNormalityInput(data As MultiGroupsUnpairedData) As AssumptionReportInput
        Dim original = WindowsUnivariateInputAdapter.GetOriginalSelection(data)
        If original Is Nothing Then Return New AssumptionReportInput(data.X, data.varNames)
        Dim groups = original.Groups
        If data.X Is Nothing OrElse data.varNames Is Nothing OrElse data.X.Length <> groups.Length OrElse
            Not data.varNames.SequenceEqual(original.Names) Then Throw New ArgumentException("Normality input contradicts its retained selection.")
        For g = 0 To groups.Length - 1
            If data.X(g) Is Nothing OrElse Not data.X(g).Select(AddressOf BitConverter.DoubleToInt64Bits).
                SequenceEqual(groups(g).Select(AddressOf BitConverter.DoubleToInt64Bits)) Then
                Throw New ArgumentException("Normality values contradict their retained selection.")
            End If
        Next
        Return original
    End Function

    Friend Shared Function OptionsFromText(fixedMode As Boolean,meanText As String,sdText As String,replicates As Integer,culture As CultureInfo) As KolmogorovSmirnovNormalityOptions
        If Not fixedMode Then Return New KolmogorovSmirnovNormalityOptions(replicates:=replicates)
        Dim mean As Double,sd As Double
        If Not Double.TryParse(meanText,NumberStyles.Float Or NumberStyles.AllowThousands,culture,mean) OrElse Double.IsNaN(mean) OrElse Double.IsInfinity(mean) Then mean=Double.NaN
        If Not Double.TryParse(sdText,NumberStyles.Float Or NumberStyles.AllowThousands,culture,sd) OrElse Double.IsNaN(sd) OrElse Double.IsInfinity(sd) OrElse sd<=0 Then sd=Double.NaN
        'Invalid fixed parameters are explicit KS-unavailable reports, never fitted substitutes.
        Return New KolmogorovSmirnovNormalityOptions(KolmogorovSmirnovNormalityMode.FixedNormal,mean,sd)
    End Function
End Class
