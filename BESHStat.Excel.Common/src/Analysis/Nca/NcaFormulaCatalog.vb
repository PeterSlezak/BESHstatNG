Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq

Namespace Nca
    Public NotInheritable Class NcaFormulaDescriptor
        Friend Sub New(suffix As String, metric As String, tail As String, requiresDose As Boolean)
            Me.Suffix = suffix
            Me.Metric = metric
            Me.Tail = tail
            Me.RequiresDose = requiresDose
        End Sub

        Public ReadOnly Property Suffix As String
        Public ReadOnly Property Id As String
            Get
                Return "PK" & Suffix.ToUpperInvariant()
            End Get
        End Property
        Public ReadOnly Property Name As String
            Get
                Return "BESH.PK." & Suffix
            End Get
        End Property
        Public ReadOnly Property Metric As String
        Public ReadOnly Property Tail As String
        Public ReadOnly Property RequiresDose As Boolean
    End Class

    Public NotInheritable Class NcaFormulaCatalog
        Private Sub New()
        End Sub

        Public Const HandleId As String = "PKNCA"
        Public Const ParametersId As String = "PKPARAMS"
        Public Shared ReadOnly Scalars As IReadOnlyList(Of NcaFormulaDescriptor) = Array.AsReadOnly({
            New NcaFormulaDescriptor("Cmax", "cmax", "observed", False),
            New NcaFormulaDescriptor("Tmax", "tmax", "observed", False),
            New NcaFormulaDescriptor("Clast", "clast", "observed", False),
            New NcaFormulaDescriptor("Tlast", "tlast", "observed", False),
            New NcaFormulaDescriptor("AUCt", "auct", "observed", False),
            New NcaFormulaDescriptor("AUMCt", "aumct", "observed", False),
            New NcaFormulaDescriptor("MRTt", "mrtt", "observed", False),
            New NcaFormulaDescriptor("Lambdaz", "lambda-z", "terminal", False),
            New NcaFormulaDescriptor("Thalf", "half-life", "terminal", False),
            New NcaFormulaDescriptor("AUCi", "auc-inf-observed", "observed", False),
            New NcaFormulaDescriptor("AUMCi", "aumc-inf-observed", "observed", False),
            New NcaFormulaDescriptor("MRTi", "mrt-inf-observed", "observed", False),
            New NcaFormulaDescriptor("CL", "cl-observed", "observed", True),
            New NcaFormulaDescriptor("Vd", "vz-observed", "observed", True),
            New NcaFormulaDescriptor("Clast_pre", "clast-fitted", "fitted", False),
            New NcaFormulaDescriptor("AUCi_pre", "auc-inf-fitted", "fitted", False),
            New NcaFormulaDescriptor("AUMCi_pre", "aumc-inf-fitted", "fitted", False),
            New NcaFormulaDescriptor("MRTi_pre", "mrt-inf-fitted", "fitted", False),
            New NcaFormulaDescriptor("CL_pre", "cl-fitted", "fitted", True),
            New NcaFormulaDescriptor("Vd_pre", "vz-fitted", "fitted", True)
        })

        Private Shared ReadOnly ById As Dictionary(Of String, NcaFormulaDescriptor) =
            Scalars.ToDictionary(Function(item) item.Id, StringComparer.Ordinal)

        Friend Shared Function Find(id As String) As NcaFormulaDescriptor
            Dim descriptor As NcaFormulaDescriptor = Nothing
            If id IsNot Nothing Then ById.TryGetValue(id, descriptor)
            Return descriptor
        End Function
    End Class
End Namespace
