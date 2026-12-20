Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Security.Cryptography
Imports System.Text
Imports BESHStatNG.Core

''' <summary>A detached LMM summary and fingerprints of its retained observation and design axes.</summary>
Public NotInheritable Class LmmComparisonSummary
    Friend Sub New(input As PreparedLmmInput, document As OutputDocument, pinnedSourceIdentity As String)
        Dim model = input.Model
        Label = model.ResponseName & " ~ " & String.Join(" + ", model.PredictorNames) & " + " &
            input.RandomFormula & " [" & input.EffectiveRandomStructure & "]"
        Dim hasPin = Not String.IsNullOrWhiteSpace(pinnedSourceIdentity) AndAlso pinnedSourceIdentity.Length <= 1024
        HasProvenance = Not String.IsNullOrWhiteSpace(model.WorksheetId) AndAlso
            (Not String.IsNullOrWhiteSpace(model.WorkbookId) OrElse hasPin)
        Source = Fingerprint(Sub(writer)
                                 writer.Write(model.WorkbookId)
                                 writer.Write(If(hasPin, pinnedSourceIdentity, String.Empty))
                                 writer.Write(model.WorksheetId)
                                 writer.Write(model.SelectionRevision)
                                 writer.Write(input.SourceStartRow)
                                 writer.Write(input.SourceStartColumn)
                                 writer.Write(input.SourceRowCount)
                                 writer.Write(input.SourceColumnCount)
                             End Sub)
        Sample = Fingerprint(Sub(writer)
                                 For Each id In input.Data.InputRowIds
                                     writer.Write(id)
                                 Next
                             End Sub)
        Response = Fingerprint(Sub(writer)
                                   writer.Write(input.ResponseWorksheetColumn)
                                   writer.Write(model.ResponseName)
                                   For Each value In model.Response
                                       writer.Write(value)
                                   Next
                               End Sub)
        Grouping = Fingerprint(Sub(writer)
                                   writer.Write(input.SubjectWorksheetColumn)
                                   For Each subject In input.Data.SubjectIds
                                       writer.Write(subject.GetType().FullName)
                                       writer.Write(Convert.ToString(subject, CultureInfo.InvariantCulture))
                                   Next
                               End Sub)
        Visit = Fingerprint(Sub(writer)
                                writer.Write(input.VisitWorksheetColumn.GetValueOrDefault(0))
                                For Each value In input.Roles.Visits
                                    writer.Write(value)
                                Next
                            End Sub)
        FixedDesign = Fingerprint(Sub(writer)
                                      writer.Write(model.DesignColumnCount)
                                      For Each name In model.PredictorNames
                                          writer.Write(name)
                                      Next
                                      For Each value As Double In model.DesignMatrix
                                          writer.Write(value)
                                      Next
                                  End Sub)
        Dim summary = Find(document, "table-lmm-fit")
        For row = 1 To summary.GetLength(0) - 1
            _facts.Add(DirectCast(summary(row, 0), String), summary(row, 1))
        Next
        Dim covariance = Find(document, "table-lmm-covariance-parameters")
        If covariance IsNot Nothing Then
            For row = 1 To covariance.GetLength(0) - 1
                Dim name = CStr(covariance(row, 0)) & " · " & CStr(covariance(row, 1))
                AddMeasure(name, covariance(row, 2))
                If covariance.GetLength(1) > 3 AndAlso covariance(row, 3) IsNot Nothing Then AddMeasure(name & " SD", covariance(row, 3))
                If covariance.GetLength(1) > 4 AndAlso covariance(row, 4) IsNot Nothing Then AddMeasure(name & " correlation", covariance(row, 4))
            Next
        End If
        Dim warnings = document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Select(Function(item) item.Message).Distinct().Take(8)
        _facts.Add("Material warnings", String.Join(" / ", warnings))
    End Sub

    Public ReadOnly Property Label As String
    Friend ReadOnly Property HasProvenance As Boolean
    Friend ReadOnly Property Source As String
    Friend ReadOnly Property Sample As String
    Friend ReadOnly Property Response As String
    Friend ReadOnly Property Grouping As String
    Friend ReadOnly Property Visit As String
    Friend ReadOnly Property FixedDesign As String
    Private ReadOnly _facts As New Dictionary(Of String, Object)(StringComparer.Ordinal)

    Friend Function Fact(key As String) As Object
        Dim value As Object = Nothing
        _facts.TryGetValue(key, value)
        Return value
    End Function

    Friend Function Measures() As IEnumerable(Of String)
        Return _facts.Keys
    End Function

    Private Sub AddMeasure(name As String, value As Object)
        Dim label = name
        Dim occurrence = 1
        While _facts.ContainsKey(label)
            occurrence += 1
            label = name & " (" & occurrence.ToString(CultureInfo.InvariantCulture) & ")"
        End While
        _facts.Add(label, value)
    End Sub

    Private Shared Function Find(document As OutputDocument, id As String) As Object(,)
        Dim artifact = document.Artifacts.OfType(Of OutputTableArtifact)().SingleOrDefault(Function(table) table.Id = id)
        Return If(artifact Is Nothing, Nothing, artifact.Model.Values)
    End Function

    Private Shared Function Fingerprint(write As Action(Of BinaryWriter)) As String
        Using digest = SHA256.Create()
            Using hashingStream As New CryptoStream(Stream.Null, digest, CryptoStreamMode.Write)
                Using writer As New BinaryWriter(hashingStream, Encoding.UTF8, leaveOpen:=True)
                    write(writer)
                End Using
                hashingStream.FlushFinalBlock()
                Return Convert.ToBase64String(digest.Hash)
            End Using
        End Using
    End Function
End Class

''' <summary>Two completed LMM fits with criteria differences only when their likelihoods can be compared.</summary>
Public NotInheritable Class LmmModelComparison
    Friend Sub New(code As String, reason As String, table As OutputTableArtifact)
        Me.Code = code
        Me.Reason = reason
        Me.Table = table
    End Sub

    Public ReadOnly Property Eligible As Boolean
        Get
            Return Code = "available"
        End Get
    End Property
    Public ReadOnly Property Code As String
    Public ReadOnly Property Reason As String
    Public ReadOnly Property Table As OutputTableArtifact

    Friend Shared Function Compare(current As LmmComparisonSummary, comparator As LmmComparisonSummary) As LmmModelComparison
        If current Is Nothing OrElse comparator Is Nothing Then
            Return New LmmModelComparison("receipt", "Select two completed LMM fits with verified model receipts.", Nothing)
        End If
        Dim code As String
        Dim reason As String
        If Not current.HasProvenance OrElse Not comparator.HasProvenance OrElse current.Source <> comparator.Source Then
            code = "source"
            reason = "The source worksheet, range or revision differs. Fit both models deliberately on one current range."
        ElseIf current.Sample <> comparator.Sample Then
            code = "sample"
            reason = "The retained worksheet rows differ. Prepare a common complete sample and deliberately fit both models again."
        ElseIf current.Response <> comparator.Response Then
            code = "response"
            reason = "The response column or retained response values differ. Fit both models on the same response and scale."
        ElseIf current.Grouping <> comparator.Grouping Then
            code = "grouping"
            reason = "The grouping column or retained subject assignments differ. Use the same grouping for both fits."
        ElseIf current.Visit <> comparator.Visit Then
            code = "visit"
            reason = "The selected visit column or retained visit values differ. Use the same visit alignment for both fits."
        ElseIf Not Object.Equals(current.Fact("Fit status"), "Converged") OrElse Not Object.Equals(comparator.Fact("Fit status"), "Converged") Then
            code = "fit"
            reason = "Both fits need a converged, verified report before criteria differences are available."
        ElseIf Not Object.Equals(current.Fact("Effective fit method"), comparator.Fact("Effective fit method")) Then
            code = "likelihood"
            reason = "The likelihoods are on different ML and REML scales. Deliberately fit both models with the same effective method."
        ElseIf Object.Equals(current.Fact("Effective fit method"), "REML") AndAlso current.FixedDesign <> comparator.FixedDesign Then
            code = "fixed-design"
            reason = "Direct REML comparison requires identical fixed columns and parameterization. Use the same fixed design or deliberately refit both models with ML."
        ElseIf {"Log likelihood", "Objective", "AIC", "BIC"}.Any(Function(measure) Not HasCriterion(current, measure) OrElse Not HasCriterion(comparator, measure)) Then
            code = "criteria"
            reason = "The fitted likelihood or information criteria are unavailable."
        Else
            code = "available"
            reason = "Differences equal current minus comparator. A lower AIC or BIC does not establish statistical significance."
        End If

        Dim measures = current.Measures().Union(comparator.Measures(), StringComparer.Ordinal).ToArray()
        Dim cells(measures.Length + 2, 3) As Object
        cells(0, 0) = "Measure" : cells(0, 1) = "Current" : cells(0, 2) = "Comparator" : cells(0, 3) = "Current minus comparator"
        cells(1, 0) = "Model" : cells(1, 1) = current.Label : cells(1, 2) = comparator.Label
        cells(2, 0) = "Comparison" : cells(2, 1) = If(code = "available", "Eligible", "Descriptive only") : cells(2, 2) = reason
        For i = 0 To measures.Length - 1
            Dim key = measures(i)
            cells(i + 3, 0) = key
            cells(i + 3, 1) = current.Fact(key)
            cells(i + 3, 2) = comparator.Fact(key)
            If code = "available" AndAlso (key = "Log likelihood" OrElse key = "Objective" OrElse key = "AIC" OrElse key = "BIC") Then
                cells(i + 3, 3) = CDbl(cells(i + 3, 1)) - CDbl(cells(i + 3, 2))
            End If
        Next
        Dim table As New OutputTableArtifact("table-lmm-model-comparison", New ResultTableOutputModel(cells, 1, 1), "LMM fitted model comparison")
        Return New LmmModelComparison(code, reason, table)
    End Function

    Private Shared Function HasCriterion(summary As LmmComparisonSummary, key As String) As Boolean
        Dim value = summary.Fact(key)
        Return TypeOf value Is Double AndAlso MixedModelWorkflowPolicy.Finite(CDbl(value))
    End Function
End Class
