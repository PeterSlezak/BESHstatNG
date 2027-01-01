Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

Public NotInheritable Class PolarWorksheetOptions
    Inherits SpreadsheetAnalysisOptions

    Public Property Headings As Boolean = True
    Public Property AngleUnit As PolarAngleUnit = PolarAngleUnit.Degrees
    Public Property Rotation As PolarRotation = PolarRotation.Clockwise
    Public Property ZeroAngle As PolarZeroAngle = PolarZeroAngle.East
    Public Property ConnectPoints As Boolean = True
    Public Property RadialTickInterval As Double?
    Public Property AngularTickInterval As Double?
    Public Property Culture As String = "en"
End Class

''' <summary>Physical worksheet columns captured as one aligned row prefix.</summary>
Public NotInheritable Class PolarWorksheetInput
    Inherits SpreadsheetAnalysisInput

    Public Sub New(ranges As SpreadsheetRangeData(), radiusColumn As Integer, angleColumn As Integer, groupColumn As Integer)
        Me.Ranges = DirectCast(ranges.Clone(), SpreadsheetRangeData())
        Me.RadiusColumn = radiusColumn
        Me.AngleColumn = angleColumn
        Me.GroupColumn = groupColumn
    End Sub

    Public ReadOnly Property Ranges As SpreadsheetRangeData()
    Public ReadOnly Property RadiusColumn As Integer
    Public ReadOnly Property AngleColumn As Integer
    Public ReadOnly Property GroupColumn As Integer
End Class

Friend NotInheritable Class PolarWorksheetResult
    Friend Sub New(tables As List(Of ResultTableOutputModel), plot As OutputPlotArtifact, warnings As List(Of AnalysisWarning))
        Me.Tables = tables
        Me.Plot = plot
        Me.Warnings = warnings
    End Sub

    Friend ReadOnly Property Tables As List(Of ResultTableOutputModel)
    Friend ReadOnly Property Plot As OutputPlotArtifact
    Friend ReadOnly Property Warnings As List(Of AnalysisWarning)
End Class

Public NotInheritable Class PolarWorksheetApplication
    Public Const PlotKey As String = "polar-plot"
    Friend Const PlotId As String = "plot-polar"

    Private Sub New()
    End Sub

    Friend Shared Function Run(input As PolarWorksheetInput, options As PolarWorksheetOptions,
                               token As CancellationToken) As PolarWorksheetResult
        Dim sk = options.Culture = "sk"
        Dim columns = AlignedColumns(input, sk)
        Dim radius = columns(input.RadiusColumn), angle = columns(input.AngleColumn)
        Dim groups As SpreadsheetRangeData = Nothing
        If input.GroupColumn > 0 Then groups = columns(input.GroupColumn)
        Dim skip = If(options.Headings, 1, 0)
        Dim count = radius.Rows.Count - skip
        Dim width = If(groups Is Nothing, 8, 9)
        If count <= 0 Then Throw Fault("polar.no-data", Local(sk, "Select a complete numeric radius and angle row.", "Vyberte riadok s číselným polomerom a uhlom."))
        If (CLng(count) + 2) * width + 60 > OfficeOutputPlanAdapter.MaximumPreparedCells Then
            Throw Fault("polar.report-limit", Local(sk, "Select fewer rows. The complete audit exceeds the retained report limit.",
                                                     "Vyberte menej riadkov. Úplná kontrolná tabuľka prekračuje kapacitu výsledkov."))
        End If

        Dim radii(count - 1) As Double, angles(count - 1) As Double
        Dim groupValues = If(groups Is Nothing, Nothing, New Object(count - 1) {})
        Dim reasons(count - 1) As String
        Dim admitted = 0, missing = 0, invalid = 0, missingGroup = 0
        Dim firstExclusion As String = Nothing
        For i = 0 To count - 1
            token.ThrowIfCancellationRequested()
            Dim index = i + skip
            Dim row = radius.StartRow + index
            Dim radiusCell = radius.Rows(index)(0), angleCell = angle.Rows(index)(0)
            Dim groupCell = If(groups Is Nothing, Nothing, groups.Rows(index)(0))
            radii(i) = Numeric(radiusCell)
            angles(i) = Numeric(angleCell)
            If groupValues IsNot Nothing Then groupValues(i) = GroupValue(groupCell)
            Dim issues As New List(Of String)(3)
            Dim malformed As Boolean = False
            If Double.IsNaN(radii(i)) Then AddReason(issues, radiusCell, row, input.RadiusColumn, False, sk, malformed)
            If Double.IsNaN(angles(i)) Then AddReason(issues, angleCell, row, input.AngleColumn, False, sk, malformed)
            If groupValues IsNot Nothing AndAlso groupValues(i) Is Nothing Then
                AddReason(issues, groupCell, row, input.GroupColumn, True, sk, malformed)
            End If
            If issues.Count = 0 Then
                admitted += 1
            Else
                reasons(i) = String.Join(" / ", issues)
                If firstExclusion Is Nothing Then firstExclusion = reasons(i)
                If malformed Then
                    invalid += 1
                ElseIf Double.IsNaN(radii(i)) OrElse Double.IsNaN(angles(i)) Then
                    missing += 1
                Else
                    missingGroup += 1
                End If
            End If
        Next
        If admitted = 0 Then
            Throw Fault("polar.no-data", Local(sk, "No complete numeric radius and angle row with the selected grouping.",
                                               "Pri zvolenom zoskupení chýba úplný riadok s číselným polomerom a uhlom.") & " " & firstExclusion)
        End If

        ' Core labels use CurrentCulture. Geometry and input values are independent of it.
        Dim previous = CultureInfo.CurrentCulture
        Dim displayCulture = CultureInfo.GetCultureInfo(If(sk, "sk-SK", "en-US"))
        Dim result As PolarPlotResult
        Try
            CultureInfo.CurrentCulture = displayCulture
            result = New PolarPlotCore(radii, angles, New PolarPlotOptions With {
                .AngleUnit = options.AngleUnit, .ZeroAngle = options.ZeroAngle, .Rotation = options.Rotation,
                .ConnectPoints = options.ConnectPoints, .RadialTickInterval = options.RadialTickInterval,
                .AngularTickInterval = options.AngularTickInterval}, groupValues).Compute()
        Catch ex As ArgumentOutOfRangeException When ex.ParamName = NameOf(PolarPlotOptions.AngularTickInterval)
            Throw Fault("polar.angular-tick", Local(sk, "Increase the angular interval or use automatic spacing. Enter a positive step of at most one turn.",
                                                  "Zväčšite interval uhla alebo použite automatický krok. Zadajte kladný krok najviac jednej otáčky."), "options.angularTick")
        Catch ex As ArgumentOutOfRangeException When ex.ParamName = NameOf(PolarPlotOptions.RadialTickInterval)
            Throw Fault("polar.radial-tick", Local(sk, "Increase the radial interval or use automatic spacing.",
                                                 "Zväčšite radiálny interval alebo použite automatický krok."), "options.radialTick")
        Catch ex As ArgumentOutOfRangeException
            Throw Fault("polar.scale", Local(sk, "These values and intervals cannot form a finite polar scale. Check the radius values and tick intervals.",
                                             "Z týchto hodnôt a intervalov nemožno vytvoriť konečnú polárnu mierku. Skontrolujte polomery a kroky."))
        Finally
            CultureInfo.CurrentCulture = previous
        End Try

        Dim unit = UnitName(options.AngleUnit, sk)
        Dim rotation = If(options.Rotation = PolarRotation.Clockwise, Local(sk, "Clockwise", "V smere hodinových ručičiek"),
                          Local(sk, "Counterclockwise", "Proti smeru hodinových ručičiek"))
        Dim zero = If(sk, {"Hore", "Vpravo", "Dole", "Vľavo"}, {"Top", "Right", "Bottom", "Left"})(CInt(options.ZeroAngle))
        Dim groupCount = If(result.HasGrouping, result.GroupCount, 0)
        Dim summary As Object(,) = {
            {Local(sk, "Worksheet", "Hárok"), radius.WorksheetName},
            {Local(sk, "Radius range", "Rozsah polomeru"), radius.Address},
            {Local(sk, "Angle range", "Rozsah uhla"), angle.Address},
            {Local(sk, "Group range", "Rozsah skupiny"), groups?.Address},
            {Local(sk, "Plotted rows", "Vykreslené riadky"), result.ValidPointCount},
            {Local(sk, "Excluded rows", "Vynechané riadky"), count - result.ValidPointCount},
            {Local(sk, "Missing pair", "Chýbajúca dvojica"), missing},
            {Local(sk, "Missing group", "Chýbajúca skupina"), missingGroup},
            {Local(sk, "Invalid cell", "Neplatná bunka"), invalid},
            {Local(sk, "Groups", "Skupiny"), groupCount},
            {Local(sk, "Angular unit", "Jednotka uhla"), unit},
            {Local(sk, "Zero position", "Poloha nuly"), zero},
            {Local(sk, "Rotation", "Smer otáčania"), rotation},
            {Local(sk, "Radial minimum (centre)", "Radiálne minimum (stred)"), result.RadialMinimum},
            {Local(sk, "Radial maximum", "Radiálne maximum"), result.RadialMaximum},
            {Local(sk, "Radial interval", "Radiálny interval"), result.RadialMajorInterval},
            {Local(sk, "Angular interval", "Uhlový interval"), result.AngularMajorInterval}}
        Dim tables As New List(Of ResultTableOutputModel) From {
            Table(Local(sk, "Polar plot summary", "Súhrn polárneho grafu"), If(sk, {"Ukazovateľ", "Hodnota"}, {"Measure", "Value"}), summary)}
        Dim points = result.Points
        Dim labels = If(sk,
            {"Riadok hárka", "Polomer", "Uhol", "Jednotka", "Smer (rad, od pravej strany proti smeru ručičiek)", "Mat. X", "Mat. Y", "Stav"},
            {"Worksheet row", "Radius", "Angle", "Unit", "Direction (rad, counterclockwise from right)", "Math X", "Math Y", "Status"})
        If groups IsNot Nothing Then labels = labels.Concat({Local(sk, "Group", "Skupina")}).ToArray()
        Dim blockSize = PortableOutputCodec.MaximumValues \ width - 2
        For start = 0 To count - 1 Step blockSize
            Dim rows = Math.Min(blockSize, count - start)
            Dim audit(rows - 1, width - 1) As Object
            For index = 0 To rows - 1
                token.ThrowIfCancellationRequested()
                Dim i = start + index, sourceIndex = i + skip, point = points(i)
                audit(index, 0) = radius.StartRow + sourceIndex
                audit(index, 1) = SourceValue(radius.Rows(sourceIndex)(0))
                audit(index, 2) = SourceValue(angle.Rows(sourceIndex)(0))
                audit(index, 3) = unit
                If reasons(i) Is Nothing Then
                    audit(index, 4) = point.PlotAngleRadians
                    audit(index, 5) = point.X
                    audit(index, 6) = point.Y
                End If
                audit(index, 7) = If(reasons(i), Local(sk, "Plotted", "Vykreslený"))
                If groups IsNot Nothing Then audit(index, 8) = SourceValue(groups.Rows(sourceIndex)(0))
            Next
            tables.Add(Table(Local(sk, "Polar worksheet rows", "Riadky polárneho grafu"), labels, audit))
        Next
        Dim warnings As New List(Of AnalysisWarning)
        If count <> admitted Then warnings.Add(New AnalysisWarning("polar.exclusions",
            Local(sk, "First exclusion: ", "Prvé vynechanie: ") & firstExclusion & ". " &
            Local(sk, "The row audit lists all exclusions.", "Všetky vynechania sú uvedené v kontrole riadkov."), "input"))
        Dim title = Local(sk, "Polar plot", "Polárny graf")
        Dim description = String.Join(" · ", title, unit, zero, rotation,
            Local(sk, "Radius values increase outward.", "Hodnoty polomeru rastú smerom od stredu."))
        Dim plot = New OutputPlotArtifact(PlotId, PlotKey, description, OutputPlotData.FromPolar(result, radius.StartRow + skip, displayCulture), title, description)
        Return New PolarWorksheetResult(tables, plot, warnings)
    End Function

    Private Shared Function AlignedColumns(input As PolarWorksheetInput, sk As Boolean) As Dictionary(Of Integer, SpreadsheetRangeData)
        Dim columns As New Dictionary(Of Integer, SpreadsheetRangeData)
        Dim first = input.Ranges.FirstOrDefault()
        If first Is Nothing Then Throw AlignmentFault(sk)
        For Each part In input.Ranges
            If part Is Nothing OrElse part.ColumnCount <> 1 OrElse part.StartColumn < 1 OrElse part.StartRow < 1 OrElse
                part.StartRow <> first.StartRow OrElse part.RowCount <> first.RowCount OrElse part.Rows Is Nothing OrElse
                part.Rows.Count <> part.RowCount OrElse
                part.WorksheetId <> first.WorksheetId OrElse part.WorksheetName <> first.WorksheetName OrElse
                part.WorkbookId <> first.WorkbookId OrElse part.SelectionRevision <> first.SelectionRevision OrElse
                columns.ContainsKey(part.StartColumn) OrElse part.Rows.Any(Function(row) row Is Nothing OrElse row.Count <> 1) Then
                Throw AlignmentFault(sk)
            End If
            columns.Add(part.StartColumn, part)
        Next
        If Not columns.ContainsKey(input.RadiusColumn) OrElse Not columns.ContainsKey(input.AngleColumn) OrElse
            (input.GroupColumn <> 0 AndAlso Not columns.ContainsKey(input.GroupColumn)) Then Throw AlignmentFault(sk)
        Return columns
    End Function

    Private Shared Function AlignmentFault(sk As Boolean) As SpreadsheetInputValidationException
        Return Fault("polar.alignment", Local(sk, "Select single columns covering the same rows on one worksheet.",
                                              "Vyberte jednotlivé stĺpce s rovnakými riadkami na jednom hárku."))
    End Function

    Private Shared Function Numeric(cell As SpreadsheetCellValue) As Double
        If cell?.Kind = SpreadsheetCellKind.Number AndAlso Not Double.IsNaN(cell.NumberValue) AndAlso
            Not Double.IsInfinity(cell.NumberValue) Then Return cell.NumberValue
        Return Double.NaN
    End Function

    Private Shared Function GroupValue(cell As SpreadsheetCellValue) As Object
        If cell?.Kind = SpreadsheetCellKind.Text AndAlso Not String.IsNullOrWhiteSpace(cell.TextValue) Then Return cell.TextValue
        Dim value = Numeric(cell)
        If Double.IsNaN(value) Then Return Nothing
        Return value
    End Function

    Private Shared Function SourceValue(cell As SpreadsheetCellValue) As Object
        If cell Is Nothing Then Return Nothing
        Select Case cell.Kind
            Case SpreadsheetCellKind.Number
                If Double.IsNaN(cell.NumberValue) OrElse Double.IsInfinity(cell.NumberValue) Then Return cell.NumberValue.ToString(CultureInfo.InvariantCulture)
                Return cell.NumberValue
            Case SpreadsheetCellKind.Text : Return cell.TextValue
            Case SpreadsheetCellKind.Bool : Return cell.BooleanValue
            Case SpreadsheetCellKind.CellError
                Return cell.TextValue & If(String.IsNullOrEmpty(cell.NativeErrorCode), "", " [" & cell.NativeErrorCode & "]")
            Case Else : Return Nothing
        End Select
    End Function

    Private Shared Sub AddReason(issues As List(Of String), cell As SpreadsheetCellValue, row As Integer, column As Integer,
                                 group As Boolean, sk As Boolean, ByRef malformed As Boolean)
        Dim address = SpreadsheetRangeAddress.ColumnLetters(column) & row.ToString(CultureInfo.InvariantCulture)
        If cell Is Nothing OrElse cell.Kind = SpreadsheetCellKind.Blank OrElse
            (cell.Kind = SpreadsheetCellKind.Text AndAlso String.IsNullOrWhiteSpace(cell.TextValue)) Then
            issues.Add(address & " — " & Local(sk, "missing", "chýba hodnota"))
            Return
        End If
        malformed = True
        Dim remedy = If(group, Local(sk, "enter text or a finite number", "zadajte text alebo konečné číslo"),
                               Local(sk, "enter a finite Excel number", "zadajte konečné číslo v Exceli"))
        issues.Add(address & " — " & remedy)
    End Sub

    Private Shared Function UnitName(unit As PolarAngleUnit, sk As Boolean) As String
        Select Case unit
            Case PolarAngleUnit.Degrees : Return Local(sk, "Degrees", "Stupne")
            Case PolarAngleUnit.Radians : Return Local(sk, "Radians", "Radiány")
            Case Else : Return Local(sk, "Percent of turn (0–100)", "Percentá otáčky (0–100)")
        End Select
    End Function

    Private Shared Function Local(sk As Boolean, en As String, slovak As String) As String
        Return If(sk, slovak, en)
    End Function

    Private Shared Function Fault(code As String, message As String, Optional field As String = "input") As SpreadsheetInputValidationException
        Return New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
            New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, field)}))
    End Function

    Private Shared Function Table(title As String, labels As String(), values As Object(,)) As ResultTableOutputModel
        Dim report As New ResultTable
        report.AddTitle(title)
        report.AddHeaderTopRow(labels)
        report.SetBody(values)
        Return report.ToOutputModel()
    End Function
End Class
