Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Runtime.Serialization
Imports System.Runtime.Serialization.Json
Imports System.Text
Imports System.Xml
Imports BESHStatNG.Core

''' <summary>
''' Opt-in version-one transport for the existing output document and scatter specification.
''' It does not change legacy emitters, evaluate inference, render charts or activate a host.
''' Semantic text is lossless UTF-16LE base64; floating values are exact IEEE bit strings.
''' Unknown ordinary members are ignored for forward metadata compatibility; duplicate members,
''' CLR type hints, malformed required members, unsupported schemas/versions and resource excess reject.
''' </summary>
Partial Public NotInheritable Class PortableOutputCodec
    Public Const MaximumCharacters As Integer = 8388608
    Public Const MaximumArtifacts As Integer = 1024
    Public Const MaximumValues As Integer = 100000
    Public Const MaximumDepth As Integer = 32

    Private Const DocumentSchema As String = "beshstat.output.document"
    Private Const PlotSchema As String = "beshstat.plot.scatter"
    Private Const TextEncoding As String = "utf16le-base64"
    Private Const ContractNamespace As String = "urn:beshstat:portable-output:v1"
    Private Const MaximumGraphItems As Integer = 1500000
    Private Shared ReadOnly Utf8 As New UTF8Encoding(False, True)
    Private Shared ReadOnly Invariant As CultureInfo = CultureInfo.InvariantCulture

    Private Sub New()
    End Sub

    ''' <summary>Writes an independent typed snapshot, retaining original CLR scalar types and table annotations.</summary>
    Public Shared Function WriteDocument(document As OutputDocument) As String
        If document Is Nothing Then Throw New ArgumentNullException(NameOf(document))
        If document.Artifacts.Count > MaximumArtifacts Then Throw Invalid("Too many artifacts.")
        Dim budget As New Budget(), artifacts As New List(Of WireArtifact)()
        For Each artifact In document.Artifacts
            Dim item As New WireArtifact With {.Id = EncodeText(artifact.Id, budget), .Caption = EncodeText(artifact.Caption, budget)}
            Select Case artifact.Kind
                Case OutputArtifactKind.Table
                    Dim table = TryCast(artifact, OutputTableArtifact)
                    If table Is Nothing Then Throw Invalid("Unsupported table artifact.")
                    item.Kind = "table" : item.Table = CaptureTable(table, budget)
                Case OutputArtifactKind.Diagnostic
                    Dim diagnostic = TryCast(artifact, OutputDiagnosticArtifact)
                    If diagnostic Is Nothing Then Throw Invalid("Unsupported diagnostic artifact.")
                    item.Kind = "diagnostic"
                    item.Diagnostic = New WireDiagnostic With {.Severity = CInt(diagnostic.Severity), .Code = EncodeText(diagnostic.Code, budget),
                        .Message = EncodeText(diagnostic.Message, budget), .FieldPath = EncodeText(diagnostic.FieldPath, budget)}
                Case OutputArtifactKind.Plot
                    Dim plot = TryCast(artifact, OutputPlotArtifact)
                    If plot Is Nothing Then Throw Invalid("Unsupported plot reference artifact.")
                    item.Kind = "plot"
                    item.Reference = New WireReference With {.Key = EncodeText(plot.ReferenceKey, budget),
                        .Purpose = EncodeText(plot.Purpose, budget), .Description = EncodeText(plot.Description, budget)}
                Case Else
                    Throw Invalid("Unknown artifact kind.")
            End Select
            artifacts.Add(item)
        Next
        Return Serialize(New WireDocument With {.Schema = DocumentSchema, .Version = 1, .TextEncoding = TextEncoding, .Artifacts = artifacts.ToArray()})
    End Function

    ''' <summary>Reads through the existing constructors; malformed wire throws FormatException, null API input ArgumentNullException.</summary>
    Public Shared Function ReadDocument(json As String) As OutputDocument
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
        Dim wire = Deserialize(Of WireDocument)(json)
        ValidateEnvelope(wire.Schema, wire.Version, wire.TextEncoding, DocumentSchema)
        If wire.Artifacts Is Nothing OrElse wire.Artifacts.Length > MaximumArtifacts Then Throw Invalid("Invalid artifact array.")
        Dim budget As New Budget(), artifacts As New List(Of OutputArtifact)()
        For Each item In wire.Artifacts
            If item Is Nothing Then Throw Invalid("Null artifact.")
            Dim id = DecodeText(item.Id, budget), caption = DecodeText(item.Caption, budget)
            Select Case item.Kind
                Case "table"
                    If item.Table Is Nothing OrElse item.Diagnostic IsNot Nothing OrElse item.Reference IsNot Nothing Then Throw Invalid("Invalid table union.")
                    artifacts.Add(New OutputTableArtifact(id, RestoreTable(item.Table, budget), caption))
                Case "diagnostic"
                    If item.Diagnostic Is Nothing OrElse item.Table IsNot Nothing OrElse item.Reference IsNot Nothing OrElse caption <> String.Empty Then Throw Invalid("Invalid diagnostic union.")
                    Dim d = item.Diagnostic
                    artifacts.Add(New OutputDiagnosticArtifact(id, CType(d.Severity, OutputDiagnosticSeverity), DecodeText(d.Code, budget),
                        DecodeText(d.Message, budget), DecodeText(d.FieldPath, budget)))
                Case "plot"
                    If item.Reference Is Nothing OrElse item.Table IsNot Nothing OrElse item.Diagnostic IsNot Nothing Then Throw Invalid("Invalid plot reference union.")
                    artifacts.Add(New OutputPlotArtifact(id, DecodeText(item.Reference.Key, budget), DecodeText(item.Reference.Purpose, budget),
                        caption, DecodeText(item.Reference.Description, budget)))
                Case Else
                    Throw Invalid("Unknown artifact kind.")
            End Select
        Next
        Return New OutputDocument(artifacts)
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable output document.", ex)
        End Try
    End Function

    Public Shared Function WritePlot(plot As StatisticalPlotSpec) As String
        If plot Is Nothing Then Throw New ArgumentNullException(NameOf(plot))
        Dim budget As New Budget()
        If plot.Series.Count > MaximumArtifacts Then Throw Invalid("Too many plot series.")
        Dim series As New List(Of WireSeries)()
        For Each item In plot.Series
            Dim x = item.XValues, y = item.YValues, labels = item.Labels
            budget.AddValues(x.Length) : budget.AddMetadata(labels.Length)
            Dim labelData(labels.Length - 1) As String
            For i = 0 To labels.Length - 1 : labelData(i) = EncodeText(labels(i), budget) : Next
            series.Add(New WireSeries With {.Name = EncodeText(item.Name, budget), .X = EncodeDoubles(x), .Y = EncodeDoubles(y),
                .Labels = labelData, .Markers = item.Markers, .Connect = item.Connect, .Color = item.Color, .Dashed = item.Dashed, .Emphasis = item.Emphasis})
        Next
        Dim data As New WirePlot With {.Key = EncodeText(plot.Key, budget), .Title = EncodeText(plot.Title, budget),
            .XTitle = EncodeText(plot.XAxisTitle, budget), .YTitle = EncodeText(plot.YAxisTitle, budget),
            .XMinimum = DoubleBits(plot.XMinimum), .XMaximum = DoubleBits(plot.XMaximum), .XMajor = DoubleBits(plot.XMajorUnit),
            .YMinimum = DoubleBits(plot.YMinimum), .YMaximum = DoubleBits(plot.YMaximum), .YMajor = DoubleBits(plot.YMajorUnit),
            .Logarithmic = plot.Logarithmic, .Available = plot.Available, .Diagnostic = EncodeText(plot.Diagnostic, budget), .Series = series.ToArray()}
        Return Serialize(New WirePlotEnvelope With {.Schema = PlotSchema, .Version = 1, .TextEncoding = TextEncoding, .Plot = data})
    End Function

    Public Shared Function ReadPlot(json As String) As StatisticalPlotSpec
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
        Dim wire = Deserialize(Of WirePlotEnvelope)(json)
        ValidateEnvelope(wire.Schema, wire.Version, wire.TextEncoding, PlotSchema)
        Dim data = wire.Plot
        If data Is Nothing OrElse data.Series Is Nothing OrElse data.Series.Length > MaximumArtifacts Then Throw Invalid("Invalid plot or series array.")
        Dim budget As New Budget(), series As New List(Of StatisticalPlotSeries)()
        For Each item In data.Series
            If item Is Nothing OrElse item.X Is Nothing OrElse item.Y Is Nothing OrElse item.Labels Is Nothing Then Throw Invalid("Null plot series data.")
            If item.X.Length = 0 OrElse item.X.Length <> item.Y.Length OrElse
                (item.Labels.Length <> 0 AndAlso item.Labels.Length <> item.X.Length) Then Throw Invalid("Invalid series shape.")
            budget.AddValues(item.X.Length) : budget.AddMetadata(item.Labels.Length)
            Dim labels(item.Labels.Length - 1) As String
            For i = 0 To labels.Length - 1 : labels(i) = DecodeText(item.Labels(i), budget) : Next
            series.Add(New StatisticalPlotSeries(DecodeText(item.Name, budget), DecodeDoubles(item.X), DecodeDoubles(item.Y),
                item.Markers, item.Connect, labels, item.Color, item.Dashed, item.Emphasis))
        Next
        'Use the full constructor: even unavailable specs retain all six original axis bit patterns
        'and the original log flag, rather than being replaced by the convenience unavailable factory.
        Return New StatisticalPlotSpec(DecodeText(data.Key, budget), DecodeText(data.Title, budget), DecodeText(data.XTitle, budget),
            DecodeText(data.YTitle, budget), ReadDouble(data.XMinimum), ReadDouble(data.XMaximum), ReadDouble(data.XMajor),
            ReadDouble(data.YMinimum), ReadDouble(data.YMaximum), ReadDouble(data.YMajor), data.Logarithmic, series,
            DecodeText(data.Diagnostic, budget), data.Available)
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable scatter specification.", ex)
        End Try
    End Function

    Private Shared Function CaptureTable(table As OutputTableArtifact, budget As Budget) As WireTable
        Dim model = table.Model
        ValidateDimensions(model.RowCount, model.ColumnCount)
        budget.AddValues(CLng(model.RowCount) * model.ColumnCount)
        budget.AddMetadata(model.PvalueColumns.Count) : budget.AddMetadata(model.PvalueCells.Count)
        Dim values As New List(Of WireCell)(), addresses As New List(Of WireAddress)()
        For row = 0 To model.RowCount - 1
            For column = 0 To model.ColumnCount - 1
                values.Add(CaptureCell(model.Values(row, column), budget))
            Next
        Next
        For Each address In model.PvalueCells
            addresses.Add(New WireAddress With {.Row = address.BodyRow, .Column = address.BodyColumn})
        Next
        Return New WireTable With {.Rows = model.RowCount, .Columns = model.ColumnCount, .Values = values.ToArray(),
            .TitleRows = model.TitleRows, .HeaderTopRows = model.HeaderTopRows, .HeaderLeftColumns = model.HeaderLeftColumns,
            .FooterRows = model.FooterRows, .IsResultTable = model.IsResultTable,
            .PvalueColumns = model.PvalueColumns.ToArray(), .PvalueCells = addresses.ToArray()}
    End Function

    Private Shared Function RestoreTable(table As WireTable, budget As Budget) As ResultTableOutputModel
        ValidateDimensions(table.Rows, table.Columns)
        Dim count = CLng(table.Rows) * table.Columns
        If table.Values Is Nothing OrElse table.Values.LongLength <> count OrElse table.PvalueColumns Is Nothing OrElse table.PvalueCells Is Nothing Then Throw Invalid("Invalid table shape or metadata.")
        budget.AddValues(count) : budget.AddMetadata(table.PvalueColumns.Length) : budget.AddMetadata(table.PvalueCells.Length)
        Dim values(table.Rows - 1, table.Columns - 1) As Object, addresses As New List(Of ResultTableCellAddress)()
        Dim index As Integer = 0
        For row = 0 To table.Rows - 1
            For column = 0 To table.Columns - 1
                values(row, column) = RestoreCell(table.Values(index), budget) : index += 1
            Next
        Next
        For Each address In table.PvalueCells
            If address Is Nothing Then Throw Invalid("Null p-value address.")
            'Annotations are transport metadata: preserve order, duplicates and out-of-range values.
            addresses.Add(New ResultTableCellAddress(address.Row, address.Column))
        Next
        Return New ResultTableOutputModel(values, table.HeaderTopRows, table.HeaderLeftColumns, table.FooterRows,
            table.PvalueColumns, table.TitleRows, table.IsResultTable, addresses)
    End Function

    Private Shared Sub ValidateDimensions(rows As Integer, columns As Integer)
        If rows < 0 OrElse columns < 0 OrElse rows > MaximumValues OrElse columns > MaximumValues OrElse CLng(rows) * columns > MaximumValues Then Throw Invalid("Table dimension budget exceeded.")
    End Sub

    Private Shared Function CaptureCell(value As Object, budget As Budget) As WireCell
        If value Is Nothing Then Return New WireCell With {.Kind = "null", .Data = Nothing}
        Dim kind = value.GetType()
        If kind.IsEnum Then Throw Invalid("Enum cells are not supported.")
        Dim result As New WireCell()
        Select Case Type.GetTypeCode(kind)
            Case TypeCode.String : result.Kind = "string" : result.Data = EncodeText(DirectCast(value, String), budget)
            Case TypeCode.Boolean : result.Kind = "boolean" : result.Data = If(DirectCast(value, Boolean), "true", "false")
            Case TypeCode.SByte : result.Kind = "sbyte" : result.Data = DirectCast(value, SByte).ToString(Invariant)
            Case TypeCode.Byte : result.Kind = "byte" : result.Data = DirectCast(value, Byte).ToString(Invariant)
            Case TypeCode.Int16 : result.Kind = "int16" : result.Data = DirectCast(value, Short).ToString(Invariant)
            Case TypeCode.UInt16 : result.Kind = "uint16" : result.Data = DirectCast(value, UShort).ToString(Invariant)
            Case TypeCode.Int32 : result.Kind = "int32" : result.Data = DirectCast(value, Integer).ToString(Invariant)
            Case TypeCode.UInt32 : result.Kind = "uint32" : result.Data = DirectCast(value, UInteger).ToString(Invariant)
            Case TypeCode.Int64 : result.Kind = "int64" : result.Data = DirectCast(value, Long).ToString(Invariant)
            Case TypeCode.UInt64 : result.Kind = "uint64" : result.Data = DirectCast(value, ULong).ToString(Invariant)
            Case TypeCode.Double : result.Kind = "double" : result.Data = DoubleBits(DirectCast(value, Double))
            Case TypeCode.Single : result.Kind = "single" : result.Data = BitConverter.ToInt32(BitConverter.GetBytes(DirectCast(value, Single)), 0).ToString("X8", Invariant)
            Case TypeCode.Decimal
                result.Kind = "decimal"
                Dim text As New StringBuilder(32)
                For Each word In Decimal.GetBits(DirectCast(value, Decimal)) : text.Append(word.ToString("X8", Invariant)) : Next
                result.Data = text.ToString()
            Case Else : Throw Invalid("Unsupported scalar cell type.")
        End Select
        Return result
    End Function

    Private Shared Function RestoreCell(cell As WireCell, budget As Budget) As Object
        If cell Is Nothing Then Throw Invalid("Null scalar envelope.")
        If cell.Kind = "null" Then
            If cell.Data IsNot Nothing Then Throw Invalid("A null scalar cannot contain data.")
            Return Nothing
        End If
        If cell.Data Is Nothing Then Throw Invalid("Missing scalar data.")
        Try
            Dim value As Object
            Select Case cell.Kind
                Case "string" : Return DecodeText(cell.Data, budget)
                Case "boolean"
                    If cell.Data <> "true" AndAlso cell.Data <> "false" Then Throw Invalid("Invalid Boolean token.")
                    Return cell.Data = "true"
                Case "double" : Return ReadDouble(cell.Data)
                Case "single"
                    ValidateHex(cell.Data, 8)
                    Return BitConverter.ToSingle(BitConverter.GetBytes(Integer.Parse(cell.Data, NumberStyles.AllowHexSpecifier, Invariant)), 0)
                Case "decimal"
                    ValidateHex(cell.Data, 32)
                    Dim words(3) As Integer
                    For i = 0 To 3 : words(i) = Integer.Parse(cell.Data.Substring(8 * i, 8), NumberStyles.AllowHexSpecifier, Invariant) : Next
                    Return New Decimal(words)
                Case "sbyte" : value = SByte.Parse(cell.Data, NumberStyles.AllowLeadingSign, Invariant)
                Case "byte" : value = Byte.Parse(cell.Data, NumberStyles.None, Invariant)
                Case "int16" : value = Short.Parse(cell.Data, NumberStyles.AllowLeadingSign, Invariant)
                Case "uint16" : value = UShort.Parse(cell.Data, NumberStyles.None, Invariant)
                Case "int32" : value = Integer.Parse(cell.Data, NumberStyles.AllowLeadingSign, Invariant)
                Case "uint32" : value = UInteger.Parse(cell.Data, NumberStyles.None, Invariant)
                Case "int64" : value = Long.Parse(cell.Data, NumberStyles.AllowLeadingSign, Invariant)
                Case "uint64" : value = ULong.Parse(cell.Data, NumberStyles.None, Invariant)
                Case Else : Throw Invalid("Unknown scalar kind.")
            End Select
            If Convert.ToString(value, Invariant) <> cell.Data Then Throw Invalid("Noncanonical integer token.")
            Return value
        Catch ex As Exception When TypeOf ex Is FormatException OrElse TypeOf ex Is OverflowException
            Throw New ArgumentException("Invalid portable scalar value.", NameOf(cell), ex)
        End Try
    End Function

    Private Shared Function DoubleBits(value As Double) As String
        Return BitConverter.DoubleToInt64Bits(value).ToString("X16", Invariant)
    End Function

    Private Shared Function ReadDouble(value As String) As Double
        ValidateHex(value, 16)
        Return BitConverter.Int64BitsToDouble(Long.Parse(value, NumberStyles.AllowHexSpecifier, Invariant))
    End Function

    Private Shared Sub ValidateHex(value As String, length As Integer)
        If value Is Nothing OrElse value.Length <> length Then Throw Invalid("Invalid bit-string length.")
        For Each ch In value
            If Not ((ch >= "0"c AndAlso ch <= "9"c) OrElse (ch >= "A"c AndAlso ch <= "F"c)) Then Throw Invalid("Invalid uppercase bit string.")
        Next
    End Sub

    Private Shared Function EncodeDoubles(values As Double()) As String()
        Dim result(values.Length - 1) As String
        For i = 0 To values.Length - 1 : result(i) = DoubleBits(values(i)) : Next
        Return result
    End Function

    Private Shared Function DecodeDoubles(values As String()) As Double()
        Dim result(values.Length - 1) As Double
        For i = 0 To values.Length - 1 : result(i) = ReadDouble(values(i)) : Next
        Return result
    End Function

    Private Shared Function EncodeText(value As String, budget As Budget) As String
        If value Is Nothing Then Throw Invalid("Null semantic text.")
        budget.AddText(value.Length)
        Dim bytes(value.Length * 2 - 1) As Byte
        For i = 0 To value.Length - 1
            Dim unit = Convert.ToUInt16(value(i))
            bytes(2 * i) = CByte(unit And 255US) : bytes(2 * i + 1) = CByte(unit >> 8)
        Next
        Return Convert.ToBase64String(bytes)
    End Function

    Private Shared Function DecodeText(value As String, budget As Budget) As String
        If value Is Nothing OrElse value.Length > MaximumCharacters Then Throw Invalid("Null or oversized semantic text.")
        Dim bytes As Byte()
        Try
            bytes = Convert.FromBase64String(value)
        Catch ex As FormatException
            Throw New ArgumentException("Invalid UTF-16 text encoding.", NameOf(value), ex)
        End Try
        If bytes.Length Mod 2 <> 0 OrElse Convert.ToBase64String(bytes) <> value Then Throw Invalid("Noncanonical UTF-16 text encoding.")
        budget.AddText(bytes.Length \ 2)
        Dim chars(bytes.Length \ 2 - 1) As Char
        For i = 0 To chars.Length - 1
            chars(i) = Convert.ToChar(CUShort(CInt(bytes(2 * i)) Or (CInt(bytes(2 * i + 1)) << 8)))
        Next
        Return New String(chars)
    End Function

    Private Shared Sub ValidateEnvelope(schema As String, version As Integer, encoding As String, expected As String)
        If schema <> expected OrElse version <> 1 OrElse encoding <> TextEncoding Then Throw Invalid("Unsupported schema, version or text encoding.")
    End Sub

    Private Shared Function NewSerializer(kind As Type) As DataContractJsonSerializer
        Return New DataContractJsonSerializer(kind, New DataContractJsonSerializerSettings With {
            .EmitTypeInformation = EmitTypeInformation.Never, .MaxItemsInObjectGraph = MaximumGraphItems, .IgnoreExtensionDataObject = True})
    End Function

    Private Shared Function Quotas() As XmlDictionaryReaderQuotas
        Return New XmlDictionaryReaderQuotas With {.MaxDepth = MaximumDepth, .MaxStringContentLength = MaximumCharacters,
            .MaxArrayLength = MaximumValues * 4, .MaxBytesPerRead = 4096, .MaxNameTableCharCount = 16384}
    End Function

    Private Shared Function Serialize(Of T)(value As T) As String
        Using stream As New MemoryStream()
            NewSerializer(GetType(T)).WriteObject(stream, value)
            If stream.Length > MaximumCharacters Then Throw Invalid("Serialized character/byte budget exceeded.")
            Return Utf8.GetString(stream.ToArray())
        End Using
    End Function

    Private Shared Function Deserialize(Of T As Class)(json As String, Optional rootKind As String = Nothing,
                                                     Optional extraShape As Func(Of String, String, String) = Nothing) As T
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        If json.Length = 0 OrElse json.Length > MaximumCharacters Then Throw Invalid("JSON character budget exceeded.")
        Try
            ValidateFrame(json)
            If Utf8.GetByteCount(json) > MaximumCharacters Then Throw Invalid("JSON UTF-8 byte budget exceeded.")
            Dim bytes = Utf8.GetBytes(json)
            ValidateJson(bytes, If(rootKind, If(GetType(T) Is GetType(WireDocument), "document", "plot-envelope")), extraShape)
            Using reader = JsonReaderWriterFactory.CreateJsonReader(bytes, Quotas())
                Dim result = TryCast(NewSerializer(GetType(T)).ReadObject(reader), T)
                If result Is Nothing Then Throw Invalid("Null root envelope.")
                Return result
            End Using
        Catch ex As Exception When TypeOf ex Is SerializationException OrElse TypeOf ex Is XmlException OrElse
            TypeOf ex Is EncoderFallbackException OrElse TypeOf ex Is DecoderFallbackException OrElse TypeOf ex Is FormatException
            Throw New ArgumentException("Invalid portable JSON payload.", NameOf(json), ex)
        End Try
    End Function

    Private Shared Sub ValidateFrame(json As String)
        'The platform JSON reader may stop after its first root without inspecting trailing
        'bytes. Check only framing here; token grammar remains owned by the platform reader.
        Dim position As Integer = 0
        While position < json.Length AndAlso JsonWhitespace(json(position)) : position += 1 : End While
        If position = json.Length OrElse json(position) <> "{"c Then Throw Invalid("A single object envelope is required.")
        Dim depth As Integer = 0, quoted As Boolean = False, escaped As Boolean = False
        Dim quote = Convert.ToChar(34), slash = Convert.ToChar(92)
        While position < json.Length
            Dim ch = json(position)
            If quoted Then
                If escaped Then
                    escaped = False
                ElseIf ch = slash Then
                    escaped = True
                ElseIf ch = quote Then
                    quoted = False
                End If
            ElseIf ch = quote Then
                quoted = True
            ElseIf ch = "{"c OrElse ch = "["c Then
                depth += 1
                If depth > MaximumDepth Then Throw Invalid("JSON depth budget exceeded.")
            ElseIf ch = "}"c OrElse ch = "]"c Then
                depth -= 1
                If depth = 0 Then
                    position += 1
                    While position < json.Length AndAlso JsonWhitespace(json(position)) : position += 1 : End While
                    If position <> json.Length Then Throw Invalid("Trailing JSON content is not supported.")
                    Return
                End If
            End If
            position += 1
        End While
        Throw Invalid("Incomplete JSON envelope.")
    End Sub

    Private Shared Function JsonWhitespace(ch As Char) As Boolean
        Return ch = " "c OrElse ch = Convert.ToChar(9) OrElse ch = Convert.ToChar(10) OrElse ch = Convert.ToChar(13)
    End Function

    Private Shared Sub ValidateJson(bytes As Byte(), rootKind As String, extraShape As Func(Of String, String, String))
        'Use the platform JSON grammar, with bounded streaming validation. The XML projection
        'exposes decoded property names, including escaped duplicates and special __type hints.
        Dim objects As New Dictionary(Of Integer, HashSet(Of String))(), contexts As New Dictionary(Of Integer, String)()
        Dim numbers As New Dictionary(Of Integer, System.Text.StringBuilder)()
        Dim structuralIntegers As New HashSet(Of Integer)()
        Dim nodes As Integer = 0, roots As Integer = 0
        Using reader = JsonReaderWriterFactory.CreateJsonReader(bytes, Quotas())
            While reader.Read()
                If reader.NodeType = XmlNodeType.Element Then
                    nodes += 1
                    If nodes > MaximumGraphItems Then Throw Invalid("JSON node budget exceeded.")
                    Dim expected As String = Nothing
                    If reader.Depth = 0 Then
                        roots += 1
                        If roots <> 1 OrElse reader.GetAttribute("type") <> "object" Then Throw Invalid("A single object envelope is required.")
                        expected = "object:" & rootKind
                    End If
                    If reader.GetAttribute("__type") IsNot Nothing Then Throw Invalid("CLR type hints are not supported.")
                    Dim parent As HashSet(Of String) = Nothing
                    If objects.TryGetValue(reader.Depth - 1, parent) Then
                        Dim name = If(reader.GetAttribute("item"), reader.LocalName)
                        If name = "__type" OrElse Not parent.Add(name) Then Throw Invalid("Duplicate member or CLR type hint.")
                    End If
                    Dim parentContext As String = Nothing
                    If contexts.TryGetValue(reader.Depth - 1, parentContext) Then
                        If parentContext.StartsWith("array:", StringComparison.Ordinal) Then
                            Dim elementKind = parentContext.Substring(6)
                            If elementKind.StartsWith("nullable-object:", StringComparison.Ordinal) Then
                                expected = "object:" & elementKind.Substring("nullable-object:".Length) & "?"
                            Else
                                expected = If(elementKind = "string" OrElse elementKind = "number" OrElse elementKind = "boolean", elementKind, "object:" & elementKind)
                            End If
                        Else
                            Dim name = If(reader.GetAttribute("item"), reader.LocalName)
                            expected = MemberShape(parentContext, name)
                            If expected Is Nothing AndAlso extraShape IsNot Nothing Then expected = extraShape(parentContext, name)
                        End If
                    End If
                    Dim context = ValidateShape(expected, reader.GetAttribute("type"))
                    'The platform reader also recognizes NaN/Infinity. Those tokens are not
                    'JSON numbers, even inside ignored future metadata. Check the original
                    'number spelling without converting it to a bounded floating-point type.
                    If reader.GetAttribute("type") = "number" Then
                        If reader.IsEmptyElement Then Throw Invalid("Empty JSON number.")
                        numbers.Add(reader.Depth, New System.Text.StringBuilder())
                        'Every declared numeric JSON member/array element in v1 is Int32.
                        'Scientific numbers use typed bit strings. Unknown
                        'metadata retains the general JSON number grammar below.
                        If expected = "number" OrElse expected = "number?" Then structuralIntegers.Add(reader.Depth)
                    End If
                    If context IsNot Nothing AndAlso Not reader.IsEmptyElement Then contexts(reader.Depth) = context
                    If reader.GetAttribute("type") = "object" AndAlso Not reader.IsEmptyElement Then objects(reader.Depth) = New HashSet(Of String)(StringComparer.Ordinal)
                ElseIf reader.NodeType = XmlNodeType.Text OrElse reader.NodeType = XmlNodeType.CDATA OrElse
                    reader.NodeType = XmlNodeType.Whitespace OrElse reader.NodeType = XmlNodeType.SignificantWhitespace Then
                    Dim number As System.Text.StringBuilder = Nothing
                    If numbers.TryGetValue(reader.Depth - 1, number) Then number.Append(reader.Value)
                ElseIf reader.NodeType = XmlNodeType.EndElement Then
                    Dim number As System.Text.StringBuilder = Nothing
                    If numbers.TryGetValue(reader.Depth, number) Then
                        ValidateJsonNumber(number.ToString())
                        If structuralIntegers.Remove(reader.Depth) Then ValidateStructuralInteger(number.ToString())
                        numbers.Remove(reader.Depth)
                    End If
                    objects.Remove(reader.Depth)
                    contexts.Remove(reader.Depth)
                End If
            End While
        End Using
        If roots <> 1 Then Throw Invalid("Missing object envelope.")
    End Sub

    Private Shared Sub ValidateJsonNumber(token As String)
        Dim position As Integer = 0
        If token.Length = 0 Then Throw Invalid("Empty JSON number.")
        If token(position) = "-"c Then position += 1
        If position = token.Length Then Throw Invalid("Incomplete JSON number.")
        If token(position) = "0"c Then
            position += 1
        Else
            If token(position) < "1"c OrElse token(position) > "9"c Then Throw Invalid("Invalid JSON number.")
            While position < token.Length AndAlso JsonDigit(token(position)) : position += 1 : End While
        End If
        If position < token.Length AndAlso token(position) = "."c Then
            position += 1
            Dim start = position
            While position < token.Length AndAlso JsonDigit(token(position)) : position += 1 : End While
            If start = position Then Throw Invalid("Incomplete JSON fraction.")
        End If
        If position < token.Length AndAlso (token(position) = "e"c OrElse token(position) = "E"c) Then
            position += 1
            If position < token.Length AndAlso (token(position) = "+"c OrElse token(position) = "-"c) Then position += 1
            Dim start = position
            While position < token.Length AndAlso JsonDigit(token(position)) : position += 1 : End While
            If start = position Then Throw Invalid("Incomplete JSON exponent.")
        End If
        If position <> token.Length Then Throw Invalid("Invalid JSON number spelling.")
    End Sub

    Private Shared Function JsonDigit(ch As Char) As Boolean
        Return ch >= "0"c AndAlso ch <= "9"c
    End Function

    Private Shared Sub ValidateStructuralInteger(token As String)
        'Use the writer's exact integer grammar before DataContract conversion can
        'round a decimal/exponent alias. Existing owning validators retain their
        'field-specific semantic bounds. Unsigned metadata uses canonical strings.
        If token = "0" Then Return
        If token.Length = 0 OrElse token.Length > 11 Then Throw Invalid("Structural integer range exceeded.")
        Dim position = If(token(0) = "-"c, 1, 0)
        If position = token.Length OrElse token(position) < "1"c OrElse token(position) > "9"c Then Throw Invalid("Noncanonical structural integer.")
        While position < token.Length
            If Not JsonDigit(token(position)) Then Throw Invalid("Noncanonical structural integer.")
            position += 1
        End While
        Dim value As Long
        If Not Long.TryParse(token, NumberStyles.AllowLeadingSign, Invariant, value) OrElse
            value < Integer.MinValue OrElse value > Integer.MaxValue Then Throw Invalid("Structural integer range exceeded.")
    End Sub

    Private Shared Function ValidateShape(expected As String, actual As String) As String
        If expected Is Nothing Then Return Nothing 'Ordinary unknown metadata is intentionally ignored.
        If expected.EndsWith("?", StringComparison.Ordinal) Then
            If actual = "null" Then Return Nothing
            expected = expected.Substring(0, expected.Length - 1)
        End If
        If expected.StartsWith("object:", StringComparison.Ordinal) Then
            If actual <> "object" Then Throw Invalid("An object member has the wrong JSON token type.")
            Return expected.Substring(7)
        End If
        If expected.StartsWith("array:", StringComparison.Ordinal) Then
            If actual <> "array" Then Throw Invalid("An array member has the wrong JSON token type.")
            Return expected
        End If
        If actual <> expected Then Throw Invalid("A scalar member has the wrong JSON token type.")
        Return Nothing
    End Function

    Private Shared Function MemberShape(owner As String, name As String) As String
        Select Case owner
            Case "document", "plot-envelope"
                Select Case name
                    Case "schema", "textEncoding" : Return "string"
                    Case "version" : Return "number"
                    Case "artifacts" : If owner = "document" Then Return "array:artifact"
                    Case "plot" : If owner = "plot-envelope" Then Return "object:scatter"
                End Select
            Case "artifact"
                Select Case name
                    Case "id", "kind", "caption" : Return "string"
                    Case "table" : Return "object:table?"
                    Case "diagnostic" : Return "object:diagnostic?"
                    Case "reference" : Return "object:reference?"
                End Select
            Case "table"
                Select Case name
                    Case "rows", "columns", "titleRows", "headerTopRows", "headerLeftColumns", "footerRows" : Return "number"
                    Case "isResultTable" : Return "boolean"
                    Case "values" : Return "array:cell"
                    Case "pvalueColumns" : Return "array:number"
                    Case "pvalueCells" : Return "array:address"
                End Select
            Case "cell"
                If name = "kind" Then Return "string"
                If name = "data" Then Return "string?"
            Case "address"
                If name = "row" OrElse name = "column" Then Return "number"
            Case "diagnostic"
                If name = "severity" Then Return "number"
                If name = "code" OrElse name = "message" OrElse name = "fieldPath" Then Return "string"
            Case "reference"
                If name = "key" OrElse name = "purpose" OrElse name = "description" Then Return "string"
            Case "scatter"
                Select Case name
                    Case "key", "title", "xTitle", "yTitle", "xmin", "xmax", "xmajor", "ymin", "ymax", "ymajor", "diagnostic" : Return "string"
                    Case "logarithmic", "available" : Return "boolean"
                    Case "series" : Return "array:series"
                End Select
            Case "series"
                Select Case name
                    Case "name" : Return "string"
                    Case "x", "y", "labels" : Return "array:string"
                    Case "markers", "connect", "dashed", "emphasis" : Return "boolean"
                    Case "color" : Return "number"
                End Select
        End Select
        Return Nothing
    End Function

    Private Shared Function Invalid(message As String) As ArgumentException
        Return New ArgumentException(message)
    End Function

    Private NotInheritable Class Budget
        Private values As Long, metadata As Long, textCharacters As Long
        Public Sub AddValues(count As Long)
            If count < 0 OrElse count > MaximumValues - values Then Throw Invalid("Cell/point budget exceeded.")
            values += count
        End Sub
        Public Sub AddMetadata(count As Integer)
            If count < 0 OrElse count > MaximumValues OrElse count > CLng(MaximumValues) * 4 - metadata Then Throw Invalid("Metadata array budget exceeded.")
            metadata += count
        End Sub
        Public Sub AddText(units As Integer)
            Dim encoded As Long = 4L * ((CLng(units) * 2 + 2) \ 3)
            If units < 0 OrElse encoded > MaximumCharacters - textCharacters Then Throw Invalid("Semantic text budget exceeded.")
            textCharacters += encoded
        End Sub
    End Class

    <DataContract(Name:="document", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireDocument
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="artifacts", Order:=3, IsRequired:=True)> Public Property Artifacts As WireArtifact()
    End Class

    <DataContract(Name:="plot-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WirePlotEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="plot", Order:=3, IsRequired:=True)> Public Property Plot As WirePlot
    End Class

    <DataContract(Name:="artifact", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireArtifact
        <DataMember(Name:="id", Order:=0, IsRequired:=True)> Public Property Id As String
        <DataMember(Name:="kind", Order:=1, IsRequired:=True)> Public Property Kind As String
        <DataMember(Name:="caption", Order:=2, IsRequired:=True)> Public Property Caption As String
        <DataMember(Name:="table", Order:=3, IsRequired:=True)> Public Property Table As WireTable
        <DataMember(Name:="diagnostic", Order:=4, IsRequired:=True)> Public Property Diagnostic As WireDiagnostic
        <DataMember(Name:="reference", Order:=5, IsRequired:=True)> Public Property Reference As WireReference
    End Class

    <DataContract(Name:="table", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireTable
        <DataMember(Name:="rows", Order:=0, IsRequired:=True)> Public Property Rows As Integer
        <DataMember(Name:="columns", Order:=1, IsRequired:=True)> Public Property Columns As Integer
        <DataMember(Name:="values", Order:=2, IsRequired:=True)> Public Property Values As WireCell()
        <DataMember(Name:="titleRows", Order:=3, IsRequired:=True)> Public Property TitleRows As Integer
        <DataMember(Name:="headerTopRows", Order:=4, IsRequired:=True)> Public Property HeaderTopRows As Integer
        <DataMember(Name:="headerLeftColumns", Order:=5, IsRequired:=True)> Public Property HeaderLeftColumns As Integer
        <DataMember(Name:="footerRows", Order:=6, IsRequired:=True)> Public Property FooterRows As Integer
        <DataMember(Name:="isResultTable", Order:=7, IsRequired:=True)> Public Property IsResultTable As Boolean
        <DataMember(Name:="pvalueColumns", Order:=8, IsRequired:=True)> Public Property PvalueColumns As Integer()
        <DataMember(Name:="pvalueCells", Order:=9, IsRequired:=True)> Public Property PvalueCells As WireAddress()
    End Class

    <DataContract(Name:="cell", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireCell
        <DataMember(Name:="kind", Order:=0, IsRequired:=True)> Public Property Kind As String
        <DataMember(Name:="data", Order:=1, IsRequired:=True)> Public Property Data As String
    End Class

    <DataContract(Name:="address", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireAddress
        <DataMember(Name:="row", Order:=0, IsRequired:=True)> Public Property Row As Integer
        <DataMember(Name:="column", Order:=1, IsRequired:=True)> Public Property Column As Integer
    End Class

    <DataContract(Name:="diagnostic", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireDiagnostic
        <DataMember(Name:="severity", Order:=0, IsRequired:=True)> Public Property Severity As Integer
        <DataMember(Name:="code", Order:=1, IsRequired:=True)> Public Property Code As String
        <DataMember(Name:="message", Order:=2, IsRequired:=True)> Public Property Message As String
        <DataMember(Name:="fieldPath", Order:=3, IsRequired:=True)> Public Property FieldPath As String
    End Class

    <DataContract(Name:="reference", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireReference
        <DataMember(Name:="key", Order:=0, IsRequired:=True)> Public Property Key As String
        <DataMember(Name:="purpose", Order:=1, IsRequired:=True)> Public Property Purpose As String
        <DataMember(Name:="description", Order:=2, IsRequired:=True)> Public Property Description As String
    End Class

    <DataContract(Name:="scatter", Namespace:=ContractNamespace)>
    Private NotInheritable Class WirePlot
        <DataMember(Name:="key", Order:=0, IsRequired:=True)> Public Property Key As String
        <DataMember(Name:="title", Order:=1, IsRequired:=True)> Public Property Title As String
        <DataMember(Name:="xTitle", Order:=2, IsRequired:=True)> Public Property XTitle As String
        <DataMember(Name:="yTitle", Order:=3, IsRequired:=True)> Public Property YTitle As String
        <DataMember(Name:="xmin", Order:=4, IsRequired:=True)> Public Property XMinimum As String
        <DataMember(Name:="xmax", Order:=5, IsRequired:=True)> Public Property XMaximum As String
        <DataMember(Name:="xmajor", Order:=6, IsRequired:=True)> Public Property XMajor As String
        <DataMember(Name:="ymin", Order:=7, IsRequired:=True)> Public Property YMinimum As String
        <DataMember(Name:="ymax", Order:=8, IsRequired:=True)> Public Property YMaximum As String
        <DataMember(Name:="ymajor", Order:=9, IsRequired:=True)> Public Property YMajor As String
        <DataMember(Name:="logarithmic", Order:=10, IsRequired:=True)> Public Property Logarithmic As Boolean
        <DataMember(Name:="available", Order:=11, IsRequired:=True)> Public Property Available As Boolean
        <DataMember(Name:="diagnostic", Order:=12, IsRequired:=True)> Public Property Diagnostic As String
        <DataMember(Name:="series", Order:=13, IsRequired:=True)> Public Property Series As WireSeries()
    End Class

    <DataContract(Name:="series", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireSeries
        <DataMember(Name:="name", Order:=0, IsRequired:=True)> Public Property Name As String
        <DataMember(Name:="x", Order:=1, IsRequired:=True)> Public Property X As String()
        <DataMember(Name:="y", Order:=2, IsRequired:=True)> Public Property Y As String()
        <DataMember(Name:="labels", Order:=3, IsRequired:=True)> Public Property Labels As String()
        <DataMember(Name:="markers", Order:=4, IsRequired:=True)> Public Property Markers As Boolean
        <DataMember(Name:="connect", Order:=5, IsRequired:=True)> Public Property Connect As Boolean
        <DataMember(Name:="color", Order:=6, IsRequired:=True)> Public Property Color As Integer
        <DataMember(Name:="dashed", Order:=7, IsRequired:=True)> Public Property Dashed As Boolean
        <DataMember(Name:="emphasis", Order:=8, IsRequired:=True)> Public Property Emphasis As Boolean
    End Class
End Class
