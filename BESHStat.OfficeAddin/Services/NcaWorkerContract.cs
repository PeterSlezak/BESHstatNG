using System.Buffers;
using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;
using BESHStatNG.Excel.Common.Nca;

namespace BESHStat.OfficeAddin.Services;

internal sealed record NcaWorkerRequest(int Version, SpreadsheetRangeData Source, NcaWorksheetOptions Options,
    int[] Columns, bool Headings, bool ValidateOnly, bool Slovak);

internal static class NcaWorkerContract
{
    internal const string Workflow = NcaPaneMethod.Id;
    private const string ValidationReceipt = "nca-validation-receipt";
    private const string Eligible = "nca.validation-eligible";
    private const string Ineligible = "nca.validation-ineligible";
    private static readonly NcaWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions(parseContiguousNumbers: true));

    internal static NcaWorkerRequest Capture(SpreadsheetRangeData source, NcaOfficeOptions options,
        bool validateOnly, bool slovak) => new(1, source, options.Analysis, options.Columns,
            options.Headings, validateOnly, slovak);

    internal static WorksheetWorkerRequest Prepare(NcaWorkerRequest request) =>
        WorksheetWorkerRequest.Create(Workflow, Validate(request), Json.NcaWorkerRequest);

    internal static NcaWorkerRequest DecodeFragments(ReadOnlySequence<byte> utf8) =>
        Validate(WorksheetWorkerRequest.Deserialize(utf8, Json.NcaWorkerRequest));

    private static NcaWorkerRequest Validate(NcaWorkerRequest? request)
    {
        if (request is not { Version: 1, Source: not null, Options: not null, Columns: not null } ||
            !MapValid(request.Columns, request.Source.ColumnCount, request.Options.Keyed, request.Options.ManualTerminal))
            throw new JsonException("Invalid NCA worksheet request.");
        GeeWorkerContract.ValidateRange(request.Source);
        var source = request.Source;
        if (source.StartRow < 1 || source.StartColumn < 1 || source.AddressDialect != SpreadsheetAddressDialect.ExcelA1)
            throw new JsonException("NCA requires exact physical worksheet coordinates.");
        SpreadsheetRangeAddress parsed;
        try { parsed = SpreadsheetRangeAddress.Parse(source.Address, source.WorksheetName); }
        catch (ArgumentException error) { throw new JsonException("Invalid NCA worksheet address.", error); }
        if (parsed.WorkbookName.Length != 0 || parsed.WorksheetName != source.WorksheetName ||
            parsed.StartRow != source.StartRow || parsed.StartColumn != source.StartColumn ||
            parsed.RowCount != source.RowCount || parsed.ColumnCount != source.ColumnCount)
            throw new JsonException("NCA worksheet coordinates do not match the capture.");
        return request;
    }

    internal static bool MapValid(int[] columns, int width, bool keyed, bool manualTerminal)
    {
        if (columns.Length != Enum.GetValues<NcaColumn>().Length ||
            columns.Any(column => column < 0 || column > width) ||
            columns.Where(column => column > 0).Distinct().Count() != columns.Count(column => column > 0))
            return false;
        return columns[(int)NcaColumn.Time] > 0 && columns[(int)NcaColumn.Concentration] > 0 &&
            (!keyed || columns[(int)NcaColumn.Subject] > 0) &&
            (!manualTerminal || columns[(int)NcaColumn.Terminal] > 0);
    }

    internal static NcaCapture MapCapture(NcaWorkerRequest request, CancellationToken token)
    {
        var source = request.Source;
        int first = request.Headings ? 1 : 0;
        var mapped = new NcaSourceRow[source.RowCount - first];
        var firstColumn = SpreadsheetRangeAddress.ColumnLetters(source.StartColumn);
        var lastColumn = SpreadsheetRangeAddress.ColumnLetters(source.StartColumn + source.ColumnCount - 1);
        for (int index = first; index < source.RowCount; index++)
        {
            token.ThrowIfCancellationRequested();
            var row = source.StartRow + index;
            var cells = source.Rows[index];
            SpreadsheetCellValue? Cell(NcaColumn role)
            {
                var column = request.Columns[(int)role];
                return column == 0 ? null : cells[column - 1];
            }
            mapped[index - first] = new NcaSourceRow
            {
                Row = row,
                Address = SpreadsheetRangeAddress.Parse($"{firstColumn}{row}:{lastColumn}{row}",
                    source.WorksheetName).QualifiedAddress,
                Time = Cell(NcaColumn.Time),
                Concentration = Cell(NcaColumn.Concentration),
                Subject = Cell(NcaColumn.Subject),
                Period = Cell(NcaColumn.Period),
                Treatment = Cell(NcaColumn.Treatment),
                Analyte = Cell(NcaColumn.Analyte),
                Sequence = Cell(NcaColumn.Sequence),
                DoseEvent = Cell(NcaColumn.DoseEvent),
                Dose = Cell(NcaColumn.Dose),
                DoseTime = Cell(NcaColumn.DoseTime),
                InfusionDuration = Cell(NcaColumn.InfusionDuration),
                InfusionRate = Cell(NcaColumn.InfusionRate),
                Terminal = Cell(NcaColumn.Terminal)
            };
        }
        int PhysicalColumn(NcaColumn role)
        {
            int position = request.Columns[(int)role];
            return position == 0 ? 0 : source.StartColumn + position - 1;
        }
        return new NcaCapture
        {
            Rows = mapped, Complete = true, HasHeader = request.Headings, Source = source.QualifiedAddress,
            ProfileColumns = new NcaProfileColumns(source.WorksheetName, PhysicalColumn(NcaColumn.Subject),
                PhysicalColumn(NcaColumn.Period), PhysicalColumn(NcaColumn.Treatment), PhysicalColumn(NcaColumn.Analyte))
        };
    }

    internal static OutputDocument Compute(NcaWorkerRequest request) => Compute(request, CancellationToken.None);

    internal static OutputDocument Compute(NcaWorkerRequest request, CancellationToken token)
    {
        var validation = NcaWorksheet.Validate(MapCapture(request, token), request.Options, token);
        if (!request.ValidateOnly && validation.CanRun)
            return NcaWorksheet.AnalysisReport(NcaWorksheet.Run(validation, token), request.Slovak);
        var review = NcaWorksheet.ValidationReport(validation, request.Slovak);
        if (!request.ValidateOnly)
        {
            var refusal = new OutputDiagnosticArtifact("nca-run-refused", OutputDiagnosticSeverity.Fault,
                "nca.run-refused", request.Slovak ? "Overte spôsobilosť vstupov." : "Check input eligibility.", "execution");
            return new OutputDocument(review.Artifacts.Append(refusal));
        }
        var status = validation.CanRun ? Eligible : Ineligible;
        var receipt = new OutputDiagnosticArtifact(ValidationReceipt, OutputDiagnosticSeverity.Warning, status, status, "execution");
        return new OutputDocument(review.Artifacts.Append(receipt));
    }

    internal static (OutputDocument Report, bool CanRun) ReadValidation(OutputDocument report)
    {
        if (report.Artifacts.SingleOrDefault(artifact => artifact.Id == ValidationReceipt) is not
            OutputDiagnosticArtifact { Severity: OutputDiagnosticSeverity.Warning, FieldPath: "execution" } receipt ||
            receipt.Code is not (Eligible or Ineligible) || receipt.Code != receipt.Message)
            throw new FormatException("Invalid NCA validation receipt.");
        return (new OutputDocument(report.Artifacts.Where(artifact => artifact.Id != ValidationReceipt)), receipt.Code == Eligible);
    }
}

[JsonSerializable(typeof(NcaWorkerRequest))]
internal sealed partial class NcaWorkerJson : JsonSerializerContext;
