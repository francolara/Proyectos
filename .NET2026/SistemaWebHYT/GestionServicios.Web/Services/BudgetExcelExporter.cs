// Firma: FRANCO LARA | Create date: 12/12/2026 | Exporta el FICO opcional junto al nombre de la tienda.
// Firma: FRANCO LARA | Create date: 02/12/2026 | Exporta una revision de presupuesto desde la plantilla Excel oficial y conserva el encabezado comercial y toma las consideraciones de la revision.
// Firma: FRANCO LARA | Create date: 10/12/2026 | Aplica el símbolo de moneda a precios, subtotales e importes finales de Excel.
using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using GestionServicios.Application.Budgets;
using GestionServicios.Web.ViewModels.Budgets;

namespace GestionServicios.Web.Services;

public sealed class BudgetExcelExporter(IWebHostEnvironment environment, TimeProvider clock)
{
    private static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;

    public async Task<byte[]> ExportAsync(BudgetRecord record, CancellationToken ct)
    {
        var model = BudgetPrintModel.Create(record, "NUEVO", "", "", clock.GetUtcNow());
        var template = Path.Combine(environment.ContentRootPath, "Templates", "PresupuestoNuevo.xlsx");
        using var stream = new MemoryStream();
        await using (var source = File.OpenRead(template))
            await source.CopyToAsync(stream, ct);
        stream.Position = 0;
        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            var book = document.WorkbookPart!;
            var sheet = book.WorksheetParts.Single().Worksheet!;
            var data = sheet.GetFirstChild<SheetData>()!;
            var merges = sheet.GetFirstChild<MergeCells>()!;
            var groupSample = data.Elements<Row>().Single(row => row.RowIndex?.Value == 19);
            var lineSample = data.Elements<Row>().Single(row => row.RowIndex?.Value == 20);
            var footer = data.Elements<Row>().Where(row => row.RowIndex?.Value >= 31).ToArray();
            var footerMerges = merges.Elements<MergeCell>().Where(cell => RowNumber(cell.Reference!) >= 31).ToArray();
            foreach (var row in footer.Append(groupSample).Append(lineSample)) row.Remove();
            foreach (var range in footerMerges) range.Remove();
            merges.Elements<MergeCell>().Single(cell => cell.Reference == "A19:J19").Remove();

            var stylesheet = book.WorkbookStylesPart!.Stylesheet!;
            var cellFormats = stylesheet.CellFormats!;
            const uint decimalFormatId = 4;
            var moneyFormatId = decimalFormatId;
            var symbol = model.Symbol.Trim();
            if (symbol.Length > 0)
            {
                var formats = stylesheet.NumberingFormats;
                if (formats is null)
                {
                    formats = new NumberingFormats();
                    stylesheet.PrependChild(formats);
                }
                var prefix = symbol.Replace("\\", "\\\\").Replace("\"", "\\\"");
                moneyFormatId = formats.Elements<NumberingFormat>()
                    .Select(format => format.NumberFormatId?.Value ?? 0).DefaultIfEmpty(163u).Max();
                moneyFormatId = Math.Max(moneyFormatId + 1, 164u);
                formats.Append(new NumberingFormat { NumberFormatId = moneyFormatId, FormatCode = $"\"{prefix} \"#,##0.00" });
                formats.Count = (uint)formats.ChildElements.Count;
            }

            var numericStyles = new Dictionary<(uint Original, uint Format), uint>();
            uint NumericStyle(uint original, uint format)
            {
                var key = (original, format);
                if (numericStyles.TryGetValue(key, out var existing)) return existing;
                var style = (CellFormat)cellFormats.ElementAt((int)original).CloneNode(true);
                style.NumberFormatId = format;
                style.ApplyNumberFormat = true;
                var index = (uint)cellFormats.ChildElements.Count;
                cellFormats.Append(style);
                cellFormats.Count = index + 1;
                return numericStyles[key] = index;
            }

            void Amount(Row row, string column, decimal? amount, bool monetary = true)
            {
                var cell = CellAt(row, column);
                cell.StyleIndex = NumericStyle(cell.StyleIndex?.Value ?? 0, monetary ? moneyFormatId : decimalFormatId);
                PutNumber(cell, amount);
            }

            void Heading(uint row, string column, string? value) =>
                PutText(CellAt(data.Elements<Row>().Single(item => item.RowIndex?.Value == row), column), value);

            var number = model.Number;
            var store = model.StoreLabel;

            Heading(1, "A", $"{model.CompanyText("RazonSocial")}\nRUC {model.CompanyText("Ruc")}");
            Heading(4, "B", model.Text("ClienteNombre"));
            Heading(5, "B", model.ClientAddress);
            Heading(5, "I", number);
            Heading(5, "J", BudgetPrintModel.Date(model.Text("FechaEmision")));
            Heading(7, "B", model.Text("Trimestre"));
            Heading(9, "A", model.Text("ZonaTexto"));
            Heading(9, "B", model.Text("VigenciaTexto"));
            Heading(11, "B", model.CompanyText("RazonSocial"));
            Heading(12, "B", model.Text("CodigoSAPProveedor"));
            Heading(13, "B", model.Text("ContratoMarco"));
            Heading(14, "B", model.Text("Especialidad"));
            Heading(15, "B", number);
            Heading(16, "B", string.IsNullOrWhiteSpace(model.Text("FechaEjecucion"))
                ? null : BudgetPrintModel.Date(model.Text("FechaEjecucion")));
            Heading(18, "J", $"PRECIO ({model.Currency})");
            Heading(18, "K", $"SUBTOTAL ({model.Currency})");

            void PutWrappedText(Row row, string text)
            {
                var notesCell = CellAt(row, "A");
                var notesStyle = (CellFormat)cellFormats.ElementAt((int)(notesCell.StyleIndex?.Value ?? 0)).CloneNode(true);
                notesStyle.Alignment ??= new Alignment();
                notesStyle.Alignment.WrapText = true;
                notesStyle.ApplyAlignment = true;
                notesCell.StyleIndex = (uint)cellFormats.ChildElements.Count;
                cellFormats.Append(notesStyle);
                cellFormats.Count = (uint)cellFormats.ChildElements.Count;
                row.Height = Math.Clamp(text.Split('\n').Sum(line => Math.Max(1, (line.Length + 108) / 109)) * 12, 12, 405);
                row.CustomHeight = true;
                PutText(notesCell, text);
            }

            uint index = 19;
            var groups = model.Groups;
            foreach (var group in groups)
            {
                ct.ThrowIfCancellationRequested();
                var groupRow = CopyRow(groupSample, index);
                PutWrappedText(groupRow, model.DetailHeading(group.Name, index == 19));
                Amount(groupRow, "K", model.GroupAmount(group));
                data.Append(groupRow);
                merges.Append(new MergeCell { Reference = $"A{index}:J{index}" });
                index++;

                foreach (var line in group.Lines)
                {
                    var row = CopyRow(lineSample, index++);
                    var description = BudgetPrintModel.Value(line, "Descripcion");
                    var lines = description.Split('\n').Sum(text => Math.Max(1, (text.Length + 36) / 37));
                    row.Height = Math.Clamp(Math.Max(lines, (store.Length + 14) / 15) * 12 + 4, 20, 405);
                    row.CustomHeight = true;
                    PutText(CellAt(row, "A"), store);
                    PutText(CellAt(row, "B"), BudgetPrintModel.Value(line, "CentroSAPFICO"));
                    PutText(CellAt(row, "C"), BudgetPrintModel.Value(line, "NumeroNecesidad"));
                    PutText(CellAt(row, "D"), BudgetPrintModel.Value(line, "TipoServicio"));
                    var position = BudgetPrintModel.Value(line, "Posicion");
                    if (int.TryParse(position, NumberStyles.AllowLeadingSign, Invariant, out var positionNumber))
                        PutNumber(CellAt(row, "E"), positionNumber);
                    else
                        PutText(CellAt(row, "E"), position);
                    PutText(CellAt(row, "F"), BudgetPrintModel.Value(line, "CodigoMaterialSAP"));
                    PutText(CellAt(row, "G"), description);
                    PutText(CellAt(row, "H"), BudgetPrintModel.Value(line, "Unidad"));
                    Amount(row, "I", BudgetPrintModel.Amount(line, "Cantidad"), monetary: false);
                    Amount(row, "J", BudgetPrintModel.Amount(line, "PrecioUnitario"));
                    Amount(row, "K", model.LineAmount(line));
                    data.Append(row);
                }
            }

            if (groups.Count == 0)
            {
                var empty = CopyRow(groupSample, index);
                PutWrappedText(empty, model.DetailHeading("El presupuesto no contiene partidas.", true));
                data.Append(empty);
                merges.Append(new MergeCell { Reference = $"A{index}:J{index}" });
                index++;
            }

            var startFooter = index;
            foreach (var original in footer)
                data.Append(CopyRow(original, startFooter + original.RowIndex!.Value - 31));
            foreach (var range in footerMerges)
            {
                var shifted = range.Reference!.Value!.Split(':')
                    .Select(address => Column(address) + (startFooter + RowNumber(address) - 31).ToString(Invariant));
                merges.Append(new MergeCell { Reference = string.Join(":", shifted) });
            }
            merges.Count = (uint)merges.ChildElements.Count;

            Row Footer(uint templateRow) =>
                data.Elements<Row>().Single(row => row.RowIndex?.Value == startFooter + templateRow - 31);
            var tax = BudgetPrintModel.Amount(model.Revision, "TasaIGVAplicada");
            PutText(CellAt(Footer(33), "H"), tax is decimal rate ? $"IGV {(rate * 100).ToString("0.##", Invariant)}%" : "IGV");
            Amount(Footer(32), "J", BudgetPrintModel.Amount(model.Revision, "Subtotal"));
            Amount(Footer(33), "J", BudgetPrintModel.Amount(model.Revision, "Impuesto"));
            Amount(Footer(34), "J", BudgetPrintModel.Amount(model.Revision, "Total"));
            var notes = model.Text("Consideraciones");
            var notesRow = Footer(36);
            PutWrappedText(notesRow, notes);
            PutText(CellAt(Footer(38), "A"), TextOrDefault(model.Text("Firmante"), model.CompanyText("NombreFirmante")));
            PutText(CellAt(Footer(39), "A"), TextOrDefault(model.Text("CargoFirmante"), model.CompanyText("CargoFirmante")));

            var last = data.Elements<Row>().Last().RowIndex!.Value;
            sheet.GetFirstChild<SheetDimension>()!.Reference = $"A1:K{last}";
            book.Workbook!.DefinedNames!.Elements<DefinedName>().Single(name => name.Name == "_xlnm.Print_Area")
                .Text = $"Presupuesto!$A$1:$K${last}";
        }
        return stream.ToArray();
    }

    private static string TextOrDefault(string value, string fallback) => string.IsNullOrWhiteSpace(value) ? fallback : value;

    private static uint RowNumber(string address) => uint.Parse(address[Column(address).Length..], Invariant);

    private static string Column(string address) => address.TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9');

    private static Row CopyRow(Row source, uint index)
    {
        var row = (Row)source.CloneNode(true);
        row.RowIndex = index;
        foreach (var cell in row.Elements<Cell>())
            cell.CellReference = Column(cell.CellReference!) + index.ToString(Invariant);
        return row;
    }

    private static Cell CellAt(Row row, string column)
    {
        var address = column + row.RowIndex!.Value.ToString(Invariant);
        var cell = row.Elements<Cell>().FirstOrDefault(item => item.CellReference == address);
        if (cell is not null) return cell;
        cell = new Cell { CellReference = address };
        var next = row.Elements<Cell>().FirstOrDefault(item => string.CompareOrdinal(Column(item.CellReference!), column) > 0);
        row.InsertBefore(cell, next);
        return cell;
    }

    private static void PutText(Cell cell, string? value)
    {
        cell.RemoveAllChildren();
        cell.DataType = null;
        if (string.IsNullOrEmpty(value)) return;
        cell.DataType = CellValues.InlineString;
        cell.InlineString = new InlineString(new Text(value) { Space = SpaceProcessingModeValues.Preserve });
    }

    private static void PutNumber(Cell cell, decimal? value)
    {
        cell.RemoveAllChildren();
        cell.DataType = null;
        if (value is decimal number) cell.CellValue = new CellValue(number.ToString(Invariant));
    }
}
