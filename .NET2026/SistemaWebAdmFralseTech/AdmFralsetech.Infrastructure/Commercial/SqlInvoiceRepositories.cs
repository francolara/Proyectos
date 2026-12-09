// Firma: FRANCO LARA - 05/12/2026 | Repositorios ADO.NET de comprobantes (borrador, emisión, XML, archivos, referencias) y de la bandeja SUNAT (envíos, resúmenes y bajas).
using System.Data;
using AdmFralsetech.Application.Commercial;
using Microsoft.Data.SqlClient;

namespace AdmFralsetech.Infrastructure.Commercial;

public sealed class SqlInvoiceRepository(SqlConnectionFactory connections) : IInvoiceRepository
{
    public Task<InvoicePage> ListAsync(string actor, string? search, string? type, string? state, DateOnly? from, DateOnly? to, int page, CancellationToken ct)
        => Sql.Run(connections, "dbo.spu_Comprobante_Listar", actor, p =>
        {
            p.Add("@Pagina", SqlDbType.Int).Value = page;
            p.Add("@Busqueda", SqlDbType.NVarChar, 200).Value = Sql.Db(search);
            p.Add("@Tipo", SqlDbType.Char, 2).Value = Sql.Db(type);
            p.Add("@Estado", SqlDbType.NVarChar, 16).Value = Sql.Db(state);
            p.Add("@Desde", SqlDbType.Date).Value = Sql.Db(from?.ToDateTime(TimeOnly.MinValue));
            p.Add("@Hasta", SqlDbType.Date).Value = Sql.Db(to?.ToDateTime(TimeOnly.MinValue));
        }, async command =>
        {
            await using var reader = await command.ExecuteReaderAsync(ct);
            var rows = new List<InvoiceRow>();
            while (await reader.ReadAsync(ct))
                rows.Add(new(reader.GetInt64(0), reader.GetString(1), reader.GetString(2), reader.IsDBNull(3) ? null : reader.GetInt64(3),
                    DateOnly.FromDateTime(reader.GetDateTime(4)), reader.GetString(5), reader.GetString(6), reader.GetString(7), reader.GetString(8), reader.GetDecimal(9),
                    reader.GetString(10), Sql.Text(reader, 11), Sql.Utc(reader, 12), reader.GetString(13), reader.IsDBNull(14) ? null : Sql.Utc(reader, 14), Sql.Text(reader, 15)));
            await reader.NextResultAsync(ct);
            var total = await reader.ReadAsync(ct) ? reader.GetInt64(0) : 0;
            await reader.NextResultAsync(ct);
            var states = new Dictionary<string, long>();
            while (await reader.ReadAsync(ct)) states[reader.GetString(0)] = reader.GetInt64(1);
            return new InvoicePage(rows, total, page, states);
        }, ct);

    public Task<InvoiceRecord?> GetAsync(string actor, long id, CancellationToken ct)
        => Sql.Run<InvoiceRecord?>(connections, "dbo.spu_Comprobante_Obtener", actor, p => p.Add("@Id", SqlDbType.BigInt).Value = id, async command =>
        {
            await using var reader = await command.ExecuteReaderAsync(ct);
            var json = new System.Text.StringBuilder();
            while (await reader.ReadAsync(ct)) if (!reader.IsDBNull(0)) json.Append(reader.GetString(0));
            if (json.Length == 0) return null;
            var record = Json.Read<InvoiceRecord>(json.ToString());
            record.Items ??= []; record.Cuotas ??= []; record.Notas ??= []; record.Envios ??= [];
            await reader.NextResultAsync(ct);
            while (await reader.ReadAsync(ct))
                record.Historial.Add(new(reader.GetString(0), reader.GetString(1), Sql.Utc(reader, 2), Sql.Text(reader, 3), Sql.Text(reader, 4), Sql.Text(reader, 5)));
            return record;
        }, ct);

    public Task<long> SaveAsync(string actor, long? id, byte[]? version, string payload, CancellationToken ct)
        => Sql.Run(connections, "dbo.spu_Comprobante_Guardar", actor, p =>
        {
            p.Add("@CorrelacionId", SqlDbType.UniqueIdentifier).Value = Guid.NewGuid();
            p.Add("@Datos", SqlDbType.NVarChar, -1).Value = payload;
            p.Add("@Id", SqlDbType.BigInt).Value = Sql.Db(id);
            p.Add("@VersionOriginal", SqlDbType.Binary, 8).Value = Sql.Db(version);
        }, async command => Convert.ToInt64(await command.ExecuteScalarAsync(ct)), ct);

    public Task<long> EmitAsync(string actor, long id, byte[] version, CancellationToken ct)
        => Sql.Run(connections, "dbo.spu_Comprobante_Emitir", actor, p =>
        {
            p.Add("@CorrelacionId", SqlDbType.UniqueIdentifier).Value = Guid.NewGuid();
            p.Add("@Id", SqlDbType.BigInt).Value = id;
            p.Add("@VersionOriginal", SqlDbType.Binary, 8).Value = version;
        }, async command => Convert.ToInt64(await command.ExecuteScalarAsync(ct)), ct);

    public Task SaveXmlAsync(string actor, long id, string hash, string xml, CancellationToken ct)
        => Sql.Run(connections, "dbo.spu_Comprobante_GuardarXml", actor, p =>
        {
            p.Add("@Id", SqlDbType.BigInt).Value = id;
            p.Add("@HashFirma", SqlDbType.NVarChar, 100).Value = hash;
            p.Add("@XmlFirmado", SqlDbType.NVarChar, -1).Value = xml;
        }, async command => await command.ExecuteNonQueryAsync(ct), ct);

    public Task<ElectronicFiles?> FilesAsync(string actor, long? id, long? summaryId, CancellationToken ct)
        => Sql.Run<ElectronicFiles?>(connections, "dbo.spu_Comprobante_Archivos", actor, p =>
        {
            p.Add("@Id", SqlDbType.BigInt).Value = Sql.Db(id);
            p.Add("@ResumenId", SqlDbType.BigInt).Value = Sql.Db(summaryId);
        }, async command =>
        {
            await using var reader = await command.ExecuteReaderAsync(ct);
            if (!await reader.ReadAsync(ct) || reader.IsDBNull(0)) return null;
            return new ElectronicFiles(reader.GetString(0), Sql.Text(reader, 1), reader.IsDBNull(2) ? null : (byte[])reader[2]);
        }, ct);

    public Task<IReadOnlyList<InvoiceReference>> ReferencesAsync(string actor, long clientId, CancellationToken ct)
        => Sql.Run<IReadOnlyList<InvoiceReference>>(connections, "dbo.spu_Comprobante_Referencias", actor, p => p.Add("@ClienteId", SqlDbType.BigInt).Value = clientId, async command =>
        {
            await using var reader = await command.ExecuteReaderAsync(ct);
            var rows = new List<InvoiceReference>();
            while (await reader.ReadAsync(ct))
                rows.Add(new(reader.GetInt64(0), reader.GetString(1), reader.GetString(2), reader.GetInt64(3), DateOnly.FromDateTime(reader.GetDateTime(4)),
                    reader.GetString(5), reader.GetDecimal(6), reader.GetDecimal(7)));
            return rows;
        }, ct);
}

public sealed class SqlSunatRepository(SqlConnectionFactory connections) : ISunatRepository
{
    public Task<SunatInbox> InboxAsync(string actor, CancellationToken ct)
        => Sql.Run(connections, "dbo.spu_Sunat_Pendientes", actor, _ => { }, async command =>
        {
            await using var reader = await command.ExecuteReaderAsync(ct);
            var pending = new List<SunatPendingInvoice>();
            while (await reader.ReadAsync(ct))
                pending.Add(new(reader.GetInt64(0), reader.GetString(1), reader.GetString(2), reader.GetInt64(3), DateOnly.FromDateTime(reader.GetDateTime(4)),
                    reader.GetString(5), reader.GetString(6), reader.GetDecimal(7), reader.GetString(8), Sql.Text(reader, 9), reader.GetBoolean(10), reader.GetInt16(11),
                    Sql.Text(reader, 12), Sql.Text(reader, 13)));
            await reader.NextResultAsync(ct);
            var summaries = new List<SunatSummaryRow>();
            while (await reader.ReadAsync(ct))
                summaries.Add(new(reader.GetInt64(0), reader.GetString(1), reader.GetString(2), DateOnly.FromDateTime(reader.GetDateTime(3)), DateOnly.FromDateTime(reader.GetDateTime(4)),
                    reader.GetString(5), Sql.Text(reader, 6), Sql.Text(reader, 7), Sql.Text(reader, 8), reader.GetBoolean(9), reader.GetInt32(10)));
            await reader.NextResultAsync(ct);
            var states = new Dictionary<string, long>();
            while (await reader.ReadAsync(ct)) states[reader.GetString(0)] = reader.GetInt64(1);
            return new SunatInbox(pending, summaries, states);
        }, ct);

    public Task RegisterAsync(string actor, SunatResult result, CancellationToken ct)
        => Sql.Run(connections, "dbo.spu_Sunat_RegistrarEnvio", actor, p =>
        {
            p.Add("@CorrelacionId", SqlDbType.UniqueIdentifier).Value = Guid.NewGuid();
            p.Add("@Operacion", SqlDbType.NVarChar, 20).Value = result.Operacion;
            p.Add("@Ambiente", SqlDbType.NVarChar, 12).Value = result.Ambiente;
            p.Add("@ComprobanteId", SqlDbType.BigInt).Value = Sql.Db(result.ComprobanteId);
            p.Add("@ResumenId", SqlDbType.BigInt).Value = Sql.Db(result.ResumenId);
            p.Add("@NombreArchivo", SqlDbType.NVarChar, 60).Value = result.NombreArchivo;
            p.Add("@Ticket", SqlDbType.NVarChar, 60).Value = Sql.Db(result.Ticket);
            p.Add("@Exitoso", SqlDbType.Bit).Value = result.Exitoso;
            p.Add("@CodigoRespuesta", SqlDbType.NVarChar, 10).Value = Sql.Db(result.Codigo);
            p.Add("@Mensaje", SqlDbType.NVarChar, 2000).Value = Sql.Db(result.Mensaje is { Length: > 2000 } text ? text[..2000] : result.Mensaje);
            p.Add("@CdrZip", SqlDbType.VarBinary, -1).Value = Sql.Db(result.Cdr);
            p.Add("@Estado", SqlDbType.NVarChar, 16).Value = Sql.Db(result.Estado);
        }, async command => await command.ExecuteNonQueryAsync(ct), ct);

    public Task<long> GenerateSummaryAsync(string actor, DateOnly date, CancellationToken ct)
        => Sql.Run(connections, "dbo.spu_Sunat_GenerarResumen", actor, p =>
        {
            p.Add("@CorrelacionId", SqlDbType.UniqueIdentifier).Value = Guid.NewGuid();
            p.Add("@Fecha", SqlDbType.Date).Value = date.ToDateTime(TimeOnly.MinValue);
        }, async command => Convert.ToInt64(await command.ExecuteScalarAsync(ct)), ct);

    public Task<long?> RequestVoidAsync(string actor, long invoiceId, byte[] version, string reason, CancellationToken ct)
        => Sql.Run(connections, "dbo.spu_Sunat_SolicitarBaja", actor, p =>
        {
            p.Add("@CorrelacionId", SqlDbType.UniqueIdentifier).Value = Guid.NewGuid();
            p.Add("@Id", SqlDbType.BigInt).Value = invoiceId;
            p.Add("@VersionOriginal", SqlDbType.Binary, 8).Value = version;
            p.Add("@Motivo", SqlDbType.NVarChar, 100).Value = reason;
        }, async command => await command.ExecuteScalarAsync(ct) is long value ? value : (long?)null, ct);

    public Task<SunatSummaryRecord?> GetSummaryAsync(string actor, long id, CancellationToken ct)
        => Sql.Run(connections, "dbo.spu_Sunat_ResumenObtener", actor, p => p.Add("@Id", SqlDbType.BigInt).Value = id, async command =>
        {
            var json = await Sql.Scalar(command, ct);
            if (json is null) return null;
            var record = Json.Read<SunatSummaryRecord>(json);
            record.Lineas ??= [];
            return record;
        }, ct);

    public Task SaveSummaryXmlAsync(string actor, long id, string xml, CancellationToken ct)
        => Sql.Run(connections, "dbo.spu_Sunat_ResumenGuardarXml", actor, p =>
        {
            p.Add("@Id", SqlDbType.BigInt).Value = id;
            p.Add("@XmlFirmado", SqlDbType.NVarChar, -1).Value = xml;
        }, async command => await command.ExecuteNonQueryAsync(ct), ct);
}
