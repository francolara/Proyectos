// Firma: FRANCO LARA - 05/12/2026 | Repositorios ADO.NET de parámetros comerciales y cotizaciones (JSON con cabecera, ítems, hitos y secciones).
using System.Data;
using AdmFralsetech.Application.Commercial;
using Microsoft.Data.SqlClient;

namespace AdmFralsetech.Infrastructure.Commercial;

internal static class Sql
{
    public static async Task<T> Run<T>(SqlConnectionFactory connections, string procedure, string actor, Action<SqlParameterCollection> parameters,
        Func<SqlCommand, Task<T>> execute, CancellationToken ct, int timeoutSeconds = 30)
    {
        try
        {
            await using var connection = connections.CreateConnection();
            await connection.OpenAsync(ct);
            await using var command = new SqlCommand(procedure, connection) { CommandType = CommandType.StoredProcedure, CommandTimeout = timeoutSeconds };
            command.Parameters.Add("@UsuarioId", SqlDbType.NVarChar, 128).Value = actor;
            parameters(command.Parameters);
            return await execute(command);
        }
        catch (SqlException error) when (error.Message.Contains("[ADM_", StringComparison.Ordinal))
        {
            var start = error.Message.IndexOf(']');
            throw new CommercialException(start >= 0 ? error.Message[(start + 1)..].Trim() : "No se pudo completar la operación.");
        }
        catch (SqlException error) when (error.Number is 2601 or 2627)
        { throw new CommercialException("Ya existe un registro con esos datos. Revísalos."); }
    }

    public static async Task<string?> Scalar(SqlCommand command, CancellationToken ct)
    {
        await using var reader = await command.ExecuteReaderAsync(ct);
        var text = new System.Text.StringBuilder();
        while (await reader.ReadAsync(ct)) if (!reader.IsDBNull(0)) text.Append(reader.GetString(0));
        return text.Length == 0 ? null : text.ToString();
    }

    public static DateTimeOffset Utc(SqlDataReader reader, int ordinal) => new(DateTime.SpecifyKind(reader.GetDateTime(ordinal), DateTimeKind.Utc));
    public static string? Text(SqlDataReader reader, int ordinal) => reader.IsDBNull(ordinal) ? null : reader.GetString(ordinal);
    public static object Db(object? value) => value ?? DBNull.Value;
}

public sealed class SqlCommercialParametersRepository(SqlConnectionFactory connections) : ICommercialParametersRepository
{
    public Task<CommercialParameters> GetAsync(string actor, DateOnly date, CancellationToken ct)
        => Sql.Run(connections, "dbo.spu_Comercial_Parametros", actor, p => p.Add("@Fecha", SqlDbType.Date).Value = date.ToDateTime(TimeOnly.MinValue),
            async command =>
            {
                var json = await Sql.Scalar(command, ct) ?? throw new CommercialException("Configura los datos de la empresa.");
                var data = Json.Read<CommercialParameters>(json);
                data.Series ??= []; data.Detracciones ??= [];
                return data;
            }, ct);
}

public sealed class SqlQuotationRepository(SqlConnectionFactory connections) : IQuotationRepository
{
    public Task<QuotationPage> ListAsync(string actor, string? search, string? state, long? clientId, int page, CancellationToken ct)
        => Sql.Run(connections, "dbo.spu_Cotizacion_Listar", actor, p =>
        {
            p.Add("@Pagina", SqlDbType.Int).Value = page;
            p.Add("@Busqueda", SqlDbType.NVarChar, 200).Value = Sql.Db(search);
            p.Add("@Estado", SqlDbType.NVarChar, 12).Value = Sql.Db(state);
            p.Add("@ClienteId", SqlDbType.BigInt).Value = Sql.Db(clientId);
        }, async command =>
        {
            await using var reader = await command.ExecuteReaderAsync(ct);
            var rows = new List<QuotationRow>();
            while (await reader.ReadAsync(ct))
                rows.Add(new(reader.GetInt64(0), reader.GetString(1), reader.GetInt16(2), DateOnly.FromDateTime(reader.GetDateTime(3)), DateOnly.FromDateTime(reader.GetDateTime(4)),
                    reader.GetString(5), reader.GetString(6), reader.GetString(7), reader.GetString(8), reader.GetString(9), reader.GetString(10), reader.GetDecimal(11),
                    Sql.Utc(reader, 12), reader.GetString(13), reader.IsDBNull(14) ? null : Sql.Utc(reader, 14), Sql.Text(reader, 15)));
            await reader.NextResultAsync(ct);
            var total = await reader.ReadAsync(ct) ? reader.GetInt64(0) : 0;
            await reader.NextResultAsync(ct);
            var states = new Dictionary<string, long>();
            while (await reader.ReadAsync(ct)) states[reader.GetString(0)] = reader.GetInt64(1);
            return new QuotationPage(rows, total, page, states);
        }, ct);

    public Task<QuotationRecord?> GetAsync(string actor, long id, CancellationToken ct)
        => Sql.Run<QuotationRecord?>(connections, "dbo.spu_Cotizacion_Obtener", actor, p => p.Add("@Id", SqlDbType.BigInt).Value = id, async command =>
        {
            await using var reader = await command.ExecuteReaderAsync(ct);
            var json = new System.Text.StringBuilder();
            while (await reader.ReadAsync(ct)) if (!reader.IsDBNull(0)) json.Append(reader.GetString(0));
            if (json.Length == 0) return null;
            var record = Json.Read<QuotationRecord>(json.ToString());
            // FOR JSON con INCLUDE_NULL_VALUES devuelve null en las listas vacías.
            record.Items ??= []; record.Hitos ??= []; record.Secciones ??= []; record.Versiones ??= []; record.Comprobantes ??= [];
            await reader.NextResultAsync(ct);
            while (await reader.ReadAsync(ct))
                record.Historial.Add(new(reader.GetString(0), reader.GetString(1), Sql.Utc(reader, 2), Sql.Text(reader, 3), Sql.Text(reader, 4), Sql.Text(reader, 5)));
            return record;
        }, ct);

    public Task<long> SaveAsync(string actor, long? id, byte[]? version, string payload, CancellationToken ct)
        => Sql.Run(connections, "dbo.spu_Cotizacion_Guardar", actor, p =>
        {
            p.Add("@CorrelacionId", SqlDbType.UniqueIdentifier).Value = Guid.NewGuid();
            p.Add("@Datos", SqlDbType.NVarChar, -1).Value = payload;
            p.Add("@Id", SqlDbType.BigInt).Value = Sql.Db(id);
            p.Add("@VersionOriginal", SqlDbType.Binary, 8).Value = Sql.Db(version);
        }, async command => Convert.ToInt64(await command.ExecuteScalarAsync(ct)), ct);

    public Task ChangeStateAsync(string actor, long id, byte[] version, string state, string? reason, CancellationToken ct)
        => Sql.Run(connections, "dbo.spu_Cotizacion_CambiarEstado", actor, p =>
        {
            p.Add("@CorrelacionId", SqlDbType.UniqueIdentifier).Value = Guid.NewGuid();
            p.Add("@Id", SqlDbType.BigInt).Value = id;
            p.Add("@VersionOriginal", SqlDbType.Binary, 8).Value = version;
            p.Add("@Estado", SqlDbType.NVarChar, 12).Value = state;
            p.Add("@Motivo", SqlDbType.NVarChar, 500).Value = Sql.Db(reason);
        }, async command => await command.ExecuteNonQueryAsync(ct), ct);

    public Task<long> NewVersionAsync(string actor, long id, byte[] version, CancellationToken ct)
        => Sql.Run(connections, "dbo.spu_Cotizacion_NuevaVersion", actor, p =>
        {
            p.Add("@CorrelacionId", SqlDbType.UniqueIdentifier).Value = Guid.NewGuid();
            p.Add("@Id", SqlDbType.BigInt).Value = id;
            p.Add("@VersionOriginal", SqlDbType.Binary, 8).Value = version;
        }, async command => Convert.ToInt64(await command.ExecuteScalarAsync(ct)), ct);
}

// Firma: FRANCO LARA - 08/12/2026 | Panel de inicio (spu_Inicio_Resumen).
public sealed class SqlDashboardRepository(SqlConnectionFactory connections) : IDashboardRepository
{
    public Task<DashboardData> GetAsync(string actor, CancellationToken ct)
        => Sql.Run(connections, "dbo.spu_Inicio_Resumen", actor, _ => { }, async command =>
        {
            var json = await Sql.Scalar(command, ct);
            var data = json is null ? new DashboardData() : Json.Read<DashboardData>(json);
            data.Acciones ??= []; data.Recientes ??= []; data.Meses ??= [];
            return data;
        }, ct);
}
