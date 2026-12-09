// Firma: FRANCO LARA - 05/12/2026 | Repositorio ADO.NET de mantenimientos con contrato uniforme de listado y catálogos SUNAT (incluye tipos y modalidades de productos).
using System.Data;
using System.Text.Json;
using AdmFralsetech.Application.Maintenance;
using Microsoft.Data.SqlClient;

namespace AdmFralsetech.Infrastructure.Maintenance;

public sealed class SqlMaintenanceRepository(SqlConnectionFactory connections) : IMaintenanceRepository
{
    private static readonly string[] CatalogNames = ["Currency", "Departments", "Provinces", "Districts", "IdentityDocument", "Withholding", "Units", "TaxAffectation"];

    private static string Procedure(EntityDefinition entity, string operation)
    {
        if (!ReferenceEquals(MaintenanceDefinitions.Find(entity.Key), entity))
            throw new ArgumentException("Mantenimiento no reconocido.", nameof(entity));
        return $"dbo.spu_Mant{entity.DatabaseName}_{operation}";
    }

    private async Task<T> Execute<T>(string procedure, string actor, Action<SqlParameterCollection> parameters,
        Func<SqlCommand, Task<T>> execute, CancellationToken ct)
    {
        try
        {
            await using var connection = connections.CreateConnection();
            await connection.OpenAsync(ct);
            await using var command = new SqlCommand(procedure, connection) { CommandType = CommandType.StoredProcedure };
            command.Parameters.Add("@UsuarioId", SqlDbType.NVarChar, 128).Value = actor;
            parameters(command.Parameters);
            return await execute(command);
        }
        catch (SqlException error) when (error.Message.Contains("[ADM_", StringComparison.Ordinal))
        {
            var start = error.Message.IndexOf(']');
            throw new MaintenanceException(start >= 0 ? error.Message[(start + 1)..].Trim() : "No se pudo guardar el registro.");
        }
        catch (SqlException error) when (error.Number is 2601 or 2627)
        { throw new MaintenanceException("Ya existe un registro con esos datos. Revísalos."); }
    }

    private static string? Text(SqlDataReader reader, int ordinal) => reader.IsDBNull(ordinal) ? null : reader.GetString(ordinal);
    private static DateTimeOffset Utc(SqlDataReader reader, int ordinal) => new(DateTime.SpecifyKind(reader.GetDateTime(ordinal), DateTimeKind.Utc));

    public Task<MaintenancePage> ListAsync(EntityDefinition entity, string actorId, string? search, int page,
        long? parentId = null, bool activeOnly = false, CancellationToken cancellationToken = default)
        => Execute(Procedure(entity, "Listar"), actorId, p =>
        {
            p.Add("@Pagina", SqlDbType.Int).Value = page;
            p.Add("@Busqueda", SqlDbType.NVarChar, 200).Value = (object?)search ?? DBNull.Value;
            p.Add("@PadreId", SqlDbType.BigInt).Value = (object?)parentId ?? DBNull.Value;
            p.Add("@SoloActivos", SqlDbType.Bit).Value = activeOnly;
        }, async command =>
        {
            await using var reader = await command.ExecuteReaderAsync(cancellationToken);
            var rows = new List<MaintenanceRow>();
            while (await reader.ReadAsync(cancellationToken))
                rows.Add(new(reader.GetInt64(0), reader.GetString(1), reader.GetString(2), reader.GetString(3), Text(reader, 4),
                    Utc(reader, 5), reader.GetString(6), reader.IsDBNull(7) ? null : Utc(reader, 7), Text(reader, 8),
                    Text(reader, 9), Text(reader, 10), Text(reader, 11)));
            await reader.NextResultAsync(cancellationToken);
            var total = await reader.ReadAsync(cancellationToken) ? reader.GetInt64(0) : 0;
            return new MaintenancePage(rows, total, page);
        }, cancellationToken);

    public Task<RecordSnapshot?> GetAsync(EntityDefinition entity, string actorId, long id, int auditPage = 1,
        CancellationToken cancellationToken = default)
        => Execute<RecordSnapshot?>(Procedure(entity, "Obtener"), actorId, p =>
        {
            p.Add("@Id", SqlDbType.BigInt).Value = id;
            p.Add("@PaginaAuditoria", SqlDbType.Int).Value = auditPage;
        }, async command =>
        {
            await using var reader = await command.ExecuteReaderAsync(cancellationToken);
            if (!await reader.ReadAsync(cancellationToken) || reader.IsDBNull(0)) return null;
            var json = reader.GetString(0);
            if (string.IsNullOrWhiteSpace(json)) return null;
            var values = JsonSerializer.Deserialize<Dictionary<string, JsonElement>>(json)!;
            var audit = new List<AuditEntry>();
            await reader.NextResultAsync(cancellationToken);
            while (await reader.ReadAsync(cancellationToken))
                audit.Add(new(reader.GetString(0), reader.GetString(1), Utc(reader, 2), Text(reader, 3), Text(reader, 4), Text(reader, 5)));
            await reader.NextResultAsync(cancellationToken);
            var total = await reader.ReadAsync(cancellationToken) ? reader.GetInt64(0) : 0;
            return new RecordSnapshot(id, values, audit, total);
        }, cancellationToken);

    public Task<long> SaveAsync(EntityDefinition entity, string actorId, long? id, byte[]? version, string payload,
        CancellationToken cancellationToken = default)
        => Execute(Procedure(entity, "Guardar"), actorId, p =>
        {
            p.Add("@Id", SqlDbType.BigInt).Value = (object?)id ?? DBNull.Value;
            p.Add("@VersionOriginal", SqlDbType.Binary, 8).Value = (object?)version ?? DBNull.Value;
            p.Add("@CorrelacionId", SqlDbType.UniqueIdentifier).Value = Guid.NewGuid();
            p.Add("@Datos", SqlDbType.NVarChar, -1).Value = payload;
        }, async command => Convert.ToInt64(await command.ExecuteScalarAsync(cancellationToken)), cancellationToken);

    public Task<IReadOnlyDictionary<string, IReadOnlyList<CatalogOption>>> CatalogsAsync(string actorId, CancellationToken cancellationToken = default)
        => Execute<IReadOnlyDictionary<string, IReadOnlyList<CatalogOption>>>("dbo.spu_MantCatalogos", actorId, _ => { }, async command =>
        {
            var result = new Dictionary<string, IReadOnlyList<CatalogOption>>();
            await using var reader = await command.ExecuteReaderAsync(cancellationToken);
            foreach (var name in CatalogNames)
            {
                var options = new List<CatalogOption>();
                while (await reader.ReadAsync(cancellationToken))
                    options.Add(new(reader.GetString(0), reader.GetString(1), reader.IsDBNull(2) ? null : reader.GetDecimal(2)));
                result.Add(name, options);
                await reader.NextResultAsync(cancellationToken);
            }
            result.Add("EntityType", MaintenanceDefinitions.EntityTypes);
            result.Add("PaymentTerm", MaintenanceDefinitions.PaymentTerms);
            result.Add("ProductType", MaintenanceDefinitions.ProductTypes);
            result.Add("Modality", MaintenanceDefinitions.Modalities);
            return result;
        }, cancellationToken);
}
