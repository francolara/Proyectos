using System.Data;
using GestionServicios.Application.Maintenance;
using Microsoft.Data.SqlClient;

namespace GestionServicios.Infrastructure.Maintenance;

public sealed class SqlCustomerStoreFilters(SqlConnectionFactory connections) : ICustomerStoreFilters
{
    public Task<CustomerStoreOptions> ListAsync(string actor, long? clientId, string? search, int page, CancellationToken ct) =>
        QueryAsync(actor, clientId, null, search, page, false, async reader =>
        {
            var rows = new List<CustomerStoreOption>();
            while (await reader.ReadAsync(ct))
                rows.Add(new(reader.GetInt64(0), reader.GetString(1), reader.GetString(2), Fico(reader, 3)));
            await reader.NextResultAsync(ct);
            await reader.ReadAsync(ct);
            return new CustomerStoreOptions(rows, reader.GetInt64(0), page);
        }, ct);

    public Task<CustomerStoreSelection?> ResolveAsync(string actor, long? clientId, long? storeId, CancellationToken ct) =>
        clientId is null
            ? Task.FromResult<CustomerStoreSelection?>(storeId is null ? new() : null)
            : QueryAsync<CustomerStoreSelection?>(actor, clientId, storeId, null, 1, true, async reader =>
            {
                if (!await reader.ReadAsync(ct)) return null;
                return new(new(clientId.Value, reader.GetString(0), reader.GetString(1)),
                    storeId is long id ? new(id, reader.GetString(2), reader.GetString(3), Fico(reader, 4)) : null);
            }, ct);

    private static string? Fico(SqlDataReader reader, int column) =>
        reader.FieldCount > column && !reader.IsDBNull(column) ? reader.GetString(column) : null;

    private async Task<T> QueryAsync<T>(string actor, long? clientId, long? storeId, string? search, int page,
        bool resolve, Func<SqlDataReader, Task<T>> read, CancellationToken ct)
    {
        try
        {
            await using var connection = connections.CreateConnection();
            await connection.OpenAsync(ct);
            await using var command = new SqlCommand("dbo.spu_FiltroClienteTienda_Consultar", connection)
            {
                CommandType = CommandType.StoredProcedure
            };
            command.Parameters.Add("@UsuarioId", SqlDbType.NVarChar, 128).Value = actor;
            command.Parameters.Add("@ClienteId", SqlDbType.BigInt).Value = (object?)clientId ?? DBNull.Value;
            command.Parameters.Add("@TiendaId", SqlDbType.BigInt).Value = (object?)storeId ?? DBNull.Value;
            command.Parameters.Add("@Busqueda", SqlDbType.NVarChar, 200).Value = (object?)search ?? DBNull.Value;
            command.Parameters.Add("@Pagina", SqlDbType.Int).Value = page;
            command.Parameters.Add("@Resolver", SqlDbType.Bit).Value = resolve;
            await using var reader = await command.ExecuteReaderAsync(ct);
            return await read(reader);
        }
        catch (SqlException error) when (error.Message.Contains("[HYT_", StringComparison.Ordinal))
        {
            throw new MaintenanceException(error.Message[(error.Message.IndexOf(']') + 1)..].Trim());
        }
    }
}
