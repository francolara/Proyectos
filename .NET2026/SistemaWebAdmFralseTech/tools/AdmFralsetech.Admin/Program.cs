// Firma: FRANCO LARA - 05/12/2026 | Crea el administrador inicial (correo como usuario) con contraseña temporal generada y cambio obligatorio al ingresar.
using System.Data;
using System.Security.Cryptography;
using AdmFralsetech.Application.Security;
using Microsoft.AspNetCore.Identity;
using Microsoft.Data.SqlClient;

if (args.Length < 1 || args[0] != "crear-admin")
{
    Console.WriteLine("AdmFralsetech: herramienta administrativa de ejecución manual.");
    Console.WriteLine("Uso: crear-admin  (variables ADM_CONNECTION, ADM_ADMIN_EMAIL, ADM_ADMIN_NAMES, ADM_ADMIN_SURNAMES, ADM_SECRET_FILE)");
    Console.WriteLine("La contraseña temporal se escribe solo en ADM_SECRET_FILE; nunca en consola.");
    return 0;
}
string Required(string name) => Environment.GetEnvironmentVariable(name) is { Length: > 0 } value ? value : throw new InvalidOperationException("Falta configurar " + name);
try
{
    var email = Required("ADM_ADMIN_EMAIL").Trim().ToLowerInvariant();
    if (!System.Net.Mail.MailAddress.TryCreate(email, out var mail) || mail.Address != email) throw new InvalidOperationException("Correo no válido.");
    var secretFile = Required("ADM_SECRET_FILE");
    const string lower = "abcdefghijkmnopqrstuvwxyz", upper = "ABCDEFGHJKLMNPQRSTUVWXYZ", digits = "23456789", symbols = "!#$%*+-=?@";
    var all = lower + upper + digits + symbols;
    var chars = new List<char> { lower[RandomNumberGenerator.GetInt32(lower.Length)], upper[RandomNumberGenerator.GetInt32(upper.Length)], digits[RandomNumberGenerator.GetInt32(digits.Length)], symbols[RandomNumberGenerator.GetInt32(symbols.Length)] };
    while (chars.Count < 16) chars.Add(all[RandomNumberGenerator.GetInt32(all.Length)]);
    var password = new string(chars.OrderBy(_ => RandomNumberGenerator.GetInt32(int.MaxValue)).ToArray());
    var id = Guid.NewGuid().ToString("N");
    var stamp = Guid.NewGuid().ToString("N");
    var hash = new PasswordHasher<AccessAccount>().HashPassword(new AccessAccount(id, email, email, null, stamp, true, null, [], []), password);

    await using var connection = new SqlConnection(Required("ADM_CONNECTION"));
    await connection.OpenAsync();
    await using var command = new SqlCommand("dbo.spu_CrearAdministradorInicial", connection) { CommandType = CommandType.StoredProcedure };
    command.Parameters.Add("@UsuarioId", SqlDbType.NVarChar, 128).Value = id;
    command.Parameters.Add("@Correo", SqlDbType.NVarChar, 256).Value = email;
    command.Parameters.Add("@Nombres", SqlDbType.NVarChar, 150).Value = Required("ADM_ADMIN_NAMES");
    command.Parameters.Add("@Apellidos", SqlDbType.NVarChar, 150).Value = Required("ADM_ADMIN_SURNAMES");
    command.Parameters.Add("@PasswordHash", SqlDbType.NVarChar, -1).Value = hash;
    command.Parameters.Add("@SecurityStamp", SqlDbType.NVarChar, -1).Value = stamp;
    command.Parameters.Add("@CorrelacionId", SqlDbType.UniqueIdentifier).Value = Guid.NewGuid();
    await command.ExecuteNonQueryAsync();
    await File.WriteAllTextAsync(secretFile, $"Usuario: {email}{Environment.NewLine}Contraseña temporal: {password}{Environment.NewLine}El sistema pedirá cambiarla en el primer ingreso.{Environment.NewLine}");
    Console.WriteLine("Administrador inicial creado. La contraseña temporal quedó en el archivo indicado.");
    return 0;
}
catch (InvalidOperationException exception) { Console.Error.WriteLine(exception.Message); return 1; }
catch (SqlException exception) { Console.Error.WriteLine("No se pudo completar la operación SQL: " + exception.Message); return 1; }
