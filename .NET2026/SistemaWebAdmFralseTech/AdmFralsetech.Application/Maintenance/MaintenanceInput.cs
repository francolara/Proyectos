using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace AdmFralsetech.Application.Maintenance;

// Firma: FRANCO LARA - 05/12/2026 | Validación de clientes (documento SUNAT, condición de pago), contactos, tipo de cambio y productos (precio, catálogos SUNAT, detracción).
public sealed record ValidatedInput(string Payload, byte[]? Version, IReadOnlyList<ValidationIssue> Issues);

public static partial class MaintenanceInput
{
    public const string IntegerInputPattern = "[0-9]{1,9}";

    [GeneratedRegex(@"\A[0-9]{1,9}\z", RegexOptions.CultureInvariant)]
    private static partial Regex IntegerPattern();

    [GeneratedRegex(@"\A\d{1,6}(\.\d{1,4})?\z", RegexOptions.CultureInvariant)]
    private static partial Regex RatePattern();

    [GeneratedRegex(@"\A\d{1,10}(\.\d{1,4})?\z", RegexOptions.CultureInvariant)]
    private static partial Regex MoneyPattern();

    public static ValidatedInput Validate(EntityDefinition entity, IReadOnlyDictionary<string, string?> fields, long? id, string? rowVersion)
    {
        var issues = new List<ValidationIssue>();
        var values = new Dictionary<string, object?>();
        byte[]? version = null;
        if (id.HasValue)
        {
            try { version = Convert.FromBase64String(rowVersion ?? ""); }
            catch (FormatException) { }
            if (id <= 0 || version?.Length != 8)
                issues.Add(new("", "Vuelve a abrir el registro para editarlo; falta su versión original."));
        }
        var clientType = fields.GetValueOrDefault("TipoEntidad");
        foreach (var field in entity.Fields.Where(field => field.Kind is not ("ReadOnly" or "AutoCode" or "Hidden")))
        {
            var text = fields.GetValueOrDefault(field.Name)?.Trim();
            if (entity.Key == "clientes" && (clientType == "JURIDICA" && field.Name is "Nombres" or "Apellidos" || clientType == "NATURAL" && field.Name == "RazonSocial"))
            { values[field.Name] = null; continue; }
            if (string.IsNullOrEmpty(text))
            {
                values[field.Name] = null;
                if (field.Required) issues.Add(new(field.Name, $"Completa {field.Label.ToLowerInvariant()}."));
                continue;
            }
            if (field.MaxLength > 0 && text.Length > field.MaxLength)
                issues.Add(new(field.Name, $"El máximo es {field.MaxLength} caracteres."));
            object? value = text;
            var valid = true;
            switch (field.Kind)
            {
                case "Boolean":
                    valid = bool.TryParse(text, out var flag);
                    value = flag;
                    break;
                case "Reference":
                    valid = long.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var reference) && reference > 0;
                    value = reference;
                    break;
                case "Date":
                    valid = DateOnly.TryParseExact(text, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out _);
                    break;
                case "Integer":
                    valid = IntegerPattern().IsMatch(text) && int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var integer);
                    value = valid ? int.Parse(text, CultureInfo.InvariantCulture) : null;
                    break;
                case "Rate":
                    valid = RatePattern().IsMatch(text) && decimal.Parse(text, CultureInfo.InvariantCulture) > 0;
                    value = valid ? decimal.Parse(text, CultureInfo.InvariantCulture) : null;
                    break;
                case "Money":
                    valid = MoneyPattern().IsMatch(text);
                    value = valid ? decimal.Parse(text, CultureInfo.InvariantCulture) : null;
                    break;
                case "Email":
                    valid = System.Net.Mail.MailAddress.TryCreate(text, out var mail) && mail.Address == text && text.Contains('.');
                    if (!valid) { issues.Add(new(field.Name, "Ingresa un correo válido.")); values[field.Name] = text; continue; }
                    break;
                case "Ubigeo":
                    valid = text.Length == 6 && text.All(char.IsAsciiDigit);
                    break;
                case "Select":
                    valid = field.Catalog switch
                    {
                        "EntityType" => MaintenanceDefinitions.EntityTypes.Any(option => option.Code == text),
                        "PaymentTerm" => MaintenanceDefinitions.PaymentTerms.Any(option => option.Code == text),
                        "IdentityDocument" => text.Length == 1 && char.IsAsciiLetterOrDigit(text[0]),
                        "SunatEnvironment" => text is "BETA" or "PRODUCCION",
                        "ProductType" => MaintenanceDefinitions.ProductTypes.Any(option => option.Code == text),
                        "Modality" => MaintenanceDefinitions.Modalities.Any(option => option.Code == text),
                        "Currency" => text is "PEN" or "USD",
                        "Units" => text.Length is >= 2 and <= 3 && text.All(char.IsAsciiLetterOrDigit),
                        "TaxAffectation" => text.Length == 2 && text.All(char.IsAsciiDigit),
                        "Withholding" => text.Length == 3 && text.All(char.IsAsciiDigit),
                        _ => false
                    };
                    break;
            }
            if (!valid) issues.Add(new(field.Name, $"Revisa {field.Label.ToLowerInvariant()}."));
            values[field.Name] = value;
        }
        string? Text(string key) => values.GetValueOrDefault(key)?.ToString();
        if (entity.Key == "clientes") ValidateClient(fields, values, issues, Text);
        if (entity.Key == "contactos" && (values.GetValueOrDefault("RecibeCotizaciones") is true || values.GetValueOrDefault("RecibeComprobantes") is true)
            && string.IsNullOrWhiteSpace(Text("Correo")))
            issues.Add(new("Correo", "Registra un correo para enviar cotizaciones o comprobantes."));
        if (entity.Key == "productos")
        {
            if (values.GetValueOrDefault("AfectoDetraccion") is true && string.IsNullOrEmpty(Text("CodigoDetraccion")))
                issues.Add(new("CodigoDetraccion", "Selecciona el código de detracción."));
            if (values.GetValueOrDefault("AfectoDetraccion") is not true) values["CodigoDetraccion"] = null;
            if (Text("Codigo") is { Length: > 0 } code)
            {
                values["Codigo"] = code.ToUpperInvariant();
                if (!code.All(c => char.IsAsciiLetterOrDigit(c) || c is '.' or '-' or '_'))
                    issues.Add(new("Codigo", "El código solo admite letras, números, punto y guiones."));
            }
        }
        if (entity.Key == "tipos-cambio")
        {
            if (values.GetValueOrDefault("Compra") is decimal buy && values.GetValueOrDefault("Venta") is decimal sell && buy > sell)
                issues.Add(new("Compra", "La compra no puede ser mayor que la venta."));
            if (DateOnly.TryParseExact(Text("Fecha"), "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var date)
                && date > DateOnly.FromDateTime(DateTime.UtcNow.AddHours(-5)))
                issues.Add(new("Fecha", "La fecha no puede ser futura."));
        }
        return new(JsonSerializer.Serialize(values), version, issues);
    }

    private static void ValidateClient(IReadOnlyDictionary<string, string?> fields, Dictionary<string, object?> values, List<ValidationIssue> issues, Func<string, string?> text)
    {
        var type = text("TipoEntidad");
        if (type == "JURIDICA") values["TipoIdentificacion"] = "6";
        var document = text("TipoIdentificacion");
        if (string.IsNullOrEmpty(document)) { issues.Add(new("TipoIdentificacion", "Selecciona el tipo de documento.")); return; }
        var number = text("NumeroIdentificacion")?.ToUpperInvariant();
        values["NumeroIdentificacion"] = number;
        if (document != "0" && string.IsNullOrEmpty(number))
            issues.Add(new("NumeroIdentificacion", "Ingresa el número de documento."));
        else if (document == "6" && (number!.Length != 11 || !number.All(char.IsAsciiDigit) || number[..2] is not ("10" or "15" or "16" or "17" or "20")))
            issues.Add(new("NumeroIdentificacion", "El RUC debe tener 11 dígitos y empezar con 10, 15, 16, 17 o 20."));
        else if (document == "1" && (number!.Length != 8 || !number.All(char.IsAsciiDigit)))
            issues.Add(new("NumeroIdentificacion", "El DNI debe tener 8 dígitos."));
        else if (number is { Length: > 0 } && !number.All(char.IsAsciiLetterOrDigit))
            issues.Add(new("NumeroIdentificacion", "El documento solo admite letras y números."));
        foreach (var name in type == "NATURAL" ? new[] { "Nombres", "Apellidos" } : ["RazonSocial"])
            if (string.IsNullOrWhiteSpace(text(name))) issues.Add(new(name, "Completa el nombre según el tipo de cliente."));
        if (!string.IsNullOrWhiteSpace(fields.GetValueOrDefault("DireccionFiscal")) && string.IsNullOrWhiteSpace(fields.GetValueOrDefault("CodigoUbigeo")))
            issues.Add(new("CodigoUbigeo", "Selecciona departamento, provincia y distrito de la dirección."));
        if (text("CondicionPago") == "CONTADO") values["DiasCredito"] = null;
        else if (values.GetValueOrDefault("DiasCredito") is not int days || days is < 1 or > 365)
            issues.Add(new("DiasCredito", "Indica los días de crédito (1 a 365)."));
    }
}
