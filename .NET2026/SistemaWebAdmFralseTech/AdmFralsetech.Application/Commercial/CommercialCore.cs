// Firma: FRANCO LARA - 05/12/2026 | Núcleo comercial: parámetros del emisor por fecha, cálculo de importes con IGV, montos en letras y lectura de decimales.
using System.Globalization;
using System.Text;
using System.Text.Json;

namespace AdmFralsetech.Application.Commercial;

public sealed class CommercialParameters
{
    public decimal? TasaIGV { get; set; }
    public decimal? TipoCambio { get; set; }
    public DateOnly? FechaTipoCambio { get; set; }
    public string Ruc { get; set; } = "";
    public string RazonSocial { get; set; } = "";
    public string? NombreComercial { get; set; }
    public string? Direccion { get; set; }
    public string? CodigoUbigeo { get; set; }
    public string CodigoEstablecimiento { get; set; } = "0000";
    public string? Telefono { get; set; }
    public string? Correo { get; set; }
    public string? Web { get; set; }
    public string? SubtituloCotizacion { get; set; }
    public string? ConsideracionesCotizacion { get; set; }
    public int ValidezCotizacionDias { get; set; } = 15;
    public string? NombreFirmante { get; set; }
    public string? CargoFirmante { get; set; }
    public string? FirmaDocumentoJson { get; set; }
    public string? CuentaDetraccion { get; set; }
    public string AmbienteSunat { get; set; } = "BETA";
    public string? CuentasBancarias { get; set; }
    public string? Distrito { get; set; }
    public string? Provincia { get; set; }
    public string? Departamento { get; set; }
    public List<SeriesOption> Series { get; set; } = [];
    public List<WithholdingOption> Detracciones { get; set; } = [];

    public string Ubicacion => string.Join(" - ", new[] { Distrito, Provincia, Departamento }.Where(text => !string.IsNullOrWhiteSpace(text)));
    public WithholdingOption? Withholding(string? code) => Detracciones.FirstOrDefault(item => item.Codigo == code);
}

public sealed record SeriesOption(string Tipo, string Serie);
public sealed record WithholdingOption(string Codigo, string Descripcion, decimal Porcentaje, decimal MontoMinimo);

public interface ICommercialParametersRepository
{
    Task<CommercialParameters> GetAsync(string actor, DateOnly date, CancellationToken ct);
}

public sealed class CommercialException(string message) : Exception(message);

public static class Json
{
    public static readonly JsonSerializerOptions Options = new(JsonSerializerDefaults.Web) { PropertyNameCaseInsensitive = true };
    public static T Read<T>(string json) => JsonSerializer.Deserialize<T>(json, Options)!;
    public static string Write(object value) => JsonSerializer.Serialize(value);
}

public static class Numbers
{
    public static bool TryParse(string? text, int maxDecimals, out decimal value)
    {
        value = 0;
        if (string.IsNullOrWhiteSpace(text)) return false;
        text = text.Trim().Replace(",", "");
        if (!decimal.TryParse(text, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out value)) return false;
        var point = text.IndexOf('.');
        return point < 0 || text.Length - point - 1 <= maxDecimals;
    }

    public static string Money(decimal value) => value.ToString("#,0.00", CultureInfo.InvariantCulture);
    public static string Plain(decimal value, int decimals = 2) => value.ToString("F" + decimals, CultureInfo.InvariantCulture);
    public static string Quantity(decimal value) => value.ToString("#,0.####", CultureInfo.InvariantCulture);
    public static decimal Round2(decimal value) => Math.Round(value, 2, MidpointRounding.AwayFromZero);
}

/// <summary>Montos de una línea de venta según SUNAT: valor de venta sin IGV, IGV y precio con IGV.</summary>
public sealed record SaleLine(decimal ValorUnitario, decimal PrecioUnitario, decimal ValorVenta, decimal Igv, decimal Importe)
{
    public static bool Taxed(string affectation) => affectation.StartsWith('1');

    public static SaleLine Calculate(decimal quantity, decimal price, bool priceIncludesTax, string affectation, decimal rate)
    {
        if (!Taxed(affectation))
        {
            var value = Numbers.Round2(quantity * price);
            return new(price, price, value, 0, value);
        }
        if (priceIncludesTax)
        {
            var total = Numbers.Round2(quantity * price);
            var unitValue = Math.Round(price / (1 + rate), 6, MidpointRounding.AwayFromZero);
            var value = Numbers.Round2(quantity * price / (1 + rate));
            return new(unitValue, price, value, total - value, total);
        }
        var baseValue = Numbers.Round2(quantity * price);
        var tax = Numbers.Round2(baseValue * rate);
        return new(price, Math.Round(price * (1 + rate), 6, MidpointRounding.AwayFromZero), baseValue, tax, baseValue + tax);
    }
}

public static class AmountInWords
{
    private static readonly string[] Units = ["", "UNO", "DOS", "TRES", "CUATRO", "CINCO", "SEIS", "SIETE", "OCHO", "NUEVE", "DIEZ",
        "ONCE", "DOCE", "TRECE", "CATORCE", "QUINCE", "DIECISÉIS", "DIECISIETE", "DIECIOCHO", "DIECINUEVE", "VEINTE",
        "VEINTIUNO", "VEINTIDÓS", "VEINTITRÉS", "VEINTICUATRO", "VEINTICINCO", "VEINTISÉIS", "VEINTISIETE", "VEINTIOCHO", "VEINTINUEVE"];
    private static readonly string[] Tens = ["", "", "", "TREINTA", "CUARENTA", "CINCUENTA", "SESENTA", "SETENTA", "OCHENTA", "NOVENTA"];
    private static readonly string[] Hundreds = ["", "CIENTO", "DOSCIENTOS", "TRESCIENTOS", "CUATROCIENTOS", "QUINIENTOS", "SEISCIENTOS", "SETECIENTOS", "OCHOCIENTOS", "NOVECIENTOS"];

    /// <summary>"SON: MIL CIENTO OCHO CON 00/100 SOLES".</summary>
    public static string Write(decimal amount, string currencyWords)
    {
        amount = Numbers.Round2(Math.Abs(amount));
        var integer = (long)Math.Truncate(amount);
        var cents = (int)((amount - integer) * 100);
        var words = integer == 0 ? "CERO" : Number(integer).Replace("UNO MIL", "UN MIL").Trim();
        return $"SON: {words} CON {cents:00}/100 {currencyWords}".Replace("  ", " ");
    }

    private static string Number(long value)
    {
        if (value >= 1_000_000)
        {
            var millions = value / 1_000_000;
            var rest = value % 1_000_000;
            var head = millions == 1 ? "UN MILLÓN" : Number(millions).Replace("VEINTIUNO", "VEINTIÚN").TrimEnd() + " MILLONES";
            if (millions != 1 && head.EndsWith("UNO MILLONES")) head = head[..^"UNO MILLONES".Length] + "UN MILLONES";
            return (head + " " + Number(rest)).Trim();
        }
        if (value >= 1000)
        {
            var thousands = value / 1000;
            var rest = value % 1000;
            var head = thousands == 1 ? "MIL" : Hundred((int)thousands).Replace("VEINTIUNO", "VEINTIÚN") + " MIL";
            if (head.EndsWith(" UNO MIL")) head = head[..^" UNO MIL".Length] + " UN MIL";
            return (head + " " + Hundred((int)rest)).Trim();
        }
        return Hundred((int)value);
    }

    private static string Hundred(int value)
    {
        if (value == 0) return "";
        if (value == 100) return "CIEN";
        var text = new StringBuilder(Hundreds[value / 100]);
        var rest = value % 100;
        if (rest > 0)
        {
            if (text.Length > 0) text.Append(' ');
            if (rest < 30) text.Append(Units[rest]);
            else
            {
                text.Append(Tens[rest / 10]);
                if (rest % 10 > 0) text.Append(" Y ").Append(Units[rest % 10]);
            }
        }
        return text.ToString();
    }
}
