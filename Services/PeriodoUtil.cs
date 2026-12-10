using System.Globalization;

namespace XmlToContpaqi;

/// <summary>
/// Utilidades de periodo contable (mes). El periodo se representa como "yyyy-MM"
/// para poder agrupar y filtrar todo lo que se genera dentro de un mes.
/// </summary>
public static class PeriodoUtil
{
    private static readonly CultureInfo Cultura = CultureInfo.GetCultureInfo("es-MX");

    /// <summary>Periodo del mes en curso.</summary>
    public static string Actual() => DateTime.Today.ToString("yyyy-MM", CultureInfo.InvariantCulture);

    /// <summary>Deriva el periodo "yyyy-MM" de una fecha en los formatos que usa la app.</summary>
    public static string De(string? fecha)
    {
        if (TryParse(fecha, out var d)) return d.ToString("yyyy-MM", CultureInfo.InvariantCulture);
        return "";
    }

    public static string DeFecha(DateTime? fecha) =>
        fecha.HasValue ? fecha.Value.ToString("yyyy-MM", CultureInfo.InvariantCulture) : "";

    /// <summary>Convierte "2026-09" o "2026-09-15" a un periodo canónico "yyyy-MM".</summary>
    public static string Normalizar(string? periodo)
    {
        if (string.IsNullOrWhiteSpace(periodo)) return "";
        string p = periodo!.Trim();
        if (p.Length > 7) p = p[..7];
        return DateTime.TryParseExact(p + "-01", "yyyy-MM-dd", CultureInfo.InvariantCulture,
            DateTimeStyles.None, out var d)
            ? d.ToString("yyyy-MM", CultureInfo.InvariantCulture)
            : "";
    }

    public static bool Valido(string? periodo) => Normalizar(periodo).Length > 0;

    /// <summary>Parsea la fecha en los formatos que puede guardar la app o venir de un XML.</summary>
    public static bool TryParse(string? fecha, out DateTime valor)
    {
        valor = default;
        if (string.IsNullOrWhiteSpace(fecha)) return false;
        string t = fecha!.Trim();

        string[] formatos =
        {
            "dd/MM/yyyy", "d/M/yyyy", "dd/MM/yyyy HH:mm:ss", "dd/MM/yyyyTHH:mm:ss",
            "yyyy-MM-dd", "yyyy-MM-ddTHH:mm:ss"
        };
        if (DateTime.TryParseExact(t, formatos, CultureInfo.InvariantCulture, DateTimeStyles.None, out valor))
            return true;

        return DateTime.TryParse(t, Cultura, DateTimeStyles.None, out valor)
            || DateTime.TryParse(t, CultureInfo.InvariantCulture, DateTimeStyles.None, out valor);
    }

    /// <summary>"2026-09" → "Septiembre 2026".</summary>
    public static string Etiqueta(string? periodo)
    {
        string p = Normalizar(periodo);
        if (p.Length == 0) return "Sin periodo";
        if (DateTime.TryParseExact(p + "-01", "yyyy-MM-dd", CultureInfo.InvariantCulture,
                DateTimeStyles.None, out var d))
        {
            string mes = Cultura.DateTimeFormat.GetMonthName(d.Month);
            return $"{char.ToUpperInvariant(mes[0])}{mes[1..]} {d.Year}";
        }
        return p;
    }

    /// <summary>Primer y ultimo dia del periodo "yyyy-MM". Devuelve false si no es valido.</summary>
    public static bool Rango(string? periodo, out DateTime desde, out DateTime hasta)
    {
        desde = default;
        hasta = default;
        string p = Normalizar(periodo);
        if (p.Length == 0) return false;

        if (!DateTime.TryParseExact(p + "-01", "yyyy-MM-dd", CultureInfo.InvariantCulture,
                DateTimeStyles.None, out var d))
            return false;

        desde = d;
        hasta = d.AddMonths(1).AddDays(-1);
        return true;
    }

    /// <summary>Periodo anterior o siguiente de un mes "yyyy-MM".</summary>
    public static string Desplazar(string? periodo, int meses)    {
        string p = Normalizar(periodo);
        if (p.Length == 0 || !DateTime.TryParseExact(p + "-01", "yyyy-MM-dd",
                CultureInfo.InvariantCulture, DateTimeStyles.None, out var d))
            return p;
        return d.AddMonths(meses).ToString("yyyy-MM", CultureInfo.InvariantCulture);
    }
}
