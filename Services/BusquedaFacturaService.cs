using System.Globalization;
using System.Text;

namespace XmlToContpaqi;

/// <summary>Desde el punto de vista de la empresa: qué papel juega en el CFDI.</summary>
public enum DireccionBusqueda
{
    /// <summary>No se conoce; se busca tanto al emisor como al receptor.</summary>
    Ambas = 0,

    /// <summary>Me pagaron: la empresa emitió la factura, el banco muestra al cliente (receptor del CFDI).</summary>
    MePagaron = 1,

    /// <summary>Yo pagué: la empresa recibió la factura, el banco muestra al proveedor (emisor del CFDI).</summary>
    YoPague = 2
}

/// <summary>Datos que se capturan a mano leyendo el estado de cuenta (PDF o portal del banco).</summary>
public sealed class CriteriosBusqueda
{
    public string Rfc { get; init; } = "";
    public string Nombre { get; init; } = "";
    public decimal? Monto { get; init; }

    /// <summary>Margen en pesos que se acepta al comparar el importe.</summary>
    public decimal Tolerancia { get; init; } = 1m;

    public DireccionBusqueda Direccion { get; init; } = DireccionBusqueda.Ambas;

    /// <summary>"I", "E", "T", "P" o "" para todos.</summary>
    public string TipoComprobante { get; init; } = "";

    public DateTime? Desde { get; init; }
    public DateTime? Hasta { get; init; }

    public bool TieneCriterios =>
        !string.IsNullOrWhiteSpace(Rfc) ||
        !string.IsNullOrWhiteSpace(Nombre) ||
        Monto.HasValue;
}

/// <summary>Una factura candidata para el movimiento bancario capturado.</summary>
public sealed class CandidatoFactura
{
    public CfdiInfo Xml { get; init; } = null!;

    /// <summary>0 a 100 según qué tan bien coincide con los datos capturados.</summary>
    public int Score { get; init; }

    public string Motivos { get; init; } = "";
    public string ContraparteRfc { get; init; } = "";
    public string ContraparteNombre { get; init; } = "";

    /// <summary>"Emisor" o "Receptor": el lado del CFDI que coincidió con el banco.</summary>
    public string ContraparteLado { get; init; } = "";

    public bool CoincideRfc { get; init; }
    public bool CoincideMonto { get; init; }
    public decimal DiferenciaMonto { get; init; }
    public double SimilitudNombre { get; init; }
}

/// <summary>
/// Busca facturas dentro de los XML indexados comparando RFC, importe (con tolerancia)
/// y razón social, sin depender de interpretar el PDF del estado de cuenta.
/// </summary>
public static class BusquedaFacturaService
{
    private const decimal Centavos = 0.01m;

    private const int PesoRfc = 50;
    private const int PesoNombre = 30;
    private const int PesoMonto = 20;

    public static List<CandidatoFactura> Buscar(IEnumerable<CfdiInfo> xmls, CriteriosBusqueda c)
    {
        var resultado = new List<CandidatoFactura>();
        if (xmls == null || c == null || !c.TieneCriterios) return resultado;

        string rfcBuscado = NormalizarRfc(c.Rfc);
        bool tieneRfc = rfcBuscado.Length > 0;
        bool tieneNombre = !string.IsNullOrWhiteSpace(c.Nombre);
        bool tieneMonto = c.Monto.HasValue;
        decimal tolerancia = Math.Max(0m, c.Tolerancia);

        foreach (var x in xmls)
        {
            if (x == null || string.IsNullOrWhiteSpace(x.Uuid)) continue;

            if (!string.IsNullOrWhiteSpace(c.TipoComprobante) &&
                !string.Equals(x.TipoComprobante, c.TipoComprobante, StringComparison.OrdinalIgnoreCase))
                continue;

            if (c.Desde.HasValue || c.Hasta.HasValue)
            {
                if (!x.Fecha.HasValue) continue;
                if (c.Desde.HasValue && x.Fecha.Value.Date < c.Desde.Value.Date) continue;
                if (c.Hasta.HasValue && x.Fecha.Value.Date > c.Hasta.Value.Date) continue;
            }

            decimal diferencia = 0m;
            bool montoExacto = false;
            if (tieneMonto)
            {
                diferencia = Math.Abs(x.Total - c.Monto!.Value);
                if (diferencia > tolerancia) continue;
                montoExacto = diferencia <= Centavos;
            }

            var contrapartes = ObtenerContrapartes(x, c.Direccion);
            if (contrapartes.Count == 0) continue;

            // Elegir la contraparte que mejor explique el movimiento bancario.
            (string Rfc, string Nombre, string Lado) mejor = contrapartes[0];
            bool mejorRfc = false;
            double mejorSim = 0;
            double mejorBase = -1;
            foreach (var ct in contrapartes)
            {
                bool coincide = tieneRfc &&
                    string.Equals(NormalizarRfc(ct.Rfc), rfcBuscado, StringComparison.OrdinalIgnoreCase);
                double sim = tieneNombre ? SimilitudNombre(c.Nombre, ct.Nombre) : 0;
                double basePuntaje = (coincide ? PesoRfc : 0) + (sim * PesoNombre);

                if (basePuntaje > mejorBase)
                {
                    mejorBase = basePuntaje;
                    mejor = ct;
                    mejorRfc = coincide;
                    mejorSim = sim;
                }
            }

            // Sin monto, el RFC manda: descartar los que ni RFC ni nombre se parecen.
            if (tieneRfc && !tieneMonto && !mejorRfc && mejorSim < 0.60) continue;

            // Con nombre y sin monto/RFC: descartar parecidos muy lejanos.
            if (!tieneRfc && !tieneMonto && tieneNombre && mejorSim < 0.30) continue;

            int peso = (tieneRfc ? PesoRfc : 0) + (tieneNombre ? PesoNombre : 0) + (tieneMonto ? PesoMonto : 0);
            double puntos = mejorBase;
            if (tieneMonto)
                puntos += MontoPuntos(diferencia, tolerancia, montoExacto);

            int score = peso <= 0 ? 0 : (int)Math.Round(100 * puntos / peso);

            var motivos = new List<string>(4);
            if (!string.IsNullOrWhiteSpace(mejor.Lado)) motivos.Add(mejor.Lado);
            if (mejorRfc) motivos.Add("RFC ✓");

            // Si el RFC ya identificó a la contraparte, el nombre no aporta nada al usuario:
            // solo se muestra cuando es el motivo real del hallazgo.
            if (tieneNombre && !mejorRfc)
            {
                if (mejorSim >= 0.999) motivos.Add("Nombre ✓");
                else if (mejorSim >= 0.30) motivos.Add($"Nombre {mejorSim:P0}");
            }

            if (tieneMonto)
                motivos.Add(montoExacto ? "Monto ✓" : $"Monto ±{diferencia:N2}");
            if (!tieneRfc && !tieneNombre && !tieneMonto) motivos.Add("Sin criterios");

            resultado.Add(new CandidatoFactura
            {
                Xml = x,
                Score = Math.Clamp(score, 0, 100),
                Motivos = string.Join(" · ", motivos),
                ContraparteRfc = mejor.Rfc,
                ContraparteNombre = mejor.Nombre,
                ContraparteLado = mejor.Lado,
                CoincideRfc = mejorRfc,
                CoincideMonto = montoExacto,
                DiferenciaMonto = diferencia,
                SimilitudNombre = mejorSim
            });
        }

        return resultado
            .OrderByDescending(r => r.Score)
            .ThenByDescending(r => string.Equals(r.Xml.TipoComprobante, "I", StringComparison.OrdinalIgnoreCase))
            .ThenByDescending(r => r.CoincideMonto)
            .ThenByDescending(r => r.Xml.Fecha ?? DateTime.MinValue)
            .ThenBy(r => r.Xml.SerieFolio, StringComparer.OrdinalIgnoreCase)
            .ToList();
    }

    /// <summary>
    /// Puntos del importe. Un centavo de diferencia no debe empatar con un importe idéntico:
    /// el exacto recibe el peso completo y el aproximado queda siempre uno o más puntos abajo.
    /// </summary>
    private static double MontoPuntos(decimal diferencia, decimal tolerancia, bool montoExacto)
    {
        if (diferencia == 0m) return PesoMonto;
        if (montoExacto) return PesoMonto - 1;
        if (tolerancia <= 0m) return 0;
        double proporcion = 1 - (double)Math.Min(1, diferencia / tolerancia);
        return Math.Min(PesoMonto - 1, PesoMonto * proporcion);
    }

    private static List<(string Rfc, string Nombre, string Lado)> ObtenerContrapartes(CfdiInfo x, DireccionBusqueda direccion)
    {
        var emisor = (Rfc: x.RfcEmisor, Nombre: x.NombreEmisor, Lado: "Emisor");
        var receptor = (Rfc: x.RfcReceptor, Nombre: x.ReceptorMostrado, Lado: "Receptor");

        var lista = new List<(string, string, string)>(2);
        switch (direccion)
        {
            case DireccionBusqueda.MePagaron:
                lista.Add(receptor);
                break;
            case DireccionBusqueda.YoPague:
                lista.Add(emisor);
                break;
            default:
                if (!string.IsNullOrWhiteSpace(emisor.Rfc) || !string.IsNullOrWhiteSpace(emisor.Nombre))
                    lista.Add(emisor);
                if (!string.IsNullOrWhiteSpace(receptor.Rfc) || !string.IsNullOrWhiteSpace(receptor.Nombre))
                    lista.Add(receptor);
                break;
        }
        return lista;
    }

    // ------------------------------------------------------------------
    // Normalización y comparación
    // ------------------------------------------------------------------

    public static string NormalizarRfc(string? rfc)
    {
        if (string.IsNullOrWhiteSpace(rfc)) return "";
        var sb = new StringBuilder(rfc.Length);
        foreach (char c in rfc.Trim().ToUpperInvariant())
            if (char.IsLetterOrDigit(c)) sb.Append(c);
        return sb.ToString();
    }

    private static readonly HashSet<string> PalabrasSinValor = new(StringComparer.Ordinal)
    {
        "S", "A", "C", "V", "SA", "CV", "SC", "RL", "SAPI", "SAB", "SAS", "AC",
        "DE", "DEL", "LA", "EL", "LOS", "LAS", "Y", "SOFOM", "ENR", "SOCIEDAD",
        "ANONIMA", "CAPITAL", "VARIABLE", "RESPONSABILIDAD", "LIMITADA"
    };

    public static string NormalizarNombre(string? nombre)
    {
        if (string.IsNullOrWhiteSpace(nombre)) return "";

        string formD = nombre.Trim().ToUpperInvariant().Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(formD.Length);
        foreach (char c in formD)
        {
            if (CharUnicodeInfo.GetUnicodeCategory(c) == UnicodeCategory.NonSpacingMark) continue;
            sb.Append(char.IsLetterOrDigit(c) ? c : ' ');
        }

        var tokens = sb.ToString()
            .Split(' ', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Where(t => !PalabrasSinValor.Contains(t));

        return string.Join(' ', tokens);
    }

    /// <summary>0 = nada parecido, 1 = mismo nombre (ignorando acentos, puntuación y S.A. de C.V.).</summary>
    public static double SimilitudNombre(string? a, string? b)
    {
        string na = NormalizarNombre(a);
        string nb = NormalizarNombre(b);
        if (na.Length == 0 || nb.Length == 0) return 0;
        if (na == nb) return 1;
        if (na.Length >= 3 && nb.Length >= 3 &&
            (na.Contains(nb, StringComparison.Ordinal) || nb.Contains(na, StringComparison.Ordinal)))
            return 0.92;

        var ta = na.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        var tb = nb.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        int comunes = ta.Intersect(tb, StringComparer.Ordinal).Count();
        int union = ta.Union(tb, StringComparer.Ordinal).Count();
        double jaccard = union == 0 ? 0 : (double)comunes / union;

        int max = Math.Max(na.Length, nb.Length);
        double levenshtein = max == 0 ? 0 : 1.0 - (double)DistanciaLevenshtein(na, nb) / max;

        // Se castiga levemente para no reportar 100% cuando no es idéntico.
        return Math.Clamp(Math.Max(jaccard, levenshtein) * 0.98, 0, 1);
    }

    private static int DistanciaLevenshtein(string a, string b)
    {
        if (a.Length == 0) return b.Length;
        if (b.Length == 0) return a.Length;

        var anterior = new int[b.Length + 1];
        var actual = new int[b.Length + 1];
        for (int j = 0; j <= b.Length; j++) anterior[j] = j;

        for (int i = 1; i <= a.Length; i++)
        {
            actual[0] = i;
            for (int j = 1; j <= b.Length; j++)
            {
                int costo = a[i - 1] == b[j - 1] ? 0 : 1;
                actual[j] = Math.Min(
                    Math.Min(actual[j - 1] + 1, anterior[j] + 1),
                    anterior[j - 1] + costo);
            }
            (anterior, actual) = (actual, anterior);
        }

        return anterior[b.Length];
    }

    // ------------------------------------------------------------------
    // Importes capturados a mano ("$1,234.56", "1.234,56", "1234")
    // ------------------------------------------------------------------

    public static bool TryParseMonto(string? texto, out decimal monto)
    {
        monto = 0m;
        if (string.IsNullOrWhiteSpace(texto)) return false;

        var sb = new StringBuilder(texto.Length);
        foreach (char c in texto)
            if (char.IsDigit(c) || c == ',' || c == '.' || c == '-') sb.Append(c);

        string limpio = sb.ToString().Replace("-", "");
        if (limpio.Length == 0) return false;

        int ultimaComa = limpio.LastIndexOf(',');
        int ultimoPunto = limpio.LastIndexOf('.');

        if (ultimaComa >= 0 && ultimoPunto >= 0)
        {
            // El separador que aparece más a la derecha es el decimal.
            bool comaDecimal = ultimaComa > ultimoPunto;
            char decimales = comaDecimal ? ',' : '.';
            char miles = comaDecimal ? '.' : ',';
            limpio = limpio.Replace(miles.ToString(), "").Replace(decimales, '.');
        }
        else if (ultimaComa >= 0)
        {
            if (limpio.Count(c => c == ',') > 1)
                limpio = limpio.Replace(",", "");
            else if (EsSeparadorDeMiles(limpio, ultimaComa))
                limpio = limpio.Replace(",", "");
            else
                limpio = limpio.Replace(',', '.');
        }
        else if (ultimoPunto >= 0 && limpio.Count(c => c == '.') > 1)
        {
            limpio = limpio.Replace(".", "");
        }

        if (!decimal.TryParse(limpio, NumberStyles.Any, CultureInfo.InvariantCulture, out monto))
            return false;

        monto = Math.Abs(monto);
        return true;
    }

    private static bool EsSeparadorDeMiles(string texto, int posicion)
    {
        int decimales = texto.Length - posicion - 1;
        if (decimales != 3) return false;
        int enteros = posicion;
        return enteros is >= 1 and <= 3;
    }
}
