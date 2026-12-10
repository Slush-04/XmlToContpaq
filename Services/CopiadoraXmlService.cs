using System.Globalization;
using System.Text;

namespace XmlToContpaqi;

/// <summary>Coincidencia entre el emisor de un CFDI y una cuenta del catálogo.</summary>
public sealed class ProveedorMatch
{
    public string Cuenta { get; init; } = "";
    public string NombreCuenta { get; init; } = "";
    public double Score { get; init; }
    public bool Confiable => Score >= CopiadoraXmlService.UmbralConfianza;
}

/// <summary>Cómo se agrupan los movimientos al generar desde facturas.</summary>
public enum ModoGeneracion
{
    /// <summary>Un asiento (póliza) por cada factura.</summary>
    PorFactura,

    /// <summary>Un solo asiento con todos los movimientos de las facturas.</summary>
    UnaSola,

    /// <summary>Una póliza por proveedor (agrupa sus facturas).</summary>
    PorProveedor
}

/// <summary>Detalle de un CFDI procesado por la copiadora.</summary>
public sealed class DetalleProvision
{
    public CfdiInfo Cfdi { get; init; } = null!;
    public string CuentaProveedor { get; init; } = "";
    public string NombreCuentaProveedor { get; init; } = "";
    public double Score { get; init; }
    public bool Confiable { get; init; }

    /// <summary>True cuando no hubo cuenta de proveedor y se usó la cuenta de cuadre.</summary>
    public bool UsoCuadre { get; init; }
}

/// <summary>Resultado de generar movimientos desde XML.</summary>
public sealed class ResultadoCopiadora
{
    public List<AsientoManual> Asientos { get; } = new();
    public List<DetalleProvision> Detalles { get; } = new();
    public List<string> Advertencias { get; } = new();
    public int Omitidos { get; set; }
    public int SinCuenta { get; set; }

    /// <summary>Facturas a las que se les asignó la cuenta de cuadre (para resaltarlas).</summary>
    public int ConCuadre { get; set; }

    /// <summary>Cuenta de cuadre usada, si alguna.</summary>
    public string CuentaCuadre { get; set; } = "";
}

/// <summary>
/// Lógica de la copiadora: lee CFDI, detecta al proveedor por similitud de nombre
/// y arma asientos de provisión con la estructura cargo gasto + cargo IVA + abono proveedor.
/// </summary>
public static class CopiadoraXmlService
{
    public const double UmbralConfianza = 0.60;

    /// <summary>Lee todos los XML de una carpeta (recursivo por omisión) sin duplicar UUID.</summary>
    public static List<CfdiInfo> CargarXmls(string carpeta, bool recursivo = true)
    {
        var lista = new List<CfdiInfo>();
        if (!Directory.Exists(carpeta)) return lista;

        var uuids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var opcion = recursivo ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly;
        foreach (string archivo in Directory.GetFiles(carpeta, "*.xml", opcion))
        {
            try
            {
                var info = AppService.LeerCfdi(archivo);
                if (info == null) continue;
                if (!string.IsNullOrWhiteSpace(info.Uuid) && !uuids.Add(info.Uuid)) continue;
                lista.Add(info);
            }
            catch
            {
                // Un XML dañado no debe detener la carga completa.
            }
        }

        return lista
            .OrderBy(x => x.Fecha ?? DateTime.MinValue)
            .ThenBy(x => x.SerieFolio, StringComparer.OrdinalIgnoreCase)
            .ToList();
    }

    /// <summary>Normaliza un nombre para comparar: mayúsculas, sin acentos ni palabras societarias.</summary>
    public static string NormalizarNombre(string? nombre)
    {
        if (string.IsNullOrWhiteSpace(nombre)) return "";

        string descompuesto = nombre.Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(descompuesto.Length);
        foreach (char c in descompuesto)
        {
            if (CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark)
                sb.Append(c);
        }

        string limpio = sb.ToString().Normalize(NormalizationForm.FormC).ToUpperInvariant();
        var tokens = new List<string>();
        foreach (string raw in limpio.Split(new[] { ' ', ',', '.', ';', ':', '-', '_', '/', '\\', '(', ')', '"', '\'' },
                     StringSplitOptions.RemoveEmptyEntries))
        {
            string t = raw.Trim();
            if (t.Length <= 1) continue;
            if (EsPalabraSocietaria(t)) continue;
            tokens.Add(t);
        }

        return string.Join(" ", tokens);
    }

    private static readonly HashSet<string> Societarias = new(StringComparer.OrdinalIgnoreCase)
    {
        "SA", "S", "A", "DE", "C", "V", "RL", "CV", "SAB", "SC", "SAPI", "SOFOM", "ENR",
        "CORP", "CORPORATION", "COMPANY", "COMPANIA", "MEXICO", "MEXICANA", "MEXICANO",
        "GRUPO", "THE", "AND", "Y", "E", "DEL", "LA", "EL", "LOS", "LAS", "PARA", "TODO",
        "SOCIEDAD", "ANONIMA", "CAPITAL", "VARIABLE", "PROMEDIO"
    };

    private static bool EsPalabraSocietaria(string token) => Societarias.Contains(token);

    /// <summary>Similitud 0..1 entre dos nombres, tolerante a orden de palabras y errores de captura.</summary>
    public static double Similitud(string? a, string? b)
    {
        string na = NormalizarNombre(a), nb = NormalizarNombre(b);
        if (na.Length == 0 || nb.Length == 0) return 0;
        if (string.Equals(na, nb, StringComparison.Ordinal)) return 1;

        string[] ta = na.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        string[] tb = nb.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        var sa = new HashSet<string>(ta, StringComparer.OrdinalIgnoreCase);
        var sb = new HashSet<string>(tb, StringComparer.OrdinalIgnoreCase);
        int inter = sa.Intersect(sb, StringComparer.OrdinalIgnoreCase).Count();
        int union = sa.Union(sb, StringComparer.OrdinalIgnoreCase).Count();
        double jaccard = union == 0 ? 0 : (double)inter / union;

        double contencion = 0;
        if (na.Contains(nb, StringComparison.Ordinal) || nb.Contains(na, StringComparison.Ordinal))
        {
            double corta = Math.Min(na.Length, nb.Length);
            double larga = Math.Max(na.Length, nb.Length);
            contencion = 0.80 + 0.15 * (corta / larga);
        }

        // Todos los tokens del nombre corto están dentro del largo.
        var cortos = ta.Length <= tb.Length ? ta : tb;
        var largos = ta.Length <= tb.Length ? tb : ta;
        var setLargo = new HashSet<string>(largos, StringComparer.OrdinalIgnoreCase);
        if (cortos.Length > 0 && cortos.All(setLargo.Contains))
            contencion = Math.Max(contencion, 0.85 + 0.10 * ((double)cortos.Length / largos.Length));

        double lev = 1.0 - (double)Levenshtein(na, nb) / Math.Max(na.Length, nb.Length);
        return Math.Clamp(Math.Max(lev, Math.Max(jaccard, contencion)), 0, 1);
    }

    private static int Levenshtein(string a, string b)
    {
        if (a.Length == 0) return b.Length;
        if (b.Length == 0) return a.Length;

        var prev = new int[b.Length + 1];
        var curr = new int[b.Length + 1];
        for (int j = 0; j <= b.Length; j++) prev[j] = j;

        for (int i = 1; i <= a.Length; i++)
        {
            curr[0] = i;
            for (int j = 1; j <= b.Length; j++)
            {
                int costo = a[i - 1] == b[j - 1] ? 0 : 1;
                curr[j] = Math.Min(Math.Min(curr[j - 1] + 1, prev[j] + 1), prev[j - 1] + costo);
            }
            (prev, curr) = (curr, prev);
        }
        return prev[b.Length];
    }

    /// <summary>
    /// Busca la cuenta de proveedor más parecida al nombre del emisor. Prioriza las
    /// subcuentas de PROVEEDORES (2101...) y descarta los nodos de agrupación por letra.
    /// </summary>
    public static ProveedorMatch? BuscarCuentaProveedor(
        string? nombreEmisor, IReadOnlyList<CuentaCatalogo> catalogo, double umbral = UmbralConfianza)
    {
        var candidatos = CuentasProveedor(catalogo);
        ProveedorMatch? mejor = null;

        foreach (var c in candidatos)
        {
            double score = Similitud(nombreEmisor, c.Nombre);
            if (mejor == null || score > mejor.Score)
                mejor = new ProveedorMatch { Cuenta = c.Codigo, NombreCuenta = c.Nombre, Score = score };
        }

        return mejor != null && mejor.Score >= umbral ? mejor : null;
    }

    /// <summary>Devuelve las mejores coincidencias para mostrar alternativas en la interfaz.</summary>
    public static List<ProveedorMatch> BuscarCuentasProveedor(
        string? nombreEmisor, IReadOnlyList<CuentaCatalogo> catalogo, int maximo = 5)
    {
        return CuentasProveedor(catalogo)
            .Select(c => new ProveedorMatch
            {
                Cuenta = c.Codigo,
                NombreCuenta = c.Nombre,
                Score = Similitud(nombreEmisor, c.Nombre)
            })
            .OrderByDescending(x => x.Score)
            .ThenBy(x => x.Cuenta, StringComparer.OrdinalIgnoreCase)
            .Take(maximo)
            .ToList();
    }

    private static IEnumerable<CuentaCatalogo> CuentasProveedor(IReadOnlyList<CuentaCatalogo> catalogo)
    {
        bool HayProveedores = catalogo.Any(c => c.Codigo.StartsWith("2101", StringComparison.OrdinalIgnoreCase));
        string prefijo = HayProveedores ? "2101" : "2";

        return catalogo.Where(c =>
            !string.IsNullOrWhiteSpace(c.Codigo) &&
            !string.IsNullOrWhiteSpace(c.Nombre) &&
            c.Codigo.StartsWith(prefijo, StringComparison.OrdinalIgnoreCase) &&
            c.Nivel >= 3 &&
            c.Nombre.Trim().Length > 2 &&
            !EsGrupoDeLetra(c.Nombre));
    }

    private static bool EsGrupoDeLetra(string nombre)
    {
        string n = nombre.Trim();
        return n.Length == 1 || (n.Length <= 2 && n.All(char.IsLetter));
    }

    /// <summary>
    /// Genera movimientos a partir de facturas usando la plantilla. La agrupación depende de
    /// <paramref name="modo"/>: una póliza por factura, una sola con todo, o una por proveedor.
    /// Si una factura no tiene cuenta de proveedor, se abona a la <paramref name="cuentaCuadre"/>
    /// y se marca para revisión, para que la póliza cargue igual en CONTPAQi.
    /// </summary>
    public static ResultadoCopiadora GenerarAsientos(
        PlantillaAsiento plantilla,
        IReadOnlyList<CfdiInfo> cfdis,
        IReadOnlyList<CuentaCatalogo> catalogo,
        int folioInicial,
        ModoGeneracion modo = ModoGeneracion.PorFactura,
        string? cuentaCuadre = null,
        double umbral = UmbralConfianza,
        bool incluirPagos = false,
        bool incluirEgresos = false,
        IReadOnlyDictionary<string, string>? cuentasProveedor = null,
        string modoReferencia = PreferenciasContabilizador.ReferenciaFolioXml,
        string prefijoReferencia = "",
        string modoConcepto = PreferenciasContabilizador.ConceptoProveedorFolio,
        string prefijoConcepto = "")
    {
        var resultado = new ResultadoCopiadora();
        int folio = Math.Max(1, folioInicial);

        if (string.IsNullOrWhiteSpace(plantilla.CuentaCargo))
        {
            resultado.Advertencias.Add("La plantilla no tiene cuenta de cargo (gasto). No se generó ningún asiento.");
            return resultado;
        }

        string cuadre = PrimeroNoVacio(cuentaCuadre, plantilla.CuentaCuadre, plantilla.CuentaAbono);
        resultado.CuentaCuadre = cuadre;

        // 1) Armar los movimientos de cada factura por separado.
        var facturas = new List<FacturaMovimientos>();
        foreach (var info in cfdis.OrderBy(x => x.Fecha ?? DateTime.MinValue)
                                  .ThenBy(x => x.SerieFolio, StringComparer.OrdinalIgnoreCase))
        {
            string tipo = (info.TipoComprobante ?? "").Trim().ToUpperInvariant();
            if (tipo == "P" && !incluirPagos) { resultado.Omitidos++; continue; }
            if (tipo == "E" && !incluirEgresos) { resultado.Omitidos++; continue; }
            if (tipo != "I" && tipo != "E") { resultado.Omitidos++; continue; }

            decimal total = Math.Round(info.Total, 2);
            if (total <= 0) { resultado.Omitidos++; continue; }

            decimal iva = Math.Round(info.Iva, 2);
            bool usarIva = iva > 0 && !string.IsNullOrWhiteSpace(plantilla.CuentaIva) && iva < total;
            if (!usarIva) iva = 0;
            decimal gasto = Math.Round(total - iva, 2);

            string cuentaProveedor = "";
            string nombreCuenta = "";
            double score = 0;

            if (plantilla.DetectarProveedor)
            {
                var match = BuscarCuentaProveedor(info.NombreEmisor, catalogo, umbral);
                if (match != null)
                {
                    cuentaProveedor = match.Cuenta;
                    nombreCuenta = match.NombreCuenta;
                    score = match.Score;
                }
            }

            // La cuenta capturada o corregida en el visor tiene prioridad sobre la detección.
            if (cuentasProveedor != null)
            {
                string clave = !string.IsNullOrWhiteSpace(info.Uuid) ? info.Uuid : info.SerieFolio;
                if (cuentasProveedor.TryGetValue(clave, out var manual) && !string.IsNullOrWhiteSpace(manual))
                {
                    cuentaProveedor = manual.Trim();
                    nombreCuenta = catalogo.FirstOrDefault(c =>
                        c.Codigo.Equals(cuentaProveedor, StringComparison.OrdinalIgnoreCase))?.Nombre ?? "";
                    score = 1;
                }
            }

            // Cuando la plantilla usa una cuenta fija (sin detección) se toma la del abono.
            if (cuentaProveedor.Length == 0 && !plantilla.DetectarProveedor)
            {
                cuentaProveedor = (plantilla.CuentaAbono ?? "").Trim();
                score = cuentaProveedor.Length > 0 ? 1 : 0;
            }

            // Sin cuenta de proveedor se abona a la cuenta de cuadre (se resalta para revisión).
            bool usoCuadre = false;
            if (cuentaProveedor.Length == 0)
            {
                if (cuadre.Length == 0)
                {
                    resultado.Advertencias.Add(
                        $"{info.SerieFolio}: \"{info.NombreEmisor}\" no tiene cuenta de proveedor ni cuenta de cuadre configurada; no se generó.");
                    resultado.SinCuenta++;
                    continue;
                }

                cuentaProveedor = cuadre;
                nombreCuenta = catalogo.FirstOrDefault(c =>
                    c.Codigo.Equals(cuadre, StringComparison.OrdinalIgnoreCase))?.Nombre ?? "";
                usoCuadre = true;
                resultado.ConCuadre++;
                resultado.Advertencias.Add(
                    $"{info.SerieFolio}: \"{info.NombreEmisor}\" no tiene cuenta de proveedor; se abonó a la cuenta de cuadre {cuadre}.");
            }

            bool confiable = !usoCuadre && score >= umbral;

            string conceptoActual = $"PROVISION {info.SerieFolio} {info.NombreEmisor}".Trim();
            string descripcionXml = (info.Descripcion ?? "").Trim();
            string concepto = modoConcepto switch
            {
                PreferenciasContabilizador.ConceptoXml =>
                    string.IsNullOrWhiteSpace(descripcionXml) ? conceptoActual : descripcionXml,
                PreferenciasContabilizador.ConceptoPrefijoXml =>
                    UnirTexto(prefijoConcepto, string.IsNullOrWhiteSpace(descripcionXml) ? conceptoActual : descripcionXml),
                PreferenciasContabilizador.ConceptoManual => "",
                _ => conceptoActual
            };
            if (concepto.Length > 100) concepto = concepto[..100];

            string folioXml = !string.IsNullOrWhiteSpace(info.Folio)
                ? info.Folio.Trim()
                : string.IsNullOrWhiteSpace(info.SerieFolio) ? info.Uuid : info.SerieFolio;
            string referencia = modoReferencia switch
            {
                PreferenciasContabilizador.ReferenciaPrefijoFolio => ReferenciaConPrefijo(prefijoReferencia, folioXml),
                PreferenciasContabilizador.ReferenciaManual => "",
                _ => Limitar(folioXml, 10)
            };

            var mov = new FacturaMovimientos
            {
                Cfdi = info,
                CuentaProveedor = cuentaProveedor,
                NombreCuentaProveedor = nombreCuenta,
                UsoCuadre = usoCuadre,
                Concepto = concepto,
                Referencia = referencia
            };

            mov.Lineas.Add(new AsientoLinea { Cuenta = plantilla.CuentaCargo, Concepto = concepto, Referencia = referencia, Cargo = gasto });
            if (usarIva)
                mov.Lineas.Add(new AsientoLinea { Cuenta = plantilla.CuentaIva, Concepto = concepto, Referencia = referencia, Cargo = iva });
            mov.Lineas.Add(new AsientoLinea { Cuenta = cuentaProveedor, Concepto = concepto, Referencia = referencia, Abono = total });

            facturas.Add(mov);
            resultado.Detalles.Add(new DetalleProvision
            {
                Cfdi = info,
                CuentaProveedor = cuentaProveedor,
                NombreCuentaProveedor = nombreCuenta,
                Score = score,
                Confiable = confiable,
                UsoCuadre = usoCuadre
            });
        }

        if (facturas.Count == 0) return resultado;

        // 2) Agrupar según el modo elegido.
        List<List<FacturaMovimientos>> grupos = modo switch
        {
            ModoGeneracion.PorProveedor => facturas
                .GroupBy(f => f.CuentaProveedor, StringComparer.OrdinalIgnoreCase)
                .Select(g => g.ToList())
                .ToList(),
            ModoGeneracion.UnaSola => new List<List<FacturaMovimientos>> { facturas },
            _ => facturas.Select(f => new List<FacturaMovimientos> { f }).ToList()
        };

        foreach (var grupo in grupos)
            resultado.Asientos.Add(ConstruirAsiento(grupo, plantilla, folio++));

        return resultado;
    }

    private static AsientoManual ConstruirAsiento(List<FacturaMovimientos> grupo, PlantillaAsiento plantilla, int folio)
    {
        DateTime? fecha = grupo.Min(f => f.Cfdi.Fecha);

        string concepto;
        if (grupo.Count == 1)
        {
            concepto = grupo[0].Concepto;
        }
        else
        {
            bool todoCuadre = grupo.All(f => f.UsoCuadre);
            string nombre = todoCuadre
                ? "POR CLASIFICAR"
                : grupo[0].NombreCuentaProveedor.ToUpperInvariant();
            string etiqueta = nombre.Length > 0 ? nombre : $"{grupo.Count} facturas";
            concepto = $"PROVISION {etiqueta}".Trim();
        }
        if (concepto.Length > 100) concepto = concepto[..100];

        var asiento = new AsientoManual
        {
            Folio = folio.ToString(CultureInfo.InvariantCulture),
            Fecha = fecha?.ToString("dd/MM/yyyy") ?? DateTime.Today.ToString("dd/MM/yyyy"),
            Periodo = PeriodoUtil.DeFecha(fecha),
            TipoPol = plantilla.TipoPol,
            Concepto = concepto,
            UuidsXml = grupo.Select(f => f.Cfdi.Uuid.Trim())
                .Where(uuid => uuid.Length > 0)
                .Distinct(StringComparer.OrdinalIgnoreCase).ToList()
        };

        int orden = 0;
        foreach (var l in AgregarPorCuenta(grupo.SelectMany(f => f.Lineas)))
        {
            l.Orden = orden++;
            asiento.Lineas.Add(l);
        }
        return asiento;
    }

    /// <summary>Suma cargo/abono de las líneas que comparten cuenta, conservando el orden de aparición.</summary>
    private static List<AsientoLinea> AgregarPorCuenta(IEnumerable<AsientoLinea> lineas)
    {
        var orden = new List<string>();
        var mapa = new Dictionary<string, AsientoLinea>(StringComparer.OrdinalIgnoreCase);

        foreach (var l in lineas)
        {
            string cta = l.Cuenta ?? "";
            if (!mapa.TryGetValue(cta, out var acc))
            {
                acc = new AsientoLinea { Cuenta = cta, Concepto = l.Concepto, Referencia = l.Referencia };
                mapa[cta] = acc;
                orden.Add(cta);
            }
            acc.Cargo += l.Cargo;
            acc.Abono += l.Abono;
        }

        return orden.Select(c => mapa[c]).ToList();
    }

    private static string PrimeroNoVacio(params string?[] valores) =>
        valores.FirstOrDefault(v => !string.IsNullOrWhiteSpace(v))?.Trim() ?? "";

    private static string UnirTexto(string? prefijo, string? texto)
    {
        string a = (prefijo ?? "").Trim();
        string b = (texto ?? "").Trim();
        if (a.Length == 0) return b;
        if (b.Length == 0) return a;
        return $"{a} {b}";
    }

    private static string ReferenciaConPrefijo(string? prefijo, string folio)
    {
        const int maximo = 10;
        string p = (prefijo ?? "").Trim();
        string f = Limitar(folio, maximo);
        if (p.Length == 0) return f;
        if (f.Length >= maximo) return f;

        int espacioDisponible = Math.Max(0, maximo - f.Length - 1);
        p = Limitar(p, espacioDisponible);
        return UnirTexto(p, f);
    }

    private static string Limitar(string? texto, int maximo)
    {
        string valor = (texto ?? "").Trim();
        return valor.Length > maximo ? valor[..maximo] : valor;
    }

    /// <summary>Movimientos de una factura, antes de agrupar.</summary>
    private sealed class FacturaMovimientos
    {
        public CfdiInfo Cfdi { get; init; } = null!;
        public string CuentaProveedor { get; init; } = "";
        public string NombreCuentaProveedor { get; init; } = "";
        public bool UsoCuadre { get; init; }
        public string Concepto { get; init; } = "";
        public string Referencia { get; init; } = "";
        public List<AsientoLinea> Lineas { get; } = new();
    }

    /// <summary>Siguiente folio libre a partir de los asientos ya guardados.</summary>
    public static int SiguienteFolio(IEnumerable<AsientoManual> asientos)
    {
        int max = 0;
        foreach (var a in asientos)
            if (int.TryParse((a.Folio ?? "").Trim(), out int f) && f > max) max = f;
        return max + 1;
    }

    /// <summary>
    /// Sugiere la subcuenta de proveedor donde debe quedar un emisor nuevo:
    /// usa el grupo de su primera letra (A=01 … Z=26) y el siguiente consecutivo libre.
    /// </summary>
    public static (string Padre, string Codigo) SugerirCodigoProveedor(
        string? nombreEmisor, IReadOnlyList<CuentaCatalogo> catalogo)
    {
        string normal = NormalizarNombre(nombreEmisor);
        char letra = normal.Length > 0 ? normal[0] : 'X';
        int indice = letra >= 'A' && letra <= 'Z' ? letra - 'A' + 1 : 24;

        // Los grupos del catálogo se numeran 210100 + letra + ceros: C → 21010030000,
        // J (10) → 21010100000, T (20) → 21010200000.
        string padre = ("210100" + indice.ToString(CultureInfo.InvariantCulture)).PadRight(11, '0');

        if (!catalogo.Any(c => c.Codigo.Equals(padre, StringComparison.OrdinalIgnoreCase)))
            padre = "21010000000";

        long max = 0;
        foreach (var c in catalogo.Where(c => c.Padre.Equals(padre, StringComparison.OrdinalIgnoreCase)))
            if (long.TryParse(c.Codigo, out long n) && n > max) max = n;

        if (max == 0 && long.TryParse(padre, out long p)) max = p;
        string codigo = (max + 1).ToString(CultureInfo.InvariantCulture);
        return (padre, codigo);
    }
}
