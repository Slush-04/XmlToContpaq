using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace XmlToContpaqi;

public sealed record ResultadoEscaneo(Dictionary<string, CfdiInfo> Indice, List<string> Errores);

public sealed record ErrorValidacion(int Fila, string Mensaje)
{
    public override string ToString() => $"Fila {Fila}: {Mensaje}";
}

public sealed record ResultadoGeneracion(int PolizasGeneradas, string RutaSalida);

public static class AppPaths
{
    public static string BaseDir => SesionCliente.HayCliente ? SesionCliente.CarpetaDatos : AppDomain.CurrentDomain.BaseDirectory;
    public static string ArchivoPolizasCsv => Path.Combine(BaseDir, "polizas.csv");
    public static string ArchivoCuentasCsv => Path.Combine(BaseDir, "cuentas.csv");
    public static string ArchivoReglasCsv => Path.Combine(BaseDir, "reglas.csv");
    public static string ArchivoTxtSalida => Path.Combine(BaseDir, "polizas_importar.txt");

    private static string? _carpetaXml;

    public static string? CarpetaPersonalizada { get; set; }

    public static string CarpetaXml => _carpetaXml ??= ResolverCarpetaXml();

    public static void ResetCarpetaXml() => _carpetaXml = null;

    public static void EstablecerCarpeta(string ruta)
    {
        CarpetaPersonalizada = ruta;
        _carpetaXml = null;
    }

    public static string ResolverCarpetaXml()
    {
        if (!string.IsNullOrWhiteSpace(CarpetaPersonalizada) && Directory.Exists(CarpetaPersonalizada))
            return CarpetaPersonalizada;

        string directa = Path.Combine(BaseDir, "XMLs");
        if (Directory.Exists(directa) && Directory.GetFiles(directa, "*.xml", SearchOption.AllDirectories).Length > 0) return directa;

        DirectoryInfo? dir = new DirectoryInfo(BaseDir);
        for (int i = 0; i < 6 && dir != null; i++, dir = dir.Parent)
        {
            string cand = Path.Combine(dir.FullName, "XMLs");
            if (Directory.Exists(cand) && Directory.GetFiles(cand, "*.xml", SearchOption.AllDirectories).Length > 0) return cand;
        }
        return directa;
    }
}

public static class AppService
{
    public const string NsCfdi = "http://www.sat.gob.mx/cfd/4";
    public const string NsCfdi33 = "http://www.sat.gob.mx/cfd/3";
    public const string NsTimbre = "http://www.sat.gob.mx/TimbreFiscalDigital";

    public const string CtaBancoDefault = "102-0001";
    public const string CtaIvaTrasladadoDefault = "204-0001";
    public const string CtaIngresoDefault = "400-0001";
    public const string CtaGastoDefault = "500-0001";
    public const string CtaIvaAcreditableDefault = "115-0001";
    public const string CtaProveedorDefault = "200-0001";

    public static bool TryParseFecha(string texto, out DateTime fecha) =>
        DateTime.TryParseExact((texto ?? "").Trim(), "dd/MM/yyyy", CultureInfo.InvariantCulture,
            DateTimeStyles.None, out fecha);

    public static ResultadoEscaneo EscanearXmls(string carpetaXml, bool recursivo = false)
    {
        var indice = new Dictionary<string, CfdiInfo>(StringComparer.OrdinalIgnoreCase);
        var errores = new List<string>();

        if (!Directory.Exists(carpetaXml))
        {
            errores.Add($"No existe la carpeta: {carpetaXml}");
            return new ResultadoEscaneo(indice, errores);
        }

        var uuidsVistos = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var opcion = recursivo ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly;

        foreach (string archivo in Directory.GetFiles(carpetaXml, "*.xml", opcion))
        {
            try
            {
                CfdiInfo? info = LeerCfdi(archivo);
                if (info == null) continue;

                // Un mismo XML copiado dos veces no debe duplicar resultados en el buscador.
                if (!string.IsNullOrWhiteSpace(info.Uuid) && !uuidsVistos.Add(info.Uuid)) continue;

                // La clave del índice sigue siendo Serie-Folio. Si dos XML comparten serie/folio,
                // se desambigua con el UUID para no perder documentos en la búsqueda.
                string clave = info.SerieFolio;
                if (indice.ContainsKey(clave))
                    clave = $"{clave}#{info.Uuid[..Math.Min(8, info.Uuid.Length)]}";
                if (indice.ContainsKey(clave)) continue;

                indice[clave] = info;
            }
            catch (Exception ex)
            {
                errores.Add($"{Path.GetFileName(archivo)}: {ex.Message}");
            }
        }

        return new ResultadoEscaneo(indice, errores);
    }

    /// <summary>
    /// Lee un CFDI 4.0 (o 3.3) y devuelve sus datos. Se usa tanto en el escaneo general
    /// como en la copiadora de XML para no duplicar la lectura.
    /// </summary>
    public static CfdiInfo? LeerCfdi(string archivo)
    {
        XDocument doc = XDocument.Load(archivo);
        return LeerCfdi(doc, archivo);
    }

    /// <summary>Lee un CFDI que ya está en memoria (por ejemplo, descargado del ADD).</summary>
    public static CfdiInfo? LeerCfdiTexto(string xml, string rutaVirtual = "")
    {
        XDocument doc = XDocument.Parse(xml);
        return LeerCfdi(doc, rutaVirtual);
    }

    private static CfdiInfo? LeerCfdi(XDocument doc, string archivo)
    {
        XElement comp = doc.Root ?? throw new InvalidOperationException("XML sin nodo raíz");

        XNamespace cfdi;
        string nsRaiz = comp.Name.NamespaceName;
        if (nsRaiz.EndsWith("/cfd/4", StringComparison.OrdinalIgnoreCase)) cfdi = NsCfdi;
        else if (nsRaiz.EndsWith("/cfd/3", StringComparison.OrdinalIgnoreCase)) cfdi = NsCfdi33;
        else if (comp.Element(XName.Get("Emisor", NsCfdi)) != null) cfdi = NsCfdi;
        else if (comp.Element(XName.Get("Emisor", NsCfdi33)) != null) cfdi = NsCfdi33;
        else cfdi = comp.Name.Namespace;

        XNamespace tfd = NsTimbre;
        string serie = comp.Attribute("Serie")?.Value ?? "";
        string folio = comp.Attribute("Folio")?.Value ?? "";
        string key = $"{serie}-{folio}";

        var emisor = comp.Element(cfdi + "Emisor");
        var receptor = comp.Element(cfdi + "Receptor");
        var conceptosList = new List<CfdiConcepto>();
        var nodosConceptos = comp.Element(cfdi + "Conceptos")?.Elements(cfdi + "Concepto") ?? Enumerable.Empty<XElement>();
        foreach (var cNode in nodosConceptos)
        {
            string d = cNode.Attribute("Descripcion")?.Value ?? "";
            decimal.TryParse((cNode.Attribute("Importe")?.Value ?? "0").Replace(",", ""), NumberStyles.Any, CultureInfo.InvariantCulture, out var imp);
            decimal.TryParse((cNode.Attribute("ValorUnitario")?.Value ?? "0").Replace(",", ""), NumberStyles.Any, CultureInfo.InvariantCulture, out var vu);
            decimal.TryParse((cNode.Attribute("Cantidad")?.Value ?? "1").Replace(",", ""), NumberStyles.Any, CultureInfo.InvariantCulture, out var cant);
            decimal.TryParse((cNode.Attribute("Descuento")?.Value ?? "0").Replace(",", ""), NumberStyles.Any, CultureInfo.InvariantCulture, out var descVal);

            conceptosList.Add(new CfdiConcepto
            {
                ClaveProdServ = cNode.Attribute("ClaveProdServ")?.Value ?? "",
                ClaveUnidad = cNode.Attribute("ClaveUnidad")?.Value ?? "",
                Cantidad = cant,
                Descripcion = d,
                ValorUnitario = vu,
                Importe = imp,
                Descuento = descVal
            });
        }

        string descripcion = conceptosList.Count > 0 ? conceptosList[0].Descripcion : "";
        string uuid = comp.Element(cfdi + "Complemento")?
            .Element(tfd + "TimbreFiscalDigital")?.Attribute("UUID")?.Value ?? "";

        DateTime? fecha = DateTime.TryParse(comp.Attribute("Fecha")?.Value ?? "",
            CultureInfo.InvariantCulture, DateTimeStyles.None, out var f) ? f : null;
        var nodoPago = comp.Descendants().FirstOrDefault(e => e.Name.LocalName == "Pago" &&
            e.Name.NamespaceName.Contains("Pagos", StringComparison.OrdinalIgnoreCase));
        DateTime? fechaPago = DateTime.TryParse(nodoPago?.Attribute("FechaPago")?.Value ?? "",
            CultureInfo.InvariantCulture, DateTimeStyles.None, out var fp) ? fp : null;

        string impTrasladados = comp.Element(cfdi + "Impuestos")
            ?.Attribute("TotalImpuestosTrasladados")?.Value ?? "";

        return new CfdiInfo
        {
            SerieFolio = key,
            Serie = serie,
            Folio = folio,
            RutaXml = archivo,
            Uuid = uuid,
            TotalTexto = comp.Attribute("Total")?.Value ?? "0",
            SubTotalTexto = comp.Attribute("SubTotal")?.Value ?? "0",
            ImpuestosTrasladados = impTrasladados,
            Receptor = receptor?.Attribute("Nombre")?.Value ?? "",
            RfcEmisor = emisor?.Attribute("Rfc")?.Value ?? "",
            NombreEmisor = emisor?.Attribute("Nombre")?.Value ?? "",
            RfcReceptor = receptor?.Attribute("Rfc")?.Value ?? "",
            NombreReceptor = receptor?.Attribute("Nombre")?.Value ?? "",
            TipoComprobante = comp.Attribute("TipoDeComprobante")?.Value ?? "",
            Moneda = comp.Attribute("Moneda")?.Value ?? "",
            MetodoPago = comp.Attribute("MetodoPago")?.Value ?? "",
            FormaPago = comp.Attribute("FormaPago")?.Value ?? nodoPago?.Attribute("FormaDePagoP")?.Value ?? "",
            Fecha = fecha,
            FechaPago = fechaPago,
            Descripcion = descripcion,
            Conceptos = conceptosList
        };
    }

    public static List<CuentaConfig> CargarCuentas(string ruta)
    {
        var lista = new List<CuentaConfig>();
        if (!File.Exists(ruta)) return lista;

        foreach (string linea in File.ReadAllLines(ruta).Skip(1))
        {
            if (string.IsNullOrWhiteSpace(linea)) continue;
            string[] p = CsvUtil.SplitLine(linea);
            if (p.Length >= 7)
                lista.Add(new CuentaConfig
                {
                    Rfc = p[0].Trim(),
                    Banco = p[1].Trim(),
                    Ingreso = p[2].Trim(),
                    IVATrasladado = p[3].Trim(),
                    Gasto = p[4].Trim(),
                    IVAAcreditable = p[5].Trim(),
                    Proveedor = p[6].Trim()
                });
            else if (p.Length >= 4)
                lista.Add(new CuentaConfig
                {
                    Rfc = p[0].Trim(),
                    Gasto = p[1].Trim(),
                    IVAAcreditable = p[2].Trim(),
                    Proveedor = p[3].Trim()
                });
        }
        return lista;
    }

    public static void GuardarCuentas(string ruta, IEnumerable<CuentaConfig> items)
    {
        var lineas = new List<string> { "RFC;Banco;Ingreso;IVATrasladado;Gasto;IVAAcreditable;Proveedor" };
        lineas.AddRange(items.Select(c => CsvUtil.UnirPuntosYComa(
            new[] { c.Rfc, c.Banco, c.Ingreso, c.IVATrasladado, c.Gasto, c.IVAAcreditable, c.Proveedor })));
        File.WriteAllLines(ruta, lineas);
    }

    public static List<ReglaConfig> CargarReglas(string ruta)
    {
        var lista = new List<ReglaConfig>();
        if (!File.Exists(ruta)) return lista;

        foreach (string linea in File.ReadAllLines(ruta).Skip(1))
        {
            if (string.IsNullOrWhiteSpace(linea)) continue;
            string[] p = CsvUtil.SplitLine(linea);
            if (p.Length >= 3)
                lista.Add(new ReglaConfig
                {
                    PalabrasClave = p[0].Trim(),
                    Cuenta = p[1].Trim(),
                    Nombre = p[2].Trim(),
                    ConceptoPoliza = p.Length >= 4 ? p[3].Trim() : ""
                });
            else if (p.Length == 2)
                lista.Add(new ReglaConfig { PalabrasClave = p[0].Trim(), Cuenta = p[1].Trim(), Nombre = "", ConceptoPoliza = "" });
        }
        return lista;
    }

    public static void GuardarReglas(string ruta, IEnumerable<ReglaConfig> items)
    {
        var lineas = new List<string> { "PalabrasClave;Cuenta;NombreCuenta;ConceptoPoliza" };
        lineas.AddRange(items.Select(r => CsvUtil.UnirPuntosYComa(new[] { r.PalabrasClave, r.Cuenta, r.Nombre, r.ConceptoPoliza })));
        File.WriteAllLines(ruta, lineas);
    }

    public static List<PolizaRow> CargarPolizas(string ruta)
    {
        var lista = new List<PolizaRow>();
        if (!File.Exists(ruta)) return lista;

        foreach (string linea in File.ReadAllLines(ruta).Skip(1))
        {
            if (string.IsNullOrWhiteSpace(linea)) continue;
            string[] p = CsvUtil.SplitLine(linea);
            if (p.Length < 5) continue;
            lista.Add(new PolizaRow
            {
                SerieFolio = p[0].Trim(),
                FechaOperacion = p[1].Trim(),
                FolioPol = p[2].Trim(),
                Diario = p[3].Trim(),
                TipoPol = int.TryParse(p[4].Trim(), out int t) ? t : 0,
                ConceptoPol = p.Length >= 6 ? p[5].Trim() : "",
                ConceptoMov = p.Length >= 7 ? p[6].Trim() : ""
            });
        }
        return lista;
    }

    public static void GuardarPolizas(string ruta, IEnumerable<PolizaRow> filas)
    {
        var lineas = new List<string> { "SerieFolio,FechaOperacion,FolioPol,Diario,TipoPol,ConceptoPol,ConceptoMov" };
        lineas.AddRange(filas.Select(f => CsvUtil.UnirComas(new[]
        {
            f.SerieFolio, f.FechaOperacion, f.FolioPol, f.Diario, f.TipoPol.ToString(), f.ConceptoPol, f.ConceptoMov
        })));
        File.WriteAllLines(ruta, lineas);
    }

    /// <summary>
    /// Normaliza un texto quitando acentos/diacríticos para comparación insensible.
    /// Ej: "INTEGRACIÓN" → "INTEGRACION", "PRÁCTICA" → "PRACTICA".
    /// </summary>
    public static string NormalizarTexto(string texto)
    {
        if (string.IsNullOrEmpty(texto)) return "";
        string normalizado = texto.Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(normalizado.Length);
        foreach (char c in normalizado)
        {
            if (CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark)
                sb.Append(c);
        }
        return sb.ToString().Normalize(NormalizationForm.FormC).ToUpperInvariant();
    }

    /// <summary>
    /// Verifica si un texto normalizado contiene una palabra clave respetando límites de palabra (Word Boundaries).
    /// Evita falsos positivos como que "NO" coincida dentro de "NORMAL", "INNOVACIÓN", etc.
    /// Soporta tanto palabras individuales como frases compuestas ("NO ASOCIADO").
    /// </summary>
    public static bool ContienePalabraClave(string textoNormalizado, string kwNormalizada)
    {
        if (string.IsNullOrWhiteSpace(textoNormalizado) || string.IsNullOrWhiteSpace(kwNormalizada))
            return false;

        string prefix = char.IsLetterOrDigit(kwNormalizada[0]) ? @"\b" : @"(?<=^|\s|[^\w])";
        string suffix = char.IsLetterOrDigit(kwNormalizada[^1]) ? @"\b" : @"(?=$|\s|[^\w])";
        string pattern = prefix + Regex.Escape(kwNormalizada) + suffix;

        return Regex.IsMatch(textoNormalizado, pattern, RegexOptions.CultureInvariant);
    }

    /// <summary>
    /// Resuelve la cuenta de ingreso a partir de las reglas de clasificación.
    /// Usa el algoritmo de scoring: gana la regla con más palabras clave coincidentes.
    /// </summary>
    public static (string Cuenta, string Nombre) ResolverCuentaIngreso(CfdiInfo info, List<ReglaConfig> reglas)
    {
        var resultado = ResolverReglaPorScoring(info, reglas);
        if (resultado != null)
            return (resultado.Regla.Cuenta, resultado.Regla.Nombre);
        return ("", "");
    }

    /// <summary>
    /// Busca la regla con mayor coincidencia de palabras clave contra la descripción del XML.
    /// </summary>
    public static ResultadoRegla? ResolverReglaPorScoring(CfdiInfo info, List<ReglaConfig> reglas)
    {
        return ResolverReglaPorScoring(info?.Descripcion ?? "", reglas);
    }

    /// <summary>
    /// Busca la regla con mayor coincidencia de palabras clave contra un texto descriptivo.
    /// Algoritmo de scoring:
    ///   1. Para cada regla, cuenta cuántas de sus palabras clave aparecen en la descripción (por palabra completa).
    ///   2. Gana la regla con más coincidencias (mayor puntaje).
    ///   3. En caso de empate, gana la de menor Orden (mayor prioridad).
    ///   4. Si ninguna regla tiene al menos 1 coincidencia, devuelve null.
    /// La búsqueda es insensible a mayúsculas y a acentos/diacríticos.
    /// </summary>
    public static ResultadoRegla? ResolverReglaPorScoring(string descripcion, List<ReglaConfig> reglas)
    {
        var evaluadas = EvaluarTodasLasReglas(descripcion, reglas);
        return evaluadas.Count > 0 ? evaluadas[0] : null;
    }

    /// <summary>
    /// Evalúa un texto contra todas las reglas y devuelve todas las coincidencias ordenadas por puntaje descendente.
    /// Usa límites de palabra (Word Boundaries) para evitar falsos positivos por subcadenas.
    /// Ideal para el simulador / probador de reglas.
    /// </summary>
    /// <summary>
    /// Evalúa un texto contra todas las reglas y devuelve tanto las coincidencias válidas (ordenadas por scoring)
    /// como las reglas descartadas por palabras de exclusión (!PALABRA).
    /// </summary>
    public static (List<ResultadoRegla> Validas, List<(ReglaConfig Regla, string MotivoExclusion)> Excluidas) EvaluarTodasLasReglasDetallado(string descripcion, List<ReglaConfig> reglas)
    {
        var validas = new List<ResultadoRegla>();
        var excluidas = new List<(ReglaConfig Regla, string MotivoExclusion)>();
        if (reglas == null || reglas.Count == 0) return (validas, excluidas);

        string descNorm = NormalizarTexto(descripcion);
        if (descNorm.Length == 0) return (validas, excluidas);

        foreach (var regla in reglas)
        {
            string[] palabras = regla.Palabras;
            if (palabras.Length == 0) continue;

            // --- Palabras de exclusión (!PALABRA): si alguna aparece, descartar esta regla ---
            string[] exclusiones = regla.PalabrasExclusion;
            string? motivoExclusion = null;
            foreach (string ex in exclusiones)
            {
                string exNorm = NormalizarTexto(ex);
                if (ContienePalabraClave(descNorm, exNorm))
                {
                    motivoExclusion = ex;
                    break;
                }
            }

            if (motivoExclusion != null)
            {
                excluidas.Add((regla, $"!{motivoExclusion}"));
                continue;
            }

            var coincidentes = new List<string>();
            foreach (string kw in palabras)
            {
                string kwNorm = NormalizarTexto(kw);
                if (ContienePalabraClave(descNorm, kwNorm))
                    coincidentes.Add(kw);
            }

            int puntaje = coincidentes.Count;
            if (puntaje == 0) continue;

            int caracteres = coincidentes.Sum(k => k.Length);
            double cobertura = (double)puntaje / palabras.Length;

            validas.Add(new ResultadoRegla
            {
                Regla = regla,
                PalabrasCoincidentes = coincidentes.ToArray(),
                Puntaje = puntaje,
                CaracteresCoincidentes = caracteres,
                PorcentajeCobertura = cobertura
            });
        }

        // Criterio de ordenamiento jerárquico:
        // 1. Mayor cantidad de palabras clave coincidentes (Puntaje DESC)
        // 2. Mayor porcentaje de cobertura de la regla (Cobertura DESC: ej. 2 de 3 palabras > 2 de 4)
        // 3. Mayor cantidad de caracteres coincidentes (Caracteres DESC: palabras más largas/específicas)
        // 4. Menor número de Orden (Prioridad manual configurada ASC)
        var ordenadas = validas
            .OrderByDescending(r => r.Puntaje)
            .ThenByDescending(r => r.PorcentajeCobertura)
            .ThenByDescending(r => r.CaracteresCoincidentes)
            .ThenBy(r => r.Regla.Orden)
            .ToList();

        return (ordenadas, excluidas);
    }

    /// <summary>
    /// Evalúa un texto contra todas las reglas y devuelve todas las coincidencias ordenadas por puntaje descendente.
    /// Usa límites de palabra (Word Boundaries) para evitar falsos positivos por subcadenas.
    /// </summary>
    public static List<ResultadoRegla> EvaluarTodasLasReglas(string descripcion, List<ReglaConfig> reglas)
    {
        return EvaluarTodasLasReglasDetallado(descripcion, reglas).Validas;
    }

    /// <summary>
    /// Mantiene compatibilidad: devuelve la ReglaConfig ganadora o null.
    /// Internamente usa el algoritmo de scoring.
    /// </summary>
    public static ReglaConfig? ResolverRegla(CfdiInfo info, List<ReglaConfig> reglas)
    {
        return ResolverReglaPorScoring(info, reglas)?.Regla;
    }

    public static ReglaConfig? ResolverRegla(string descripcion, List<ReglaConfig> reglas)
    {
        return ResolverReglaPorScoring(descripcion, reglas)?.Regla;
    }

    public static List<ErrorValidacion> Validar(IReadOnlyList<PolizaRow> filas, Dictionary<string, CfdiInfo> indice, int? tipoPolGlobal = null)
    {
        var errores = new List<ErrorValidacion>();
        for (int i = 0; i < filas.Count; i++)
        {
            var f = filas[i];
            int num = i + 1;

            if (f.SerieFolio.Trim().Length == 0)
            {
                errores.Add(new ErrorValidacion(num, "Serie-Folio vacío"));
                continue;
            }
            if (!indice.ContainsKey(f.SerieFolio))
                errores.Add(new ErrorValidacion(num, $"'{f.SerieFolio}': no hay XML con ese Serie-Folio"));
            if (!TryParseFecha(f.FechaOperacion, out _))
                errores.Add(new ErrorValidacion(num, $"'{f.SerieFolio}': fecha inválida '{f.FechaOperacion}' (usa dd/MM/yyyy)"));
            if (!int.TryParse(f.FolioPol.Trim(), out _))
                errores.Add(new ErrorValidacion(num, $"'{f.SerieFolio}': FolioPol debe ser un número entero"));
            if (f.Diario.Trim().Length > 0 && !int.TryParse(f.Diario.Trim(), out _))
                errores.Add(new ErrorValidacion(num, $"'{f.SerieFolio}': Diario debe ser un número entero"));
            int tipoEval = tipoPolGlobal ?? f.TipoPol;
            if (tipoEval is not (1 or 2 or 3))
                errores.Add(new ErrorValidacion(num, $"'{f.SerieFolio}': Tipo debe ser 1 (Ingreso), 2 (Egreso) o 3 (Diario)"));
        }
        return errores;
    }

    /// <summary>
    /// Resuelve el diario de una póliza. Si la póliza ya tiene diario, lo usa directamente.
    /// Si no, busca la regla con mayor scoring y usa su diario.
    /// </summary>
    public static int ResolverDiario(PolizaRow poliza, CfdiInfo info, List<ReglaConfig> reglas)
    {
        if (!string.IsNullOrWhiteSpace(poliza.Diario))
        {
            int.TryParse(poliza.Diario.Trim(), out int directo);
            return directo;
        }

        if (poliza.ReglaId > 0)
        {
            var rSel = reglas.FirstOrDefault(r => r.Id == poliza.ReglaId);
            if (rSel != null && !string.IsNullOrWhiteSpace(rSel.Diario) && int.TryParse(rSel.Diario.Trim(), out int dReg))
                return dReg;
        }

        var resultado = ResolverReglaPorScoring(info, reglas);
        if (resultado != null && !string.IsNullOrWhiteSpace(resultado.Regla.Diario))
        {
            int.TryParse(resultado.Regla.Diario.Trim(), out int porRegla);
            return porRegla;
        }
        return 0;
    }

    public static ResultadoGeneracion GenerarTxt(
        IReadOnlyList<PolizaRow> polizas,
        Dictionary<string, CfdiInfo> xmlIndice,
        Dictionary<string, CuentaConfig> mapaCuentas,
        List<ReglaConfig> reglas,
        string archivoSalida,
        int? tipoPolGlobal = null,
        int modoMultiConcepto = 1)
    {
        using var writer = new StreamWriter(archivoSalida);
        int contador = 0;

        // Agrupar por Folio de Póliza para unificar múltiples facturas en una sola póliza
        var gruposFolio = polizas
            .Where(p => xmlIndice.ContainsKey(p.SerieFolio))
            .GroupBy(p => p.FolioPol.Trim())
            .ToList();

        foreach (var grupo in gruposFolio)
        {
            var primera = grupo.First();
            if (!int.TryParse(grupo.Key, out int folioPol))
                int.TryParse(primera.FolioPol.Trim(), out folioPol);

            TryParseFecha(primera.FechaOperacion, out DateTime fecha);
            int tipoPol = tipoPolGlobal ?? primera.TipoPol;

            // Concepto del encabezado de la póliza unificado
            string conceptoEncabezado = grupo
                .Select(p => p.ConceptoPol?.Trim())
                .FirstOrDefault(c => !string.IsNullOrWhiteSpace(c)) ?? "";

            if (string.IsNullOrWhiteSpace(conceptoEncabezado) && xmlIndice.TryGetValue(primera.SerieFolio, out var infoPrim))
            {
                conceptoEncabezado = ResolverRegla(infoPrim, reglas)?.ConceptoPoliza ?? infoPrim.Descripcion;
            }
            if (string.IsNullOrWhiteSpace(conceptoEncabezado))
                conceptoEncabezado = "Póliza de " + (tipoPol == 1 ? "Ingresos" : tipoPol == 2 ? "Egresos" : "Diario");

            writer.WriteLine(Encabezado(fecha, tipoPol, folioPol, 0, conceptoEncabezado));

            var uuidsEnPoliza = new List<string>();

            // Agrupar las filas del grupo por SerieFolio (= por factura XML)
            var porFactura = grupo.GroupBy(p => p.SerieFolio, StringComparer.OrdinalIgnoreCase).ToList();

            foreach (var subgrupo in porFactura)
            {
                string sf = subgrupo.Key;
                if (!xmlIndice.TryGetValue(sf, out var info))
                    continue;

                if (!string.IsNullOrEmpty(info.Uuid) && !uuidsEnPoliza.Contains(info.Uuid))
                    uuidsEnPoliza.Add(info.Uuid);

                int diario = ResolverDiario(subgrupo.First(), info, reglas);
                string refCorta = sf.Length > 10 ? sf[..10] : sf;
                bool tieneCuentas = mapaCuentas.ContainsKey(info.RfcEmisor);

                if (tipoPol == 1) // INGRESO
                {
                    string ctaBanco = tieneCuentas ? mapaCuentas[info.RfcEmisor].Banco : CtaBancoDefault;
                    string ctaIVA = tieneCuentas ? mapaCuentas[info.RfcEmisor].IVATrasladado : CtaIvaTrasladadoDefault;

                    if (modoMultiConcepto == 2 && subgrupo.Count() > 1)
                    {
                        // OPCIÓN 2: Cargo a Banco y Abono a Ingreso por cada concepto/movimiento individual
                        // Cargo Banco Movimiento 1, Abono Ingreso Movimiento 1
                        // Cargo Banco Movimiento 2, Abono Ingreso Movimiento 2 ...
                        foreach (var poliza in subgrupo)
                        {
                            string ctaIngreso = "";
                            ReglaConfig? reglaFila = poliza.ReglaId > 0 ? reglas.FirstOrDefault(r => r.Id == poliza.ReglaId) : null;

                            if (reglaFila != null && !string.IsNullOrWhiteSpace(reglaFila.Cuenta))
                                ctaIngreso = reglaFila.Cuenta;
                            else if (!string.IsNullOrWhiteSpace(poliza.CuentaIngreso))
                                ctaIngreso = poliza.CuentaIngreso;
                            else
                            {
                                var regConc = ResolverRegla(poliza.ConceptoMov, reglas);
                                ctaIngreso = regConc?.Cuenta ?? (tieneCuentas ? mapaCuentas[info.RfcEmisor].Ingreso : CtaIngresoDefault);
                            }

                            decimal importe = info.SubTotal;
                            if (info.Conceptos.Count > 1 && poliza.ConceptoIdx < info.Conceptos.Count)
                                importe = info.Conceptos[poliza.ConceptoIdx].Importe;

                            string conceptoMov = !string.IsNullOrWhiteSpace(poliza.ConceptoMov)
                                ? $"{info.Receptor}, {poliza.ConceptoMov}"
                                : info.Receptor;

                            // Pareja: Cargo a Banco por el importe del movimiento
                            writer.WriteLine(Movimiento(ctaBanco, refCorta, 0, importe, diario, info.Receptor));
                            if (!string.IsNullOrEmpty(info.Uuid))
                                writer.WriteLine(LineaUuid("AM", info.Uuid));

                            // Pareja: Abono a Ingreso por el importe del movimiento
                            writer.WriteLine(Movimiento(ctaIngreso, refCorta, 1, importe, 0, conceptoMov));
                            if (!string.IsNullOrEmpty(info.Uuid))
                                writer.WriteLine(LineaUuid("AM", info.Uuid));
                        }

                        // Abono e importe a IVA si corresponde
                        if (info.Iva > 0)
                        {
                            writer.WriteLine(Movimiento(ctaBanco, refCorta, 0, info.Iva, diario, info.Receptor));
                            if (!string.IsNullOrEmpty(info.Uuid))
                                writer.WriteLine(LineaUuid("AM", info.Uuid));

                            writer.WriteLine(Movimiento(ctaIVA, refCorta, 1, info.Iva, 0, info.Receptor));
                            if (!string.IsNullOrEmpty(info.Uuid))
                                writer.WriteLine(LineaUuid("AM", info.Uuid));
                        }
                    }
                    else
                    {
                        // OPCIÓN 1 (Estándar): Cargo a Banco por el Total del CFDI (una sola fila)
                        // Seguido por Abonos individuales a Ingreso por cada concepto
                        writer.WriteLine(Movimiento(ctaBanco, refCorta, 0, info.Total, diario, info.Receptor));
                        if (!string.IsNullOrEmpty(info.Uuid))
                            writer.WriteLine(LineaUuid("AM", info.Uuid));

                        foreach (var poliza in subgrupo)
                        {
                            string ctaIngreso = "";
                            ReglaConfig? reglaFila = poliza.ReglaId > 0 ? reglas.FirstOrDefault(r => r.Id == poliza.ReglaId) : null;

                            if (reglaFila != null && !string.IsNullOrWhiteSpace(reglaFila.Cuenta))
                                ctaIngreso = reglaFila.Cuenta;
                            else if (!string.IsNullOrWhiteSpace(poliza.CuentaIngreso))
                                ctaIngreso = poliza.CuentaIngreso;
                            else
                            {
                                var regConc = ResolverRegla(poliza.ConceptoMov, reglas);
                                ctaIngreso = regConc?.Cuenta ?? (tieneCuentas ? mapaCuentas[info.RfcEmisor].Ingreso : CtaIngresoDefault);
                            }

                            decimal importe = info.SubTotal;
                            if (info.Conceptos.Count > 1 && poliza.ConceptoIdx < info.Conceptos.Count)
                                importe = info.Conceptos[poliza.ConceptoIdx].Importe;

                            string conceptoMov = !string.IsNullOrWhiteSpace(poliza.ConceptoMov)
                                ? $"{info.Receptor}, {poliza.ConceptoMov}"
                                : info.Receptor;

                            writer.WriteLine(Movimiento(ctaIngreso, refCorta, 1, importe, 0, conceptoMov));
                            if (!string.IsNullOrEmpty(info.Uuid))
                                writer.WriteLine(LineaUuid("AM", info.Uuid));
                        }

                        // Abono a IVA
                        if (info.Iva > 0)
                        {
                            writer.WriteLine(Movimiento(ctaIVA, refCorta, 1, info.Iva, 0, info.Receptor));
                            if (!string.IsNullOrEmpty(info.Uuid))
                                writer.WriteLine(LineaUuid("AM", info.Uuid));
                        }
                    }
                }
                else if (tipoPol == 2) // EGRESO
                {
                    string ctaIVA = tieneCuentas ? mapaCuentas[info.RfcEmisor].IVAAcreditable : CtaIvaAcreditableDefault;
                    string ctaProveedor = tieneCuentas ? mapaCuentas[info.RfcEmisor].Proveedor : CtaProveedorDefault;

                    foreach (var poliza in subgrupo)
                    {
                        string ctaGasto = "";
                        ReglaConfig? reglaFila = poliza.ReglaId > 0 ? reglas.FirstOrDefault(r => r.Id == poliza.ReglaId) : null;

                        if (reglaFila != null && !string.IsNullOrWhiteSpace(reglaFila.Cuenta))
                            ctaGasto = reglaFila.Cuenta;
                        else if (!string.IsNullOrWhiteSpace(poliza.CuentaIngreso))
                            ctaGasto = poliza.CuentaIngreso;
                        else
                        {
                            var regConc = ResolverRegla(poliza.ConceptoMov, reglas);
                            ctaGasto = regConc?.Cuenta ?? (tieneCuentas ? mapaCuentas[info.RfcEmisor].Gasto : CtaGastoDefault);
                        }

                        decimal importe = info.SubTotal;
                        if (info.Conceptos.Count > 1 && poliza.ConceptoIdx < info.Conceptos.Count)
                            importe = info.Conceptos[poliza.ConceptoIdx].Importe;

                        string conceptoGasto = !string.IsNullOrWhiteSpace(poliza.ConceptoMov)
                            ? poliza.ConceptoMov
                            : info.Descripcion;

                        writer.WriteLine(Movimiento(ctaGasto, refCorta, 0, importe, diario, conceptoGasto));
                        if (!string.IsNullOrEmpty(info.Uuid))
                            writer.WriteLine(LineaUuid("AM", info.Uuid));
                    }

                    if (info.Iva > 0)
                    {
                        writer.WriteLine(Movimiento(ctaIVA, refCorta, 0, info.Iva, 0, info.Receptor));
                        if (!string.IsNullOrEmpty(info.Uuid))
                            writer.WriteLine(LineaUuid("AM", info.Uuid));
                    }

                    writer.WriteLine(Movimiento(ctaProveedor, refCorta, 1, info.Total, 0, info.Receptor));
                    if (!string.IsNullOrEmpty(info.Uuid))
                        writer.WriteLine(LineaUuid("AM", info.Uuid));
                }
                else // DIARIO
                {
                    string ctaProveedor = tieneCuentas ? mapaCuentas[info.RfcEmisor].Proveedor : CtaProveedorDefault;

                    foreach (var poliza in subgrupo)
                    {
                        string ctaGasto = "";
                        ReglaConfig? reglaFila = poliza.ReglaId > 0 ? reglas.FirstOrDefault(r => r.Id == poliza.ReglaId) : null;

                        if (reglaFila != null && !string.IsNullOrWhiteSpace(reglaFila.Cuenta))
                            ctaGasto = reglaFila.Cuenta;
                        else if (!string.IsNullOrWhiteSpace(poliza.CuentaIngreso))
                            ctaGasto = poliza.CuentaIngreso;
                        else
                        {
                            var regConc = ResolverRegla(poliza.ConceptoMov, reglas);
                            ctaGasto = regConc?.Cuenta ?? (tieneCuentas ? mapaCuentas[info.RfcEmisor].Gasto : CtaGastoDefault);
                        }

                        decimal importe = info.SubTotal;
                        if (info.Conceptos.Count > 1 && poliza.ConceptoIdx < info.Conceptos.Count)
                            importe = info.Conceptos[poliza.ConceptoIdx].Importe;

                        string conceptoGasto = !string.IsNullOrWhiteSpace(poliza.ConceptoMov)
                            ? poliza.ConceptoMov
                            : info.Descripcion;

                        writer.WriteLine(Movimiento(ctaGasto, refCorta, 0, importe, diario, conceptoGasto));
                        if (!string.IsNullOrEmpty(info.Uuid))
                            writer.WriteLine(LineaUuid("AM", info.Uuid));
                    }

                    if (info.Iva > 0)
                    {
                        string ctaIVA = tieneCuentas ? mapaCuentas[info.RfcEmisor].IVAAcreditable : CtaIvaAcreditableDefault;
                        writer.WriteLine(Movimiento(ctaIVA, refCorta, 0, info.Iva, 0, info.Receptor));
                        if (!string.IsNullOrEmpty(info.Uuid))
                            writer.WriteLine(LineaUuid("AM", info.Uuid));
                    }

                    writer.WriteLine(Movimiento(ctaProveedor, refCorta, 1, info.Total, 0, info.Receptor));
                    if (!string.IsNullOrEmpty(info.Uuid))
                        writer.WriteLine(LineaUuid("AM", info.Uuid));
                }
            }

            // Emitir asociación AD de todos los CFDI de esta póliza
            foreach (string uuid in uuidsEnPoliza)
            {
                writer.WriteLine(LineaUuid("AD", uuid));
            }

            contador++;
        }

        return new ResultadoGeneracion(contador, archivoSalida);
    }

    public static string Encabezado(DateTime fecha, int tipoPol, int folio, int diario, string concepto)
    {
        string fechaStr = fecha.ToString("yyyyMMdd");
        string tipoStr = tipoPol.ToString().PadLeft(4, ' ');
        string folioStr = folio.ToString().PadLeft(9, ' ');
        string claseStr = "1";
        string diarioStr = diario.ToString().PadRight(10, ' ');
        string conceptoStr = (concepto.Length > 100 ? concepto[..100] : concepto).PadRight(100, ' ');
        return $"P  {fechaStr} {tipoStr} {folioStr} {claseStr} {diarioStr} {conceptoStr} 11 0 0 ";
    }

    public static string Movimiento(string cuenta, string referencia, int tipoMov, decimal importe, int diario, string concepto)
    {
        string cuentaStr = CuentasDisponibles.SoloCodigo(cuenta).Replace("-", "").PadRight(30, ' ');
        string refStr = referencia.PadRight(10, ' ');
        string tipoStr = tipoMov.ToString();
        string importeStr = importe.ToString("F2", CultureInfo.InvariantCulture).PadLeft(20, ' ');
        string diarioStr = diario.ToString().PadRight(10, ' ');
        string importeMEStr = "0.00".PadLeft(20, ' ');
        string conceptoStr = (concepto.Length > 100 ? concepto[..100] : concepto).PadRight(100, ' ');
        return $"M  {cuentaStr} {refStr} {tipoStr} {importeStr} {diarioStr} {importeMEStr} {conceptoStr} ";
    }

    private static string LineaUuid(string prefijo, string uuid) => $"{prefijo} {uuid.PadRight(36, ' ')} ";

    /// <summary>
    /// FASE 2: genera TXT CONTPAQi desde asientos manuales del Contabilizador (sin CFDI).
    /// Cada asiento debe estar cuadrado (cargos == abonos).
    /// </summary>
    public static (int Asientos, List<string> Errores) GenerarTxtContabilizador(
        IReadOnlyList<AsientoManual> asientos, string archivoSalida)
    {
        var errores = new List<string>();
        var validos = new List<AsientoManual>();
        for (int i = 0; i < asientos.Count; i++)
        {
            var a = asientos[i];
            if (a.Lineas.Count == 0) { errores.Add($"Asiento {a.Folio}: sin movimientos."); continue; }
            if (!TryParseFecha(a.Fecha, out _)) { errores.Add($"Asiento {a.Folio}: fecha inválida '{a.Fecha}'."); continue; }
            if (!a.EstaCuadrado) { errores.Add($"Asiento {a.Folio}: no cuadra (C {a.TotalCargos:N2} vs A {a.TotalAbonos:N2})."); continue; }
            validos.Add(a);
        }
        using var writer = new StreamWriter(archivoSalida);
        static string ConObservacion(string baseTexto, string observacion)
        {
            if (observacion.Length == 0 || baseTexto.Contains(observacion, StringComparison.OrdinalIgnoreCase))
                return baseTexto.Length > 100 ? baseTexto[..100] : baseTexto;
            // La observación siempre cabe: se recorta el texto base si hace falta.
            int espacio = Math.Max(0, 100 - observacion.Length - 3);
            string b = baseTexto.Length > espacio ? baseTexto[..espacio] : baseTexto;
            string texto = $"{b} | {observacion}";
            return texto.Length > 100 ? texto[..100] : texto;
        }

        foreach (var a in validos)
        {
            TryParseFecha(a.Fecha, out DateTime fecha);
            int folio = int.TryParse((a.Folio ?? "").Trim(), out int f) ? f : 0;
            string conceptoBase = string.IsNullOrWhiteSpace(a.Concepto) ? $"Asiento {a.Folio}" : a.Concepto;
            string observacion = (a.Observacion ?? "").Trim();
            string concepto = ConObservacion(conceptoBase, observacion);
            writer.WriteLine(Encabezado(fecha, a.TipoPol, folio, 0, concepto));
            int orden = 0;
            foreach (var lin in a.Lineas)
            {
                decimal importe = lin.Cargo > 0 ? lin.Cargo : lin.Abono;
                int tipoMov = lin.Cargo > 0 ? 0 : 1;
                string cta = (lin.Cuenta ?? "").Trim();
                string conc = string.IsNullOrWhiteSpace(lin.Concepto) ? conceptoBase : lin.Concepto;
                conc = ConObservacion(conc, observacion);
                string refCorta = (lin.Referencia ?? "").Trim();
                if (refCorta.Length == 0) refCorta = (a.Folio ?? "").Trim();
                if (refCorta.Length > 10) refCorta = refCorta[..10];
                if (refCorta.Length == 0) refCorta = $"A-{orden + 1}";
                writer.WriteLine(Movimiento(cta, refCorta, tipoMov, importe, 0, conc));
                orden++;
            }
        }
        return (validos.Count, errores);
    }
}
