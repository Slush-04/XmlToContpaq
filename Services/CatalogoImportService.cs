using System.Globalization;
using System.Text;

namespace XmlToContpaqi;

/// <summary>
/// Resultado de leer un archivo/pegado de cuentas exportado desde CONTPAQi.
/// </summary>
public sealed class ResultadoImportacionCatalogo
{
    public List<CuentaCatalogo> Cuentas { get; } = new();
    public List<string> Advertencias { get; } = new();
    public int FilasLeidas { get; set; }
    public string ColumnasDetectadas { get; set; } = "";
    public bool TieneEncabezado { get; set; }

    public int Mayores => Cuentas.Count(c => c.EsMayor);
    public int Subcuentas => Cuentas.Count(c => !c.EsMayor);
    public bool HayCuentas => Cuentas.Count > 0;
}

/// <summary>
/// Lee y normaliza el catálogo de cuentas exportado desde CONTPAQi Contabilidad
/// (CSV / TXT / pegado desde Excel). Detecta columnas, jerarquía (cuenta mayor /
/// subcuenta) y naturaleza aun cuando el archivo no traiga esas columnas.
/// </summary>
public static class CatalogoImportService
{
    // --- Lectura de archivos ---

    public static string LeerArchivo(string ruta)
    {
        byte[] bytes = File.ReadAllBytes(ruta);
        if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
            return Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);

        try
        {
            var utf8 = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true);
            return utf8.GetString(bytes);
        }
        catch (DecoderFallbackException)
        {
            // Los exportes de CONTPAQi suelen venir en Windows-1252; Latin1 conserva los bytes
            // y reproduce correctamente los acentos y la ñ del español.
            return Encoding.Latin1.GetString(bytes);
        }
    }

    // --- Parseo principal ---

    public static ResultadoImportacionCatalogo Parsear(string texto)
    {
        var res = new ResultadoImportacionCatalogo();
        if (string.IsNullOrWhiteSpace(texto)) return res;

        var lineas = texto
            .Replace("\r\n", "\n")
            .Replace('\r', '\n')
            .Split('\n')
            .Select(l => l.TrimEnd())
            .Where(l => !string.IsNullOrWhiteSpace(l))
            .ToList();

        if (lineas.Count == 0) return res;
        res.FilasLeidas = lineas.Count;

        // Exporte nativo de CONTPAQi (Cuentas → Exportar): ancho fijo con
        // registros "C", código de 11 dígitos, nombre y cuenta padre.
        if (EsFormatoContpaqFijo(lineas))
            return ParsearFormatoContpaqFijo(lineas, res);

        char delim = DetectarDelimitador(lineas);
        var filas = lineas.Select(l => Dividir(l, delim)).ToList();

        int iCodigo = -1, iNombre = -1, iNaturaleza = -1, iNivel = -1, iPadre = -1;
        int inicioDatos = 0;

        // Buscar fila de encabezado en las primeras líneas.
        for (int i = 0; i < Math.Min(12, filas.Count); i++)
        {
            var f = filas[i];
            int cCod = -1, cNom = -1, cNat = -1, cNiv = -1, cPad = -1;
            for (int j = 0; j < f.Length; j++)
            {
                string h = Normalizar(f[j]);
                if (h.Length == 0) continue;
                if (cNom < 0 && EsNombre(h)) cNom = j;
                else if (cCod < 0 && EsCodigo(h)) cCod = j;
                else if (cNat < 0 && EsNaturaleza(h)) cNat = j;
                else if (cNiv < 0 && EsNivel(h)) cNiv = j;
                else if (cPad < 0 && EsPadre(h)) cPad = j;
            }

            if (cCod >= 0 && (cNom >= 0 || f.Length >= 2))
            {
                iCodigo = cCod;
                iNombre = cNom;
                iNaturaleza = cNat;
                iNivel = cNiv;
                iPadre = cPad;
                inicioDatos = i + 1;
                res.TieneEncabezado = true;
                break;
            }
        }

        // Sin encabezado: asumir columna 0 = código y 1 = nombre; detectar naturaleza por valores.
        if (!res.TieneEncabezado)
        {
            iCodigo = 0;
            iNombre = filas[0].Length > 1 ? 1 : -1;
            iNaturaleza = DetectarColumnaNaturaleza(filas);
        }
        else if (iNombre < 0)
        {
            iNombre = iCodigo == 0 ? (filas[0].Length > 1 ? 1 : -1) : 0;
        }

        var partes = new List<string>();
        if (iCodigo >= 0) partes.Add("Código");
        if (iNombre >= 0) partes.Add("Nombre");
        if (iNaturaleza >= 0) partes.Add("Naturaleza");
        if (iNivel >= 0) partes.Add("Nivel");
        if (iPadre >= 0) partes.Add("Padre");
        res.ColumnasDetectadas = partes.Count > 0 ? string.Join(", ", partes) : "sin columnas reconocidas";

        // 1) Leer filas crudas y quitar duplicados (gana la última aparición).
        var porCanon = new Dictionary<string, FilaCruda>(StringComparer.OrdinalIgnoreCase);
        int duplicadas = 0;

        foreach (var f in filas.Skip(inicioDatos))
        {
            string crudoCodigo = Campo(f, iCodigo);
            string nombre = Campo(f, iNombre);

            if (string.IsNullOrWhiteSpace(crudoCodigo)) continue;

            // Formato en una sola columna: "1101 CAJA" / "1101-0001 CAJA GENERAL".
            // Se corta en el primer espacio seguido de letras, conservando códigos con
            // separadores internos como "1101 0001".
            if (nombre.Length == 0)
            {
                for (int i = 1; i < crudoCodigo.Length - 1; i++)
                {
                    if (crudoCodigo[i] != ' ' || !char.IsLetter(crudoCodigo[i + 1])) continue;
                    string izquierda = crudoCodigo[..i].Trim();
                    if (izquierda.Any(char.IsDigit) && !izquierda.Any(char.IsLetter))
                    {
                        nombre = crudoCodigo[(i + 1)..].Trim();
                        crudoCodigo = izquierda;
                        break;
                    }
                }
            }

            string codigo = LimpiarCodigo(crudoCodigo);
            if (codigo.Length == 0) continue;
            if (!EsCodigoDeCuenta(codigo)) continue;
            if (EsFilaDeTotales(codigo, nombre)) continue;

            string canon = Canonizar(codigo);
            if (canon.Length == 0) continue;

            if (porCanon.ContainsKey(canon)) duplicadas++;

            porCanon[canon] = new FilaCruda
            {
                Codigo = codigo,
                Nombre = nombre.Trim(),
                Naturaleza = NormalizarNaturaleza(Campo(f, iNaturaleza)),
                Nivel = ParseInt(Campo(f, iNivel)),
                Padre = LimpiarCodigo(Campo(f, iPadre))
            };
        }

        if (duplicadas > 0)
            res.Advertencias.Add($"Se encontraron {duplicadas} código(s) duplicado(s); se conservó la última aparición.");

        if (porCanon.Count == 0)
        {
            res.Advertencias.Add("No se detectó ninguna cuenta. Verifica que el archivo tenga una columna de código de cuenta.");
            return res;
        }

        ResolverJerarquia(porCanon, res);
        return res;
    }

    /// <summary>Exporte de ancho fijo de CONTPAQi Contabilidad (registros "C").</summary>
    private static ResultadoImportacionCatalogo ParsearFormatoContpaqFijo(
        List<string> lineas, ResultadoImportacionCatalogo res)
    {
        res.TieneEncabezado = true;
        res.ColumnasDetectadas = "Código, Nombre, Cuenta mayor (formato CONTPAQi)";

        var porCanon = new Dictionary<string, FilaCruda>(StringComparer.OrdinalIgnoreCase);
        int duplicadas = 0;
        int omitidas = 0;

        foreach (string linea in lineas)
        {
            // Las líneas "RF" (referencias de flujo) y "F" (cuenta de flujo de
            // efectivo) no son cuentas del catálogo contable.
            if (linea.Length < 147 || (linea[0] != 'C' && linea[0] != 'c'))
            {
                omitidas++;
                continue;
            }

            string codigo = linea.Substring(3, 11).Trim();
            if (codigo.Length == 0 || !codigo.All(char.IsDigit) || codigo.All(c => c == '0'))
            {
                omitidas++;
                continue;
            }

            string nombre = linea.Substring(34, Math.Min(100, linea.Length - 34)).Trim();

            string padre = linea.Substring(136, 11).Trim();
            if (!padre.All(char.IsDigit)) padre = "";
            if (padre.All(c => c == '0') || padre == codigo) padre = "";

            string canon = Canonizar(codigo);
            if (canon.Length == 0)
            {
                omitidas++;
                continue;
            }

            if (porCanon.ContainsKey(canon)) duplicadas++;

            porCanon[canon] = new FilaCruda
            {
                Codigo = codigo,
                Nombre = nombre,
                Padre = padre
            };
        }

        if (duplicadas > 0)
            res.Advertencias.Add($"Se encontraron {duplicadas} código(s) duplicado(s); se conservó la última aparición.");

        if (porCanon.Count == 0)
        {
            res.Advertencias.Add("Se detectó el formato de CONTPAQi, pero no se pudo leer ninguna cuenta contable.");
            return res;
        }

        res.Advertencias.Add(
            $"Formato CONTPAQi reconocido: {porCanon.Count} cuenta(s) contable(s)" +
            (omitidas > 0 ? $"; {omitidas} línea(s) auxiliares de flujo omitidas." : "."));

        ResolverJerarquia(porCanon, res);
        return res;
    }

    /// <summary>Detecta el exporte de ancho fijo de CONTPAQi (varias líneas "C" con código de 11 dígitos).</summary>
    private static bool EsFormatoContpaqFijo(List<string> lineas)
    {
        int encontradas = 0;
        foreach (string linea in lineas)
        {
            if (linea.Length < 147) continue;
            if (linea[0] != 'C' && linea[0] != 'c') continue;
            if (linea[1] != ' ' || linea[2] != ' ') continue;

            string codigo = linea.Substring(3, 11);
            if (codigo.All(char.IsDigit) && !codigo.All(c => c == '0') && encontradas++ >= 4)
                return true;
        }
        return false;
    }

    /// <summary>Resuelve padre, nivel y naturaleza de las cuentas ya leídas.</summary>
    private static void ResolverJerarquia(Dictionary<string, FilaCruda> porCanon, ResultadoImportacionCatalogo res)
    {
        // El padre es el código existente más largo que sea prefijo (o el indicado
        // explícitamente por el archivo, como en el exporte de CONTPAQi).
        var canones = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var fc in porCanon.Values)
            canones[Canonizar(fc.Codigo)] = fc.Codigo;

        var procesadas = new Dictionary<string, CuentaCatalogo>(StringComparer.OrdinalIgnoreCase);

        foreach (var fc in porCanon.Values
                     .OrderBy(x => Canonizar(x.Codigo).Length)
                     .ThenBy(x => Canonizar(x.Codigo), StringComparer.OrdinalIgnoreCase))
        {
            string canon = Canonizar(fc.Codigo);
            string? padreCodigo = null;

            if (!string.IsNullOrWhiteSpace(fc.Padre))
            {
                string canonPadre = Canonizar(fc.Padre);
                if (canones.TryGetValue(canonPadre, out string? pc) &&
                    !canonPadre.Equals(canon, StringComparison.OrdinalIgnoreCase))
                {
                    padreCodigo = pc;
                }
                else
                {
                    res.Advertencias.Add($"La cuenta {fc.Codigo} indica como padre {fc.Padre}, que no aparece en el archivo.");
                }
            }

            padreCodigo ??= BuscarPadrePorPrefijo(canon, canones);

            var cuenta = new CuentaCatalogo
            {
                Codigo = fc.Codigo,
                Nombre = fc.Nombre,
                Padre = padreCodigo ?? "",
                Naturaleza = fc.Naturaleza ?? "",
                Nivel = fc.Nivel > 0 ? fc.Nivel : 1
            };

            if (padreCodigo != null && procesadas.TryGetValue(padreCodigo, out var padre))
            {
                cuenta.Nivel = Math.Max(2, padre.Nivel + 1);
                if (string.IsNullOrWhiteSpace(cuenta.Naturaleza))
                    cuenta.Naturaleza = padre.Naturaleza;
            }
            else if (string.IsNullOrWhiteSpace(cuenta.Naturaleza))
            {
                cuenta.Naturaleza = InferirNaturaleza(canon);
            }

            if (string.IsNullOrWhiteSpace(cuenta.Naturaleza))
                cuenta.Naturaleza = "Deudora";

            procesadas[cuenta.Codigo] = cuenta;
            res.Cuentas.Add(cuenta);
        }

        res.Cuentas.Sort((a, b) => string.Compare(a.Codigo, b.Codigo, StringComparison.OrdinalIgnoreCase));

        if (res.Advertencias.Count == 0)
            res.Advertencias.Add("Lectura correcta.");
    }

    // --- Detección de formato ---

    private static char DetectarDelimitador(List<string> lineas)
    {
        char[] candidatos = { '\t', ';', '|', ',' };
        int mejor = -1;
        char elegido = '\t';

        foreach (char d in candidatos)
        {
            int total = 0;
            foreach (string l in lineas.Take(25))
                total += l.Count(c => c == d);
            if (total > mejor)
            {
                mejor = total;
                elegido = d;
            }
        }

        return elegido;
    }

    private static string[] Dividir(string linea, char delim)
    {
        var campos = new List<string>();
        var actual = new StringBuilder();
        bool enComillas = false;

        for (int i = 0; i < linea.Length; i++)
        {
            char c = linea[i];
            if (enComillas)
            {
                if (c == '"')
                {
                    if (i + 1 < linea.Length && linea[i + 1] == '"') { actual.Append('"'); i++; }
                    else enComillas = false;
                }
                else actual.Append(c);
            }
            else if (c == '"')
            {
                enComillas = true;
            }
            else if (c == delim)
            {
                campos.Add(actual.ToString());
                actual.Clear();
            }
            else actual.Append(c);
        }

        campos.Add(actual.ToString());
        return campos.ToArray();
    }

    private static int DetectarColumnaNaturaleza(List<string[]> filas)
    {
        for (int j = 1; j < 6; j++)
        {
            int aciertos = 0, revisadas = 0;
            foreach (var f in filas.Skip(1).Take(40))
            {
                if (j >= f.Length) continue;
                revisadas++;
                string n = Normalizar(f[j]);
                if (n.Length == 0) continue;
                if (n.StartsWith('a') || n.StartsWith('d') || n.Contains("acreed") || n.Contains("deud"))
                    aciertos++;
            }
            if (revisadas >= 3 && aciertos >= revisadas * 0.7)
                return j;
        }
        return -1;
    }

    private static string? BuscarPadrePorPrefijo(string canon, Dictionary<string, string> canones)
    {
        for (int len = canon.Length - 1; len >= 1; len--)
        {
            string prefijo = canon[..len];
            if (canones.TryGetValue(prefijo, out string? codigo) && prefijo.Length < canon.Length)
                return codigo;
        }
        return null;
    }

    // --- Normalización ---

    private static string Campo(string[] fila, int idx) =>
        idx >= 0 && idx < fila.Length ? fila[idx] : "";

    private static string LimpiarCodigo(string s) =>
        (s ?? "").Trim().Trim('"').Trim().TrimEnd('.').Trim();

    private static bool EsCodigoDeCuenta(string codigo)
    {
        if (codigo.Length == 0 || codigo.Length > 60) return false;

        string n = Normalizar(codigo);
        if (n is "total" or "totales" or "suma" or "sumas" or "cuenta" or "codigo" or "subtotal") return false;

        // Un código contable siempre contiene al menos un dígito. Se permiten separadores
        // internos (guion, punto, diagonal o espacio), pero no frases largas.
        if (!codigo.Any(char.IsDigit)) return false;
        if (codigo.Count(char.IsWhiteSpace) > 3) return false;

        return true;
    }

    private static bool EsFilaDeTotales(string codigo, string nombre)
    {
        string n = Normalizar(codigo);
        if (n.StartsWith("total") || n.StartsWith("suma")) return true;
        if (string.IsNullOrWhiteSpace(nombre) && !codigo.Any(char.IsDigit)) return true;
        return false;
    }

    /// <summary>Código sin separadores, en mayúsculas: "1101-0001" → "11010001".</summary>
    public static string Canonizar(string s)
    {
        var sb = new StringBuilder(s.Length);
        foreach (char c in (s ?? "").Trim().ToUpperInvariant())
        {
            if (char.IsLetterOrDigit(c)) sb.Append(c);
        }
        return sb.ToString();
    }

    private static string Normalizar(string s)
    {
        if (string.IsNullOrWhiteSpace(s)) return "";
        string formD = s.Trim().ToLowerInvariant().Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(formD.Length);
        foreach (char c in formD)
        {
            if (CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark)
                sb.Append(c);
        }
        return sb.ToString().Trim();
    }

    private static bool EsNombre(string h) =>
        h.Contains("nombre") || h.Contains("descripcion") || h.Contains("concepto") || h.Contains("denominacion");

    private static bool EsCodigo(string h) =>
        h == "cuenta" || h == "cta" || h.StartsWith("cta ") || h.StartsWith("cuenta ") ||
        h.Contains("codigo") || h.Contains("cve") || h.Contains("numero de cuenta") ||
        h.Contains("no. cuenta") || h.Contains("no cuenta") || h.Contains("num. cuenta");

    private static bool EsNaturaleza(string h) =>
        h.Contains("naturaleza") || h == "tipo" || h.Contains("tipo cuenta") || h.Contains("tipo de cuenta");

    private static bool EsNivel(string h) => h.Contains("nivel");

    private static bool EsPadre(string h) =>
        h.Contains("padre") || h.Contains("mayor") || h.Contains("acumul");

    private static string NormalizarNaturaleza(string s)
    {
        string n = Normalizar(s);
        if (n.Length == 0) return "";
        if (n.StartsWith('a') || n.Contains("acreed")) return "Acreedora";
        if (n.StartsWith('d') || n.Contains("deud")) return "Deudora";
        return "";
    }

    private static string InferirNaturaleza(string canon)
    {
        char c = canon.Length > 0 ? canon[0] : '1';
        return c switch
        {
            '2' or '3' or '4' or '9' => "Acreedora",
            _ => "Deudora"
        };
    }

    private static int ParseInt(string s) =>
        int.TryParse((s ?? "").Trim(), out int v) ? v : 0;

    private sealed class FilaCruda
    {
        public string Codigo { get; init; } = "";
        public string Nombre { get; init; } = "";
        public string Naturaleza { get; init; } = "";
        public int Nivel { get; init; }
        public string Padre { get; init; } = "";
    }
}
