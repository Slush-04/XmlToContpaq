using System.Globalization;
using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace XmlToContpaqi;

public static class ImportadorAuxiliarContpaqi
{
    private sealed record Columnas(int Fecha, int Concepto, int Cuenta, int Referencia,
        int Cargo, int Abono, int Importe, int Tipo, int TipoPoliza, int Folio);

    public static List<MovimientoAuxiliar> Leer(string ruta)
    {
        string extension = Path.GetExtension(ruta).ToLowerInvariant();
        var filas = extension switch
        {
            ".xlsx" => LeerXlsx(ruta),
            ".csv" or ".txt" => LeerDelimitado(ruta),
            _ => throw new NotSupportedException("Usa un archivo Excel .xlsx, CSV o TXT exportado desde CONTPAQi.")
        };

        int filaEncabezados = -1;
        Columnas? columnas = null;
        for (int i = 0; i < Math.Min(filas.Count, 60); i++)
        {
            var detectadas = DetectarColumnas(filas[i]);
            if (detectadas is not null)
            {
                filaEncabezados = i;
                columnas = detectadas;
                break;
            }
        }
        if (columnas is null)
            throw new InvalidDataException("No identifiqué la fila de encabezados. El auxiliar debe incluir columnas como Fecha, Concepto, Cargo y Abono.");

        var movimientos = new List<MovimientoAuxiliar>();
        for (int i = filaEncabezados + 1; i < filas.Count; i++)
        {
            var fila = filas[i];
            if (!LeerFecha(Obtener(fila, columnas.Fecha), out var fecha)) continue;

            decimal cargo = LeerImporte(Obtener(fila, columnas.Cargo));
            decimal abono = LeerImporte(Obtener(fila, columnas.Abono));
            decimal? importe = null;
            if (columnas.Importe >= 0)
            {
                decimal valor = LeerImporte(Obtener(fila, columnas.Importe));
                string tipo = Normalizar(Obtener(fila, columnas.Tipo));
                if (valor != 0m && (tipo.Contains("cargo") || tipo.Contains("debe"))) cargo = Math.Abs(valor);
                else if (valor != 0m && (tipo.Contains("abono") || tipo.Contains("haber"))) abono = Math.Abs(valor);
                else if (valor != 0m) importe = Math.Abs(valor);
            }
            cargo = Math.Abs(cargo);
            abono = Math.Abs(abono);

            string concepto = Obtener(fila, columnas.Concepto).Trim();
            if (cargo == 0m && abono == 0m && !importe.HasValue && concepto.Length == 0) continue;
            movimientos.Add(new MovimientoAuxiliar
            {
                Fecha = fecha,
                Cuenta = Obtener(fila, columnas.Cuenta).Trim(),
                Concepto = concepto,
                Referencia = Obtener(fila, columnas.Referencia).Trim(),
                Cargo = cargo,
                Abono = abono,
                ImporteSinTipo = importe,
                TipoPoliza = Obtener(fila, columnas.TipoPoliza).Trim(),
                FolioPoliza = Obtener(fila, columnas.Folio).Trim()
            });
        }

        if (movimientos.Count == 0)
            throw new InvalidDataException("Encontré los encabezados, pero no pude leer movimientos con fecha. Revisa que las celdas de fecha tengan un formato válido.");
        return movimientos;
    }

    private static Columnas? DetectarColumnas(IReadOnlyList<string> fila)
    {
        int fecha = Buscar(fila, "fecha", "fechapoliza", "fechadelapoliza");
        int concepto = Buscar(fila, "concepto", "descripcion", "movimiento");
        int cuenta = Buscar(fila, "cuenta", "cuentacontable", "codigocuenta");
        int referencia = Buscar(fila, "referencia", "folio", "seriefolio");
        int cargo = Buscar(fila, "cargo", "debe", "retiro");
        int abono = Buscar(fila, "abono", "haber", "deposito");
        int importe = Buscar(fila, "importe", "monto", "valor");
        int tipo = Buscar(fila, "tipomovimiento", "naturaleza", "cargoabono", "tipo");
        int tipoPoliza = Buscar(fila, "tipopoliza", "tipopol");
        int folio = Buscar(fila, "foliopoliza", "foliopol");

        if (fecha < 0 || concepto < 0 || (cargo < 0 && abono < 0 && importe < 0)) return null;
        return new Columnas(fecha, concepto, cuenta, referencia, cargo, abono, importe, tipo, tipoPoliza, folio);
    }

    private static int Buscar(IReadOnlyList<string> fila, params string[] opciones)
    {
        for (int i = 0; i < fila.Count; i++)
        {
            string encabezado = Normalizar(fila[i]);
            if (opciones.Any(opcion => encabezado.Equals(opcion, StringComparison.OrdinalIgnoreCase) ||
                                       encabezado.StartsWith(opcion, StringComparison.OrdinalIgnoreCase))) return i;
        }
        return -1;
    }

    private static List<List<string>> LeerDelimitado(string ruta)
    {
        var filas = new List<List<string>>();
        foreach (string original in File.ReadLines(ruta))
        {
            if (string.IsNullOrWhiteSpace(original)) { filas.Add(new List<string>()); continue; }
            char delimitador = original.Contains('\t') ? '\t' : original.Contains(';') ? ';' : ',';
            string linea = delimitador == '\t' ? original.Replace('\t', ';') : original;
            filas.Add(CsvUtil.SplitLine(linea).Select(x => x.Trim()).ToList());
        }
        return filas;
    }

    private static List<List<string>> LeerXlsx(string ruta)
    {
        using var archivo = ZipFile.OpenRead(ruta);
        XDocument libro = LeerXml(archivo, "xl/workbook.xml");
        XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        XNamespace rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        XNamespace paqueteRel = "http://schemas.openxmlformats.org/package/2006/relationships";

        string? idHoja = libro.Descendants(ns + "sheet").FirstOrDefault()?.Attribute(rel + "id")?.Value;
        if (string.IsNullOrWhiteSpace(idHoja)) throw new InvalidDataException("El libro de Excel no contiene hojas.");
        XDocument relaciones = LeerXml(archivo, "xl/_rels/workbook.xml.rels");
        string? destino = relaciones.Root?.Elements(paqueteRel + "Relationship")
            .FirstOrDefault(x => (string?)x.Attribute("Id") == idHoja)?.Attribute("Target")?.Value;
        if (string.IsNullOrWhiteSpace(destino)) throw new InvalidDataException("No pude localizar la hoja de Excel.");
        string rutaHoja = destino.StartsWith("/") ? destino.TrimStart('/') : "xl/" + destino.TrimStart('/');
        rutaHoja = NormalizarRutaZip(rutaHoja);

        var compartidas = new List<string>();
        var archivoShared = archivo.GetEntry("xl/sharedStrings.xml");
        if (archivoShared is not null)
        {
            using var stream = archivoShared.Open();
            var xml = XDocument.Load(stream);
            compartidas = xml.Descendants(ns + "si")
                .Select(si => string.Concat(si.Descendants(ns + "t").Select(t => t.Value))).ToList();
        }

        XDocument hoja = LeerXml(archivo, rutaHoja);
        var filas = new List<List<string>>();
        foreach (var fila in hoja.Descendants(ns + "sheetData").Elements(ns + "row"))
        {
            var celdas = new SortedDictionary<int, string>();
            foreach (var celda in fila.Elements(ns + "c"))
            {
                string referencia = (string?)celda.Attribute("r") ?? "A1";
                int columna = IndiceColumna(referencia);
                string tipo = (string?)celda.Attribute("t") ?? "";
                string valor = tipo == "inlineStr"
                    ? string.Concat(celda.Descendants(ns + "t").Select(t => t.Value))
                    : celda.Element(ns + "v")?.Value ?? "";
                if (tipo == "s" && int.TryParse(valor, out int indice) && indice >= 0 && indice < compartidas.Count)
                    valor = compartidas[indice];
                celdas[columna] = valor;
            }
            int max = celdas.Count == 0 ? -1 : celdas.Keys.Max();
            var valores = Enumerable.Repeat("", max + 1).ToList();
            foreach (var celda in celdas) valores[celda.Key] = celda.Value;
            filas.Add(valores);
        }
        return filas;
    }

    private static XDocument LeerXml(ZipArchive archivo, string ruta)
    {
        var entrada = archivo.GetEntry(ruta) ?? throw new InvalidDataException($"El archivo de Excel no contiene {ruta}.");
        using var stream = entrada.Open();
        return XDocument.Load(stream);
    }

    private static string NormalizarRutaZip(string ruta)
    {
        var partes = new List<string>();
        foreach (string parte in ruta.Replace('\\', '/').Split('/'))
        {
            if (parte == "..") { if (partes.Count > 0) partes.RemoveAt(partes.Count - 1); }
            else if (parte != "." && parte.Length > 0) partes.Add(parte);
        }
        return string.Join('/', partes);
    }

    private static int IndiceColumna(string referencia)
    {
        int indice = 0;
        foreach (char c in referencia.TakeWhile(char.IsLetter)) indice = indice * 26 + char.ToUpperInvariant(c) - 'A' + 1;
        return Math.Max(0, indice - 1);
    }

    private static string Obtener(IReadOnlyList<string> fila, int indice) =>
        indice >= 0 && indice < fila.Count ? fila[indice] : "";

    private static bool LeerFecha(string valor, out DateTime fecha)
    {
        if (double.TryParse(valor, NumberStyles.Float, CultureInfo.InvariantCulture, out double serial) && serial > 20000 && serial < 80000)
        {
            fecha = DateTime.FromOADate(serial);
            return true;
        }
        string[] formatos = { "dd/MM/yyyy", "d/M/yyyy", "dd-MM-yyyy", "d-M-yyyy", "yyyy-MM-dd", "M/d/yyyy", "MM/dd/yyyy", "dd/MMM/yyyy", "d/MMM/yyyy" };
        return DateTime.TryParseExact(valor.Trim(), formatos, CultureInfo.GetCultureInfo("es-MX"), DateTimeStyles.AllowWhiteSpaces, out fecha) ||
               DateTime.TryParse(valor, CultureInfo.GetCultureInfo("es-MX"), DateTimeStyles.AllowWhiteSpaces, out fecha);
    }

    private static decimal LeerImporte(string valor)
    {
        string limpio = Regex.Replace(valor.Trim(), @"[^0-9,\.\-\(\)]", "");
        if (limpio.Length == 0) return 0m;
        bool negativo = limpio.StartsWith('(') && limpio.EndsWith(')') || limpio.StartsWith('-');
        limpio = limpio.Trim('(', ')', '-');
        if (limpio.Contains(',') && limpio.Contains('.')) limpio = limpio.Replace(",", "");
        else if (limpio.Contains(',') && limpio.LastIndexOf(',') == limpio.Length - 3) limpio = limpio.Replace(',', '.');
        else limpio = limpio.Replace(",", "");
        return decimal.TryParse(limpio, NumberStyles.Number, CultureInfo.InvariantCulture, out var importe)
            ? negativo ? -importe : importe
            : 0m;
    }

    private static string Normalizar(string valor)
    {
        string descompuesto = valor.Trim().ToLowerInvariant().Normalize(System.Text.NormalizationForm.FormD);
        var chars = descompuesto.Where(c => CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark && char.IsLetterOrDigit(c));
        return new string(chars.ToArray());
    }
}
