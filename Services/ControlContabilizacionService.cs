namespace XmlToContpaqi;

/// <summary>Resultado del cruce entre un CFDI del ADD y lo contabilizado/exportado en esta app.</summary>
public sealed class FilaControlContabilizacion
{
    public string Uuid { get; set; } = "";
    public string GuidDocument { get; set; } = "";
    public DateTime? Fecha { get; set; }
    public string FechaTexto { get; set; } = "";
    public string SerieFolio { get; set; } = "";
    public string Tipo { get; set; } = "";
    public string RfcEmisor { get; set; } = "";
    public string NombreEmisor { get; set; } = "";
    public string RfcReceptor { get; set; } = "";
    public string NombreReceptor { get; set; } = "";
    public string Total { get; set; } = "";
    public string Referencia { get; set; } = "";
    public string Observacion { get; set; } = "";

    /// <summary>Pendiente, Exportado, Contabilizado o Sin UUID.</summary>
    public string Estado { get; set; } = "";

    /// <summary>Completa, Sin referencia, Sin observación o Sin metadatos.</summary>
    public string Metadatos { get; set; } = "";

    /// <summary>Asientos de esta app que incluyen el UUID (folio y periodo).</summary>
    public string Asiento { get; set; } = "";

    /// <summary>Última exportación a TXT registrada para el UUID.</summary>
    public string Exportacion { get; set; } = "";

    public string Detalle { get; set; } = "";

    public int VecesEnAdd { get; set; }
    public int VecesAsiento { get; set; }
    public int VecesExportado { get; set; }

    public bool TieneAsiento => VecesAsiento > 0;
    public bool TieneExportacion => VecesExportado > 0;
    public bool Duplicado => VecesEnAdd > 1 || VecesAsiento > 1 || VecesExportado > 1;
    public bool MetadatosCompletos =>
        !string.IsNullOrWhiteSpace(Referencia) && !string.IsNullOrWhiteSpace(Observacion);
}

/// <summary>
/// Control de contabilización por UUID: cruza los CFDI listados del ADD con los
/// asientos guardados y las exportaciones a TXT de esta aplicación.
///
/// No consulta pólizas de CONTPAQi ni necesita credenciales de SQL: solo compara
/// contra el historial local del cliente activo.
/// </summary>
public static class ControlContabilizacionService
{
    public const string EstadoPendiente = "Pendiente";
    public const string EstadoExportado = "Exportado";
    public const string EstadoContabilizado = "Contabilizado";
    public const string EstadoSinUuid = "Sin UUID";

    public static List<FilaControlContabilizacion> Analizar(IReadOnlyList<AddDocumento> documentos)
    {
        return Analizar(
            documentos,
            DbService.ObtenerMapaAsientosPorUuid(),
            DbService.ObtenerMapaExportacionesPorUuid());
    }

    public static List<FilaControlContabilizacion> Analizar(
        IReadOnlyList<AddDocumento> documentos,
        IReadOnlyDictionary<string, List<UsoAsientoXml>> asientos,
        IReadOnlyDictionary<string, List<UsoExportacionXml>> exportaciones)
    {
        var filas = new List<FilaControlContabilizacion>(documentos.Count);

        var vecesEnAdd = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (var doc in documentos)
        {
            string uuid = NormalizarUuid(doc.Uuid);
            if (uuid.Length == 0) continue;
            vecesEnAdd[uuid] = vecesEnAdd.TryGetValue(uuid, out int n) ? n + 1 : 1;
        }

        foreach (var doc in documentos)
        {
            string uuid = NormalizarUuid(doc.Uuid);
            var fila = new FilaControlContabilizacion
            {
                Uuid = uuid.Length == 0 ? (doc.Uuid ?? "").Trim() : uuid,
                GuidDocument = doc.GuidDocument ?? "",
                Fecha = doc.Fecha,
                FechaTexto = doc.FechaTexto ?? "",
                SerieFolio = doc.SerieFolio ?? "",
                Tipo = doc.TipoComprobante ?? "",
                RfcEmisor = doc.RfcEmisor ?? "",
                NombreEmisor = doc.NombreEmisor ?? "",
                RfcReceptor = doc.RfcReceptor ?? "",
                NombreReceptor = doc.NombreReceptor ?? "",
                Total = doc.Total ?? "",
                Referencia = (doc.Referencia ?? "").Trim(),
                Observacion = (doc.Observacion ?? "").Trim()
            };

            if (uuid.Length == 0)
            {
                fila.Estado = EstadoSinUuid;
                fila.Metadatos = "Sin metadatos";
                fila.Detalle = "El documento del ADD no expone UUID.";
                filas.Add(fila);
                continue;
            }

            fila.VecesEnAdd = vecesEnAdd.TryGetValue(uuid, out int veces) ? veces : 1;

            var usosAsiento = asientos.TryGetValue(uuid, out var a) ? a : new List<UsoAsientoXml>();
            var usosExportacion = exportaciones.TryGetValue(uuid, out var e) ? e : new List<UsoExportacionXml>();

            fila.VecesAsiento = usosAsiento.Count;
            fila.VecesExportado = usosExportacion.Count;
            fila.Asiento = ResumirAsientos(usosAsiento);
            fila.Exportacion = ResumirExportacion(usosExportacion);
            fila.Metadatos = DescribirMetadatos(fila.Referencia, fila.Observacion);

            if (fila.TieneAsiento)
                fila.Estado = EstadoContabilizado;
            else if (fila.TieneExportacion)
                fila.Estado = EstadoExportado;
            else
                fila.Estado = EstadoPendiente;

            fila.Detalle = ConstruirDetalle(fila);
            filas.Add(fila);
        }

        // Primero lo que requiere atención; dentro de cada estado, lo más reciente.
        return filas
            .OrderBy(f => Prioridad(f.Estado))
            .ThenByDescending(f => f.Fecha ?? DateTime.MinValue)
            .ThenBy(f => f.SerieFolio, StringComparer.OrdinalIgnoreCase)
            .ToList();
    }

    public static int Prioridad(string estado) => estado switch
    {
        EstadoSinUuid => 0,
        EstadoPendiente => 0,
        EstadoExportado => 1,
        _ => 2
    };

    private static string ConstruirDetalle(FilaControlContabilizacion fila)
    {
        var partes = new List<string>();

        if (fila.VecesEnAdd > 1)
            partes.Add($"UUID repetido en el ADD ({fila.VecesEnAdd} veces)");

        if (fila.VecesAsiento > 1)
            partes.Add($"Contabilizado en {fila.VecesAsiento} asientos");

        if (fila.VecesExportado > 1)
            partes.Add($"Exportado {fila.VecesExportado} veces a TXT");

        if (!fila.TieneAsiento && !fila.TieneExportacion)
            partes.Add("Sin asiento ni exportación en esta app");
        else if (fila.TieneAsiento && fila.TieneExportacion)
            partes.Add("Asiento y TXT registrados");

        if (!fila.MetadatosCompletos)
            partes.Add("Faltan metadatos en el ADD");

        return string.Join("; ", partes);
    }

    private static string DescribirMetadatos(string referencia, string observacion)
    {
        bool tieneRef = !string.IsNullOrWhiteSpace(referencia);
        bool tieneObs = !string.IsNullOrWhiteSpace(observacion);

        if (tieneRef && tieneObs) return "Completa";
        if (!tieneRef && !tieneObs) return "Sin metadatos";
        return tieneRef ? "Sin observación" : "Sin referencia";
    }

    private static string ResumirAsientos(IReadOnlyList<UsoAsientoXml> usos)
    {
        if (usos.Count == 0) return "";

        var partes = usos.Take(3).Select(u =>
        {
            string folio = string.IsNullOrWhiteSpace(u.Folio) ? $"#{u.AsientoId}" : u.Folio;
            string periodo = string.IsNullOrWhiteSpace(u.Periodo) ? "" : $" ({u.Periodo})";
            return folio + periodo;
        }).ToList();

        string texto = string.Join(" · ", partes);
        if (usos.Count > 3) texto += $" +{usos.Count - 3}";
        return texto;
    }

    private static string ResumirExportacion(IReadOnlyList<UsoExportacionXml> usos)
    {
        if (usos.Count == 0) return "";

        var ultima = usos
            .OrderByDescending(u => u.FechaExportacion, StringComparer.OrdinalIgnoreCase)
            .First();

        string archivo = Path.GetFileName(ultima.ArchivoTxt);
        string texto = archivo.Length > 0 ? archivo : ultima.FechaExportacion;
        if (usos.Count > 1) texto += $" ×{usos.Count}";
        return texto;
    }

    private static string NormalizarUuid(string? uuid) =>
        string.IsNullOrWhiteSpace(uuid) ? "" : uuid.Trim().ToUpperInvariant();
}
