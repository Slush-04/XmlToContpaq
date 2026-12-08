using System.Diagnostics;
using System.Globalization;
using System.Text;
using System.Text.Json;

namespace XmlToContpaqi;

/// <summary>Empresa (indice) del ADD tal como la devuelve el listado del SACI.</summary>
public sealed record AddEmpresa
{
    public int Numero { get; init; }
    public string Nombre { get; init; } = "";
    public string Rfc { get; init; } = "";
    public int Docs { get; init; }
    public string Guid { get; init; } = "";

    public override string ToString() =>
        $"{Numero,3} · {Nombre} · {Rfc} · {Docs} docs · {Guid[..Math.Min(8, Guid.Length)]}";
}

/// <summary>Un renglon a procesar contra el ADD.</summary>
public sealed class AddTrabajo
{
    public string Uuid { get; init; } = "";
    public string SerieFolio { get; init; } = "";
    public string Referencia { get; init; } = "C";

    /// <summary>Observacion a escribir. Si esta vacia se usa la del modo (PROVISION/TRANSFERENCIA).</summary>
    public string Observacion { get; init; } = "";
}

/// <summary>Documento (CFDI) ya cargado en una empresa del ADD.</summary>
public sealed record AddDocumento
{
    public string Uuid { get; init; } = "";
    public string GuidDocument { get; init; } = "";
    public string FechaTexto { get; init; } = "";
    public DateTime? Fecha { get; init; }
    public string Serie { get; init; } = "";
    public string Folio { get; init; } = "";
    public string Total { get; init; } = "";
    public string TipoComprobante { get; init; } = "";
    public string RfcEmisor { get; init; } = "";
    public string NombreEmisor { get; init; } = "";
    public string RfcReceptor { get; init; } = "";
    public string NombreReceptor { get; init; } = "";
    public string Referencia { get; init; } = "";
    public string Observacion { get; init; } = "";

    public string SerieFolio =>
        string.IsNullOrWhiteSpace(Serie) ? Folio : (string.IsNullOrWhiteSpace(Folio) ? Serie : $"{Serie}-{Folio}");
}

/// <summary>Resultado de listar documentos de una empresa del ADD.</summary>
public sealed record AddListado
{
    public List<AddDocumento> Documentos { get; init; } = new();
    public bool Incompleto { get; init; }
    public bool Truncado { get; init; }
    public string Mensaje { get; init; } = "";
}

/// <summary>Resultado de un UUID despues de consultar o escribir en el ADD.</summary>
public sealed record AddResultado
{
    public string Uuid { get; init; } = "";
    public string GuidDocument { get; init; } = "";
    public string Empresa { get; init; } = "";
    public string EmpresaGuid { get; init; } = "";
    public string Referencia { get; init; } = "";
    public string Observacion { get; init; } = "";
    public string ReferenciaLeida { get; init; } = "";
    public string ObservacionLeida { get; init; } = "";
    public string Estatus { get; init; } = "";
    public string Estado { get; init; } = "";
    public string Mensaje { get; init; } = "";
}

public sealed class AddMetadataException : Exception
{
    public AddMetadataException(string mensaje) : base(mensaje) { }
    public AddMetadataException(string mensaje, Exception interna) : base(mensaje, interna) { }
}

/// <summary>
/// Puente entre la app (.NET 8) y el SACI del ADD (.NET Framework).
///
/// Las DLL del SACI son binarios .NET Framework y no se pueden referenciar desde
/// net8.0. Por eso se usa el script ya validado contra el servidor real
/// (tools\ActualizarMetadatosADD.ps1), que se ejecuta con Windows PowerShell 5.1
/// y devuelve un JSON con el resultado.
/// </summary>
public static class AddMetadataService
{
    public const string ReferenciaPorDefecto = "C";
    public const string ObservacionProvision = "PROVISION";
    public const string ObservacionTransferencia = "TRANSFERENCIA";

    private static readonly JsonDocumentOptions OpcionesJson = new()
    {
        AllowTrailingCommas = true,
        CommentHandling = JsonCommentHandling.Skip
    };

    public static string? RutaScript => BuscarScript();

    /// <summary>Lista las empresas (indices) del ADD. Solo las que tienen documentos por defecto.</summary>
    public static async Task<List<AddEmpresa>> ListarEmpresasAsync(
        bool incluirVacias = false,
        CancellationToken ct = default)
    {
        var args = new List<string> { "-ListarEmpresas" };
        if (incluirVacias) args.Add("-IncluirVacias");

        using var doc = await EjecutarAsync(args, ct);
        var lista = new List<AddEmpresa>();

        if (doc.RootElement.TryGetProperty("empresas", out var arr) && arr.ValueKind == JsonValueKind.Array)
        {
            foreach (var e in arr.EnumerateArray())
            {
                lista.Add(new AddEmpresa
                {
                    Numero = LeerInt(e, "numero"),
                    Nombre = LeerTexto(e, "nombre"),
                    Rfc = LeerTexto(e, "rfc"),
                    Docs = LeerInt(e, "docs"),
                    Guid = LeerTexto(e, "guid")
                });
            }
        }

        return lista;
    }

    /// <summary>
    /// Lista los documentos (CFDI) de una empresa del ADD, del mas reciente al mas antiguo.
    /// Si se indica desde/hasta se filtra por fecha.
    /// </summary>
    public static async Task<AddListado> ListarDocumentosAsync(
        string empresaGuid,
        DateTime? desde = null,
        DateTime? hasta = null,
        int maxDocumentos = 2000,
        int tiempoMaxSeg = 180,
        CancellationToken ct = default)
    {
        if (string.IsNullOrWhiteSpace(empresaGuid))
            throw new AddMetadataException("Selecciona primero la empresa del ADD.");

        var args = new List<string>
        {
            "-ListarDocumentos",
            "-EmpresaGuid", empresaGuid.Trim(),
            "-MaxRows", Math.Max(1, maxDocumentos).ToString(CultureInfo.InvariantCulture),
            "-TiempoMaxSeg", Math.Max(30, tiempoMaxSeg).ToString(CultureInfo.InvariantCulture)
        };
        if (desde.HasValue) { args.Add("-Desde"); args.Add(desde.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)); }
        if (hasta.HasValue) { args.Add("-Hasta"); args.Add(hasta.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)); }

        using var doc = await EjecutarAsync(args, ct);
        var lista = new List<AddDocumento>();

        if (doc.RootElement.TryGetProperty("documentos", out var arr) && arr.ValueKind == JsonValueKind.Array)
        {
            foreach (var e in arr.EnumerateArray())
            {
                string fechaTexto = LeerTexto(e, "fecha");
                DateTime? fecha = DateTime.TryParse(fechaTexto, CultureInfo.InvariantCulture,
                    DateTimeStyles.None, out var f) ? f : null;

                lista.Add(new AddDocumento
                {
                    Uuid = LeerTexto(e, "uuid"),
                    GuidDocument = LeerTexto(e, "guidDocument"),
                    FechaTexto = fechaTexto,
                    Fecha = fecha,
                    Serie = LeerTexto(e, "serie"),
                    Folio = LeerTexto(e, "folio"),
                    Total = LeerTexto(e, "total"),
                    TipoComprobante = LeerTexto(e, "tipo"),
                    RfcEmisor = LeerTexto(e, "rfcEmisor"),
                    NombreEmisor = LeerTexto(e, "nombreEmisor"),
                    RfcReceptor = LeerTexto(e, "rfcReceptor"),
                    NombreReceptor = LeerTexto(e, "nombreReceptor"),
                    Referencia = LeerTexto(e, "referencia"),
                    Observacion = LeerTexto(e, "observacion")
                });
            }
        }

        return new AddListado
        {
            Documentos = lista,
            Incompleto = LeerBool(doc.RootElement, "incompleto"),
            Truncado = LeerBool(doc.RootElement, "truncado"),
            Mensaje = LeerTexto(doc.RootElement, "mensaje")
        };
    }

    /// <summary>
    /// Descarga el XML completo de documentos del ADD (por GuidDocument) para leer
    /// importes/impuestos reales y poder contabilizarlos.
    /// </summary>
    public static async Task<Dictionary<string, string>> ObtenerXmlsAsync(
        string empresaGuid,
        IReadOnlyList<string> guidsDocumento,
        CancellationToken ct = default)
    {
        var resultado = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (string.IsNullOrWhiteSpace(empresaGuid) || guidsDocumento == null || guidsDocumento.Count == 0)
            return resultado;

        var limpios = guidsDocumento
            .Where(g => !string.IsNullOrWhiteSpace(g))
            .Select(g => g.Trim())
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();
        if (limpios.Count == 0) return resultado;

        var args = new List<string>
        {
            "-ObtenerXmls",
            "-EmpresaGuid", empresaGuid.Trim(),
            "-GuidDocuments", string.Join(",", limpios)
        };

        using var doc = await EjecutarAsync(args, ct);
        if (doc.RootElement.TryGetProperty("documentos", out var arr) && arr.ValueKind == JsonValueKind.Array)
        {
            foreach (var e in arr.EnumerateArray())
            {
                string guid = LeerTexto(e, "guidDocument");
                string xml = LeerTexto(e, "xml");
                if (guid.Length > 0 && xml.Length > 0) resultado[guid] = xml;
            }
        }

        return resultado;
    }

    /// <summary>
    /// Consulta o escribe Referencia/Observacion de una lista de UUID dentro de una empresa.
    /// Con <paramref name="soloLectura"/> = true no escribe nada (solo reporta el estado actual).
    /// </summary>
    public static async Task<List<AddResultado>> ProcesarAsync(
        IReadOnlyList<AddTrabajo> trabajos,
        string empresaGuid,
        bool transferencia,
        bool soloLectura,
        CancellationToken ct = default)
    {
        if (trabajos == null || trabajos.Count == 0) return new List<AddResultado>();
        if (string.IsNullOrWhiteSpace(empresaGuid))
            throw new AddMetadataException("Selecciona primero la empresa del ADD.");

        string csv = Path.Combine(Path.GetTempPath(), $"addmeta_{Guid.NewGuid():N}.csv");
        try
        {
            var sb = new StringBuilder();
            sb.AppendLine("UUID;Referencia;Observacion");

            foreach (var t in trabajos)
            {
                string uuid = (t.Uuid ?? "").Trim();
                if (uuid.Length == 0) continue;

                string referencia = string.IsNullOrWhiteSpace(t.Referencia)
                    ? ReferenciaPorDefecto
                    : t.Referencia.Trim();
                string observacion = !string.IsNullOrWhiteSpace(t.Observacion)
                    ? t.Observacion.Trim()
                    : (transferencia ? ObservacionTransferencia : ObservacionProvision);

                sb.Append(EscaparCsv(uuid)).Append(';')
                  .Append(EscaparCsv(referencia)).Append(';')
                  .Append(EscaparCsv(observacion)).AppendLine();
            }

            await File.WriteAllTextAsync(csv, sb.ToString(), new UTF8Encoding(true), ct);

            var args = new List<string>
            {
                "-Csv", csv,
                "-Empresas", empresaGuid.Trim(),
                "-NoInteractivo",
                "-Modo", transferencia ? "Transferencia" : "Provision"
            };
            if (soloLectura) args.Add("-SoloDiagnostico");

            using var doc = await EjecutarAsync(args, ct);
            var lista = new List<AddResultado>();

            if (doc.RootElement.TryGetProperty("resultados", out var arr) && arr.ValueKind == JsonValueKind.Array)
            {
                foreach (var e in arr.EnumerateArray())
                {
                    var r = new AddResultado
                    {
                        Uuid = LeerTexto(e, "UUID"),
                        GuidDocument = LeerTexto(e, "GuidDocument"),
                        Empresa = LeerTexto(e, "Empresa"),
                        EmpresaGuid = LeerTexto(e, "EmpresaGuid"),
                        Referencia = LeerTexto(e, "Referencia"),
                        Observacion = LeerTexto(e, "Observacion"),
                        ReferenciaLeida = LeerTexto(e, "ReferenciaLeida"),
                        ObservacionLeida = LeerTexto(e, "ObservacionLeida"),
                        Estatus = LeerTexto(e, "Estatus"),
                        Estado = LeerTexto(e, "Estado"),
                        Mensaje = LeerTexto(e, "Mensaje")
                    };

                    // En modo lectura el script reporta SIMULADO; para la UI es una consulta.
                    if (soloLectura && r.Estado == "SIMULADO")
                        r = r with { Estado = "CONSULTADO" };

                    lista.Add(r);
                }
            }

            return lista;
        }
        finally
        {
            try { File.Delete(csv); } catch { }
        }
    }

    // -----------------------------------------------------------------------
    // Ejecucion del script
    // -----------------------------------------------------------------------

    private static async Task<JsonDocument> EjecutarAsync(
        IReadOnlyList<string> argumentos,
        CancellationToken ct)
    {
        string script = BuscarScript()
            ?? throw new AddMetadataException(
                "No se encontró tools\\ActualizarMetadatosADD.ps1 junto a la aplicación. " +
                "Copia la carpeta tools al lado de XmlToContpaqi.exe.");

        string jsonPath = Path.Combine(Path.GetTempPath(), $"addmeta_{Guid.NewGuid():N}.json");

        var psi = new ProcessStartInfo
        {
            FileName = RutaPowerShell(),
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            StandardOutputEncoding = Encoding.UTF8,
            StandardErrorEncoding = Encoding.UTF8,
            WorkingDirectory = Path.GetDirectoryName(script) ?? AppContext.BaseDirectory
        };

        psi.ArgumentList.Add("-NoProfile");
        psi.ArgumentList.Add("-ExecutionPolicy");
        psi.ArgumentList.Add("Bypass");
        psi.ArgumentList.Add("-File");
        psi.ArgumentList.Add(script);

        foreach (string a in argumentos) psi.ArgumentList.Add(a);

        psi.ArgumentList.Add("-JsonOut");
        psi.ArgumentList.Add(jsonPath);

        try
        {
            using var proceso = new Process { StartInfo = psi };

            try
            {
                proceso.Start();
            }
            catch (Exception ex)
            {
                throw new AddMetadataException(
                    "No se pudo iniciar Windows PowerShell. " + ex.Message, ex);
            }

            var tSalida = proceso.StandardOutput.ReadToEndAsync(ct);
            var tError = proceso.StandardError.ReadToEndAsync(ct);

            try
            {
                await proceso.WaitForExitAsync(ct);
            }
            catch (OperationCanceledException)
            {
                try { proceso.Kill(entireProcessTree: true); } catch { }
                throw;
            }

            string stdout = await tSalida;
            string stderr = await tError;

            // El script escribe el JSON incluso cuando falla (trap en PowerShell).
            if (File.Exists(jsonPath))
            {
                string json = await File.ReadAllTextAsync(jsonPath, ct);
                if (!string.IsNullOrWhiteSpace(json))
                {
                    JsonDocument doc;
                    try
                    {
                        doc = JsonDocument.Parse(json, OpcionesJson);
                    }
                    catch (JsonException)
                    {
                        doc = null!;
                    }

                    if (doc != null)
                    {
                        if (doc.RootElement.TryGetProperty("ok", out var ok) &&
                            ok.ValueKind == JsonValueKind.False)
                        {
                            string error = LeerTexto(doc.RootElement, "error");
                            doc.Dispose();
                            throw new AddMetadataException(
                                string.IsNullOrWhiteSpace(error)
                                    ? "El proceso del ADD reportó un error."
                                    : error);
                        }

                        return doc;
                    }
                }
            }

            throw new AddMetadataException(
                MensajeDeFallo(proceso.ExitCode, stderr, stdout));
        }
        finally
        {
            try { if (File.Exists(jsonPath)) File.Delete(jsonPath); } catch { }
        }
    }

    private static string RutaPowerShell()
    {
        string candidato = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.System),
            "WindowsPowerShell", "v1.0", "powershell.exe");
        return File.Exists(candidato) ? candidato : "powershell.exe";
    }

    private static string? BuscarScript()
    {
        var candidatos = new List<string>();

        string? desdeEntorno = Environment.GetEnvironmentVariable("XMLTOCONTAQI_ADD_SCRIPT");
        if (!string.IsNullOrWhiteSpace(desdeEntorno)) candidatos.Add(desdeEntorno);

        string baseDir = AppContext.BaseDirectory;
        candidatos.Add(Path.Combine(baseDir, "tools", "ActualizarMetadatosADD.ps1"));

        // Al depurar se corre desde bin\Debug\net8.0-windows; subir hasta la raiz del proyecto.
        var dir = new DirectoryInfo(baseDir);
        for (int i = 0; i < 6 && dir != null; i++, dir = dir.Parent)
            candidatos.Add(Path.Combine(dir.FullName, "tools", "ActualizarMetadatosADD.ps1"));

        return candidatos.FirstOrDefault(File.Exists);
    }

    private static string MensajeDeFallo(int codigo, string stderr, string stdout)
    {
        string detalle = LimpiarError(stderr);
        if (detalle.Length == 0) detalle = LimpiarError(stdout);

        if (detalle.Length == 0)
            return $"El proceso del ADD terminó con código {codigo} sin detalle.";

        return detalle;
    }

    private static string LimpiarError(string texto)
    {
        if (string.IsNullOrWhiteSpace(texto)) return "";

        var lineas = texto.Replace("\r", "").Split('\n')
            .Select(l => l.Trim())
            .Where(l => l.Length > 0)
            .Where(l => !l.StartsWith("En l", StringComparison.OrdinalIgnoreCase))
            .Where(l => !l.StartsWith("+", StringComparison.Ordinal))
            .Where(l => !l.StartsWith("CategoryInfo", StringComparison.OrdinalIgnoreCase))
            .Where(l => !l.StartsWith("FullyQualifiedErrorId", StringComparison.OrdinalIgnoreCase));

        string limpio = string.Join(" ", lineas);
        return limpio.Length > 700 ? limpio[..700] + "..." : limpio;
    }

    // -----------------------------------------------------------------------
    // Utilidades
    // -----------------------------------------------------------------------

    private static string EscaparCsv(string valor)
    {
        if (valor.IndexOfAny(new[] { ';', '"', '\r', '\n' }) < 0) return valor;
        return "\"" + valor.Replace("\"", "\"\"") + "\"";
    }

    private static string LeerTexto(JsonElement e, string propiedad)
    {
        if (!e.TryGetProperty(propiedad, out var v)) return "";

        return v.ValueKind switch
        {
            JsonValueKind.String => v.GetString() ?? "",
            JsonValueKind.Number => v.GetRawText(),
            JsonValueKind.True => "true",
            JsonValueKind.False => "false",
            _ => ""
        };
    }

    private static int LeerInt(JsonElement e, string propiedad)
    {
        if (!e.TryGetProperty(propiedad, out var v)) return 0;
        if (v.ValueKind == JsonValueKind.Number && v.TryGetInt32(out int n)) return n;
        return int.TryParse(LeerTexto(e, propiedad), out int p) ? p : 0;
    }

    private static bool LeerBool(JsonElement e, string propiedad)
    {
        if (!e.TryGetProperty(propiedad, out var v)) return false;
        if (v.ValueKind == JsonValueKind.True) return true;
        if (v.ValueKind == JsonValueKind.False) return false;
        return bool.TryParse(LeerTexto(e, propiedad), out bool b) && b;
    }
}
