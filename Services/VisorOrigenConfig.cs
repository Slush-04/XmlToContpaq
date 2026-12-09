namespace XmlToContpaqi;

/// <summary>
/// Preferencias del Visor XML: de donde salen los comprobantes (carpeta del proyecto
/// o una empresa del ADD) y que empresas del ADD aparecen como favoritas.
///
/// Se guarda en la tabla de configuracion para no tener que consultar el ADD al abrir
/// el visor: las favoritas se guardan como lineas "guid|nombre|rfc".
/// </summary>
public static class VisorOrigenConfig
{
    public const string OrigenCarpeta = "carpeta";
    public const string OrigenCarpetasConfiguradas = "carpetas_configuradas";

    private const string ClaveOrigen = "xml_origen";
    private const string ClaveFavoritas = "add_empresas_favoritas";
    private const string ClaveEmpresaAdd = "add_empresa_guid";

    /// <summary>"carpeta" o el GUID de una empresa favorita del ADD.</summary>
    public static string Origen
    {
        get
        {
            try { return (DbService.ObtenerConfig(ClaveOrigen, OrigenCarpeta) ?? "").Trim(); }
            catch { return OrigenCarpeta; }
        }
    }

    public static bool EsCarpeta => Origen.Length == 0 ||
        Origen.Equals(OrigenCarpeta, StringComparison.OrdinalIgnoreCase) ||
        Origen.Equals(OrigenCarpetasConfiguradas, StringComparison.OrdinalIgnoreCase);

    public static string EmpresaGuidSeleccionada => EsCarpeta ? "" : Origen;

    public static void GuardarOrigen(string origen)
    {
        string valor = string.IsNullOrWhiteSpace(origen) ? OrigenCarpeta : origen.Trim();
        try
        {
            DbService.GuardarConfig(ClaveOrigen, valor);
            if (!valor.Equals(OrigenCarpeta, StringComparison.OrdinalIgnoreCase) &&
                !valor.Equals(OrigenCarpetasConfiguradas, StringComparison.OrdinalIgnoreCase))
                DbService.GuardarConfig(ClaveEmpresaAdd, valor);
        }
        catch { }
    }

    /// <summary>Empresas del ADD marcadas como favoritas (sin consultar el servidor).</summary>
    public static List<AddEmpresa> Favoritas
    {
        get
        {
            var lista = new List<AddEmpresa>();
            string guardadas;
            try { guardadas = DbService.ObtenerConfig(ClaveFavoritas, ""); }
            catch { return lista; }

            var vistos = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string linea in (guardadas ?? "").Replace("\r", "").Split('\n'))
            {
                string texto = linea.Trim();
                if (texto.Length == 0) continue;

                string[] partes = texto.Split('|');
                string guid = partes[0].Trim();
                if (guid.Length == 0 || !vistos.Add(guid)) continue;

                lista.Add(new AddEmpresa
                {
                    Guid = guid,
                    Nombre = partes.Length > 1 && partes[1].Trim().Length > 0 ? partes[1].Trim() : guid,
                    Rfc = partes.Length > 2 ? partes[2].Trim() : ""
                });
            }

            return lista;
        }
    }

    public static void GuardarFavoritas(IEnumerable<AddEmpresa> empresas)
    {
        var lineas = new List<string>();
        var vistos = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var e in empresas ?? Enumerable.Empty<AddEmpresa>())
        {
            string guid = (e.Guid ?? "").Trim();
            if (guid.Length == 0 || !vistos.Add(guid)) continue;
            lineas.Add($"{guid}|{(e.Nombre ?? "").Trim()}|{(e.Rfc ?? "").Trim()}");
        }

        try { DbService.GuardarConfig(ClaveFavoritas, string.Join("\n", lineas)); } catch { }
    }

    public static AddEmpresa? BuscarFavorita(string guid) =>
        Favoritas.FirstOrDefault(e => e.Guid.Equals(guid, StringComparison.OrdinalIgnoreCase));

    private static List<AddEmpresa>? _catalogoAdd;
    private static readonly SemaphoreSlim _catalogoCandado = new(1, 1);

    /// <summary>
    /// Empresas con documentos que reporta el ADD. Se consulta una sola vez por sesión
    /// para no repetir el listado al abrir Configuración, el Visor y los favoritos.
    /// Con <paramref name="refrescar"/> se vuelve a preguntar al servidor.
    /// </summary>
    public static async Task<List<AddEmpresa>> CatalogoAddAsync(
        bool refrescar = false,
        CancellationToken ct = default)
    {
        if (!refrescar && _catalogoAdd != null) return _catalogoAdd;

        await _catalogoCandado.WaitAsync(ct);
        try
        {
            if (!refrescar && _catalogoAdd != null) return _catalogoAdd;
            _catalogoAdd = await AddMetadataService.ListarEmpresasAsync(false, ct);
            return _catalogoAdd;
        }
        finally
        {
            _catalogoCandado.Release();
        }
    }
}
