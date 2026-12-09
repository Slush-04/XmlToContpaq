namespace XmlToContpaqi;

/// <summary>Rutas elegidas por el cliente desde Configuración y Base de datos.</summary>
public static class ConfiguracionRutas
{
    private const string ClaveCarpetasVisor = "xml_visor_carpetas";
    private const string ClaveCarpetaSalida = "carpeta_salida";
    private const string ClavePdfBanco = "conciliacion_pdf";
    private const string ClaveAuxiliar = "conciliacion_auxiliar";
    private const string ClaveXmlPlantilla = "plantilla_xml_repeticiones";

    public static List<string> CarpetasVisor => LeerLista(ClaveCarpetasVisor);
    public static void GuardarCarpetasVisor(IEnumerable<string> rutas) =>
        DbService.GuardarConfig(ClaveCarpetasVisor, string.Join("\n", rutas.Distinct(StringComparer.OrdinalIgnoreCase)));

    public static string CarpetaSalida => DbService.ObtenerConfig(ClaveCarpetaSalida, SesionCliente.CarpetaSalidaSugerida);
    public static void GuardarCarpetaSalida(string ruta) => DbService.GuardarConfig(ClaveCarpetaSalida, ruta);

    public static string PdfBanco => DbService.ObtenerConfig(ClavePdfBanco, "");
    public static void GuardarPdfBanco(string ruta) => DbService.GuardarConfig(ClavePdfBanco, ruta);

    public static string Auxiliar => DbService.ObtenerConfig(ClaveAuxiliar, "");
    public static void GuardarAuxiliar(string ruta) => DbService.GuardarConfig(ClaveAuxiliar, ruta);

    public static List<string> XmlPlantilla => LeerLista(ClaveXmlPlantilla);
    public static void GuardarXmlPlantilla(IEnumerable<string> rutas) =>
        DbService.GuardarConfig(ClaveXmlPlantilla, string.Join("\n", rutas));

    private static List<string> LeerLista(string clave) =>
        DbService.ObtenerConfig(clave, "").Replace("\r", "").Split('\n', StringSplitOptions.RemoveEmptyEntries)
            .Select(x => x.Trim()).Where(x => x.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase).ToList();

    /// <summary>Evita sobrescribir un archivo anterior al exportar sin diálogo de destino.</summary>
    public static string NuevaRutaSalida(string nombreBase, string extension)
    {
        string carpeta = CarpetaSalida;
        if (!Directory.Exists(carpeta))
            throw new DirectoryNotFoundException($"La carpeta de salida no está disponible: {carpeta}. Revísala en Configuración y Base de datos.");

        string nombre = $"{nombreBase}_{DateTime.Now:yyyyMMdd_HHmmss}";
        string ruta = Path.Combine(carpeta, nombre + extension);
        int sufijo = 2;
        while (File.Exists(ruta)) ruta = Path.Combine(carpeta, $"{nombre}_{sufijo++}{extension}");
        return ruta;
    }
}
