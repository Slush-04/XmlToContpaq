namespace XmlToContpaqi;

/// <summary>Preferencias persistentes para los campos de referencia y concepto del Contabilizador.</summary>
public static class PreferenciasContabilizador
{
    public const string ReferenciaFolioXml = "folio_xml";
    public const string ReferenciaPrefijoFolio = "prefijo_folio_xml";
    public const string ReferenciaManual = "manual";

    public const string ConceptoXml = "concepto_xml";
    public const string ConceptoPrefijoXml = "prefijo_concepto_xml";
    public const string ConceptoProveedorFolio = "proveedor_folio";
    public const string ConceptoManual = "manual";

    public static string ModoReferencia => Leer("conta_referencia_modo", ReferenciaFolioXml,
        ReferenciaFolioXml, ReferenciaPrefijoFolio, ReferenciaManual);

    public static string PrefijoReferencia => DbService.ObtenerConfig("conta_referencia_prefijo", "");

    public static string ModoConcepto => Leer("conta_concepto_modo", ConceptoProveedorFolio,
        ConceptoXml, ConceptoPrefijoXml, ConceptoProveedorFolio, ConceptoManual);

    public static string PrefijoConcepto => DbService.ObtenerConfig("conta_concepto_prefijo", "");

    private static string Leer(string clave, string defecto, params string[] permitidos)
    {
        string valor = DbService.ObtenerConfig(clave, defecto);
        return permitidos.Contains(valor, StringComparer.OrdinalIgnoreCase) ? valor : defecto;
    }
}
