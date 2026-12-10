using System.Globalization;

namespace XmlToContpaqi;

public sealed class CfdiConcepto
{
    public string ClaveProdServ { get; init; } = "";
    public string ClaveUnidad { get; init; } = "";
    public decimal Cantidad { get; init; } = 1m;
    public string Descripcion { get; init; } = "";
    public decimal ValorUnitario { get; init; } = 0m;
    public decimal Importe { get; init; } = 0m;
    public decimal Descuento { get; init; } = 0m;
}

public sealed class CfdiInfo
{
    public string SerieFolio { get; init; } = "";
    public string Serie { get; init; } = "";
    public string Folio { get; init; } = "";
    public string RutaXml { get; init; } = "";
    public string Uuid { get; init; } = "";
    public string TotalTexto { get; init; } = "0";
    public string SubTotalTexto { get; init; } = "0";
    public string ImpuestosTrasladados { get; init; } = "";

    /// <summary>Nombre del receptor (se conserva por compatibilidad con el código existente).</summary>
    public string Receptor { get; init; } = "";

    public string RfcEmisor { get; init; } = "";
    public string NombreEmisor { get; init; } = "";
    public string RfcReceptor { get; init; } = "";
    public string NombreReceptor { get; init; } = "";

    /// <summary>I = Ingreso, E = Egreso (nota de crédito), T = Traslado, P = Pago, N = Nómina.</summary>
    public string TipoComprobante { get; init; } = "";
    public string Moneda { get; init; } = "";
    public string MetodoPago { get; init; } = "";
    public string FormaPago { get; init; } = "";

    public DateTime? Fecha { get; init; }
    public DateTime? FechaPago { get; init; }

    public string Descripcion { get; init; } = "";
    public List<CfdiConcepto> Conceptos { get; init; } = new();

    public decimal Total => ParseDec(TotalTexto);
    public decimal SubTotal => ParseDec(SubTotalTexto);
    public decimal Iva =>
        !string.IsNullOrWhiteSpace(ImpuestosTrasladados)
            ? ParseDec(ImpuestosTrasladados)
            : Math.Round(Math.Max(0m, Total - SubTotal), 2);

    public string FechaTexto => Fecha?.ToString("dd/MM/yyyy") ?? "";

    public string TipoDescripcion => TipoComprobante.ToUpperInvariant() switch
    {
        "I" => "Ingreso",
        "E" => "Egreso",
        "T" => "Traslado",
        "P" => "Pago",
        "N" => "Nómina",
        "" => "",
        _ => TipoComprobante
    };

    /// <summary>Nombre del receptor, tolerando XML indexados antes de existir NombreReceptor.</summary>
    public string ReceptorMostrado =>
        !string.IsNullOrWhiteSpace(NombreReceptor) ? NombreReceptor : Receptor;

    private static decimal ParseDec(string s) =>
        decimal.TryParse((s ?? "").Replace(",", ""), NumberStyles.Any, CultureInfo.InvariantCulture, out var d) ? d : 0m;
}

public sealed class CuentaConfig
{
    public string Rfc { get; set; } = "";
    public string Banco { get; set; } = "";
    public string Ingreso { get; set; } = "";
    public string IVATrasladado { get; set; } = "";
    public string Gasto { get; set; } = "";
    public string IVAAcreditable { get; set; } = "";
    public string Proveedor { get; set; } = "";
}

public sealed class ReglaConfig
{
    public int Id { get; set; }
    public string PalabrasClave { get; set; } = "";
    public string Cuenta { get; set; } = "";
    public string Nombre { get; set; } = "";
    public string Diario { get; set; } = "";
    public string ConceptoPoliza { get; set; } = "";
    public int Orden { get; set; } = 0;

    public string[] Palabras =>
        PalabrasClave.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries)
                     .Where(p => !p.StartsWith('!'))
                     .Select(p => p.ToUpperInvariant())
                     .Distinct(StringComparer.OrdinalIgnoreCase)
                     .ToArray();

    /// <summary>
    /// Palabras de exclusión: si alguna aparece en la descripción, esta regla se descarta.
    /// Se definen con prefijo '!' en PalabrasClave. Ej: "!SEMINARIO" excluye si contiene "SEMINARIO".
    /// </summary>
    public string[] PalabrasExclusion =>
        PalabrasClave.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries)
                     .Where(p => p.StartsWith('!') && p.Length > 1)
                     .Select(p => p[1..].ToUpperInvariant())
                     .Distinct(StringComparer.OrdinalIgnoreCase)
                     .ToArray();
}

/// <summary>
/// Resultado del matching de una regla contra un CFDI.
/// Contiene la regla ganadora, las palabras que coincidieron y el puntaje.
/// </summary>
public sealed class ResultadoRegla
{
    public ReglaConfig Regla { get; init; } = null!;
    public string[] PalabrasCoincidentes { get; init; } = Array.Empty<string>();
    public int Puntaje { get; init; }
    public int CaracteresCoincidentes { get; init; }
    public double PorcentajeCobertura { get; init; }

    public string ResumenCoincidencia =>
        Puntaje > 0
            ? $"✓ {Regla.Nombre} ({Puntaje} palabra{(Puntaje != 1 ? "s" : "")})"
            : "";
}

public sealed class PolizaRow
{
    public string SerieFolio { get; set; } = "";
    public int ConceptoIdx { get; set; } = 0;
    public string FechaOperacion { get; set; } = "";
    public string FolioPol { get; set; } = "";
    public string Diario { get; set; } = "";
    public int TipoPol { get; set; } = 1;
    public int ReglaId { get; set; } = 0;
    public string ConceptoPol { get; set; } = "";
    public string ConceptoMov { get; set; } = "";
    public string CuentaIngreso { get; set; } = "";
}

public sealed class RegistroExportacion
{
    public int Id { get; set; }
    public string Uuid { get; set; } = "";
    public string SerieFolio { get; set; } = "";
    public string Receptor { get; set; } = "";
    public decimal Total { get; set; }
    public string FechaExportacion { get; set; } = "";
    public string ArchivoTxt { get; set; } = "";
}

public sealed class ClienteInfo
{
    public string Id { get; set; } = "";
    public string Nombre { get; set; } = "";
    public string Rfc { get; set; } = "";
    public string Creado { get; set; } = "";

    /// <summary>
    /// Carpeta de la empresa en CONTPAQi (por ejemplo C:\Compac\Empresas\ctXXX).
    /// Es la misma carpeta que CONTPAQi lee; el programa nunca la modifica ni la borra.
    /// Vacía cuando el cliente no está vinculado a una empresa de CONTPAQi.
    /// </summary>
    public string CarpetaContpaq { get; set; } = "";
}

public sealed class CuentaCatalogo
{
    public string Codigo { get; set; } = "";
    public string Nombre { get; set; } = "";
    public string Padre { get; set; } = "";
    public int Nivel { get; set; } = 1;
    public string Naturaleza { get; set; } = "Deudora";
    public bool EsMayor => string.IsNullOrWhiteSpace(Padre);
    public override string ToString() => string.IsNullOrWhiteSpace(Nombre) ? Codigo : $"{Codigo} · {Nombre}";
}

public sealed class PlantillaAsiento
{
    public int Id { get; set; }
    public string Nombre { get; set; } = "";
    public string Descripcion { get; set; } = "";

    /// <summary>
    /// MANUAL = plantilla de líneas capturadas a mano.
    /// XML = plantilla de provisión que genera un asiento por cada CFDI cargado.
    /// </summary>
    public string Tipo { get; set; } = "MANUAL";

    /// <summary>Cuenta de cargo para el subtotal (gasto) en plantillas XML.</summary>
    public string CuentaCargo { get; set; } = "";

    /// <summary>Cuenta de cargo para el IVA acreditable en plantillas XML.</summary>
    public string CuentaIva { get; set; } = "";

    /// <summary>Cuenta de abono fija. Se usa cuando no se detecta proveedor.</summary>
    public string CuentaAbono { get; set; } = "";

    /// <summary>
    /// Cuenta de cuadre (cuenta de control de CONTPAQi). Se abona aquí cuando una factura
    /// no tiene cuenta de proveedor, para que la póliza cargue igual. Se resalta para revisión.
    /// </summary>
    public string CuentaCuadre { get; set; } = "";

    /// <summary>Si es true, el abono se busca por similitud con el nombre del emisor.</summary>
    public bool DetectarProveedor { get; set; } = true;

    /// <summary>Tipo de póliza que se asigna a los asientos generados (2 = Egreso).</summary>
    public int TipoPol { get; set; } = 2;

    public List<PlantillaLinea> Lineas { get; set; } = new();

    public bool EsPlantillaXml => string.Equals(Tipo, "XML", StringComparison.OrdinalIgnoreCase);
}

public sealed class PlantillaLinea
{
    public string ImporteOrigen { get; set; } = "Sin asignar";
    public bool DetectarProveedorXml { get; set; }
    public int Orden { get; set; }
    public string Cuenta { get; set; } = "";
    public string Concepto { get; set; } = "";
    public string Referencia { get; set; } = "";
    public int TipoMov { get; set; } = 0;
}

public sealed class AsientoManual
{
    public int Id { get; set; }
    public string Fecha { get; set; } = "";
    public string Folio { get; set; } = "";
    public int TipoPol { get; set; } = 3;
    public string Concepto { get; set; } = "";

    /// <summary>Observaciones que se agregan al concepto al exportar el TXT.</summary>
    public string Observacion { get; set; } = "";

    /// <summary>UUID de los XML que originaron este asiento; independientes de la referencia de sus movimientos.</summary>
    public List<string> UuidsXml { get; set; } = new();

    /// <summary>Periodo contable al que pertenece el asiento ("yyyy-MM"). Se deriva de la fecha.</summary>
    public string Periodo { get; set; } = "";

    public List<AsientoLinea> Lineas { get; set; } = new();
    public decimal TotalCargos => Lineas.Sum(l => l.Cargo);
    public decimal TotalAbonos => Lineas.Sum(l => l.Abono);
    public bool EstaCuadrado => TotalCargos == TotalAbonos && TotalCargos > 0;
}

public sealed class AsientoLinea
{
    public int Orden { get; set; }
    public string Cuenta { get; set; } = "";
    public string Concepto { get; set; } = "";
    public string Referencia { get; set; } = "";
    public decimal Cargo { get; set; }
    public decimal Abono { get; set; }
}

/// <summary>Asiento de esta aplicación que incluye un UUID de CFDI.</summary>
public sealed class UsoAsientoXml
{
    public int AsientoId { get; set; }
    public string Fecha { get; set; } = "";
    public string Folio { get; set; } = "";
    public int TipoPol { get; set; }
    public string Concepto { get; set; } = "";
    public string Periodo { get; set; } = "";
}

/// <summary>Exportación a TXT de esta aplicación que incluye un UUID de CFDI.</summary>
public sealed class UsoExportacionXml
{
    public string Uuid { get; set; } = "";
    public string SerieFolio { get; set; } = "";
    public string FechaExportacion { get; set; } = "";
    public string ArchivoTxt { get; set; } = "";
}
