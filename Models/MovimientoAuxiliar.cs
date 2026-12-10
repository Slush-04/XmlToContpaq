namespace XmlToContpaqi;

public sealed class MovimientoAuxiliar
{
    public DateTime? Fecha { get; init; }
    public string Cuenta { get; init; } = "";
    public string Concepto { get; init; } = "";
    public string Referencia { get; init; } = "";
    public decimal Cargo { get; init; }
    public decimal Abono { get; init; }
    public decimal? ImporteSinTipo { get; init; }
    public string TipoPoliza { get; init; } = "";
    public string FolioPoliza { get; init; } = "";

    public decimal Importe => Cargo != 0m ? Cargo : Abono != 0m ? Abono : ImporteSinTipo ?? 0m;
    public string Sentido => Cargo != 0m ? "Cargo" : Abono != 0m ? "Abono" : "";
}

public sealed class FilaConciliacion
{
    public MovimientoEstadoCuenta? Banco { get; init; }
    public MovimientoAuxiliar? Auxiliar { get; init; }
    public string Estado { get; init; } = "";
    public string Detalle { get; init; } = "";
    public string Factura { get; init; } = "";
    public decimal Diferencia => ImporteBanco.GetValueOrDefault() - (Auxiliar?.Importe ?? 0m);
    public decimal? ImporteBanco => Banco?.Retiro is decimal retiro && retiro != 0m ? retiro :
        Banco?.Deposito is decimal deposito && deposito != 0m ? deposito : Banco?.MontoDetectado;
    public DateTime? FechaBanco => Banco?.Fecha;
    public string ConceptoBanco => Banco?.Descripcion ?? "";
    public decimal? ImportePorClasificar
    {
        get => Banco?.MontoDetectado;
        set { if (Banco is not null) { Banco.MontoDetectado = value; if (value.GetValueOrDefault() != 0m) { Banco.Retiro = null; Banco.Deposito = null; } } }
    }
    public decimal? Retiro
    {
        get => Banco?.Retiro;
        set { if (Banco is not null) { Banco.Retiro = value; if (value.GetValueOrDefault() != 0m) { Banco.Deposito = null; Banco.MontoDetectado = null; } } }
    }
    public decimal? Deposito
    {
        get => Banco?.Deposito;
        set { if (Banco is not null) { Banco.Deposito = value; if (value.GetValueOrDefault() != 0m) { Banco.Retiro = null; Banco.MontoDetectado = null; } } }
    }
    public DateTime? FechaAuxiliar => Auxiliar?.Fecha;
    public string ConceptoAuxiliar => Auxiliar?.Concepto ?? "";
    public string CuentaAuxiliar => Auxiliar?.Cuenta ?? "";
    public decimal Cargo => Auxiliar?.Cargo ?? 0m;
    public decimal Abono => Auxiliar?.Abono ?? 0m;
    public decimal ImporteAuxiliar => Auxiliar?.ImporteSinTipo ?? 0m;
}
