namespace XmlToContpaqi;

public sealed class MovimientoEstadoCuenta
{
    public DateTime? Fecha { get; set; }
    public string Descripcion { get; set; } = "";
    public decimal? MontoDetectado { get; set; }
    public decimal? Retiro { get; set; }
    public decimal? Deposito { get; set; }
    public decimal? Saldo { get; set; }
    public string Referencia { get; set; } = "";
}
