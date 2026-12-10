namespace XmlToContpaqi;

public static class ConciliadorMovimientosService
{
    private sealed record Candidato(int Indice, decimal Diferencia, int Dias, int Similitud, bool SentidoCorrecto);

    public static List<FilaConciliacion> Conciliar(
        IReadOnlyList<MovimientoEstadoCuenta> banco,
        IReadOnlyList<MovimientoAuxiliar> auxiliares,
        IReadOnlyList<CfdiInfo>? facturas = null)
    {
        var resultado = new List<FilaConciliacion>();
        var auxiliaresUsados = new HashSet<int>();

        foreach (var movimientoBanco in banco)
        {
            decimal? importeBanco = ImporteBanco(movimientoBanco);
            if (!importeBanco.HasValue)
            {
                resultado.Add(new FilaConciliacion
                {
                    Banco = movimientoBanco,
                    Estado = "Revisar",
                    Detalle = "Asigna el importe a retiro o depósito antes de comparar.",
                    Factura = SugerirFactura(movimientoBanco, facturas)
                });
                continue;
            }

            var candidatos = new List<Candidato>();
            for (int i = 0; i < auxiliares.Count; i++)
            {
                if (auxiliaresUsados.Contains(i)) continue;
                var auxiliar = auxiliares[i];
                decimal importeAux = auxiliar.Importe;
                decimal diferencia = Math.Abs(importeBanco.Value - importeAux);
                int dias = movimientoBanco.Fecha.HasValue && auxiliar.Fecha.HasValue
                    ? Math.Abs((movimientoBanco.Fecha.Value.Date - auxiliar.Fecha.Value.Date).Days)
                    : int.MaxValue;
                if (diferencia > 0.01m || dias > 5) continue;

                bool sentido = SentidoCompatible(movimientoBanco, auxiliar);
                int similitud = SimilitudTexto(movimientoBanco.Descripcion, auxiliar.Concepto + " " + auxiliar.Referencia);
                candidatos.Add(new Candidato(i, diferencia, dias, similitud, sentido));
            }

            candidatos = candidatos
                .OrderByDescending(c => c.SentidoCorrecto)
                .ThenBy(c => c.Dias)
                .ThenByDescending(c => c.Similitud)
                .ToList();

            if (candidatos.Count == 0)
            {
                resultado.Add(new FilaConciliacion
                {
                    Banco = movimientoBanco,
                    Estado = "Sólo estado de cuenta",
                    Detalle = "Sin movimiento auxiliar del mismo importe en ±5 días.",
                    Factura = SugerirFactura(movimientoBanco, facturas)
                });
                continue;
            }

            var mejor = candidatos[0];
            auxiliaresUsados.Add(mejor.Indice);
            string estado;
            string detalle;
            if (candidatos.Count > 1)
            {
                estado = "Revisar";
                detalle = $"{candidatos.Count} auxiliares posibles con este importe y fecha.";
            }
            else if (!TieneSentido(movimientoBanco) || string.IsNullOrWhiteSpace(auxiliares[mejor.Indice].Sentido))
            {
                estado = "Revisar";
                detalle = "Clasifica el retiro/depósito o el cargo/abono para confirmar el sentido.";
            }
            else if (!mejor.SentidoCorrecto)
            {
                estado = "Revisar";
                detalle = "Importe y fecha cercanos, pero cargo/abono no coincide.";
            }
            else if (mejor.Dias == 0 && mejor.Diferencia == 0m)
            {
                estado = "Conciliado";
                detalle = "Coinciden fecha, importe y sentido.";
            }
            else
            {
                estado = "Revisar";
                detalle = $"Coincidencia aproximada: {mejor.Dias} día(s), diferencia {mejor.Diferencia:C2}.";
            }

            resultado.Add(new FilaConciliacion
            {
                Banco = movimientoBanco,
                Auxiliar = auxiliares[mejor.Indice],
                Estado = estado,
                Detalle = detalle,
                Factura = SugerirFactura(movimientoBanco, facturas)
            });
        }

        for (int i = 0; i < auxiliares.Count; i++)
        {
            if (auxiliaresUsados.Contains(i)) continue;
            resultado.Add(new FilaConciliacion
            {
                Auxiliar = auxiliares[i],
                Estado = "Sólo CONTPAQi",
                Detalle = "Sin movimiento del mismo importe en el estado de cuenta."
            });
        }

        return resultado.OrderByDescending(x => x.Estado == "Revisar")
            .ThenBy(x => x.FechaBanco ?? x.FechaAuxiliar)
            .ToList();
    }

    private static decimal? ImporteBanco(MovimientoEstadoCuenta banco)
    {
        if (banco.Retiro.HasValue && banco.Retiro.Value != 0m) return Math.Abs(banco.Retiro.Value);
        if (banco.Deposito.HasValue && banco.Deposito.Value != 0m) return Math.Abs(banco.Deposito.Value);
        if (banco.MontoDetectado.HasValue && banco.MontoDetectado.Value != 0m) return Math.Abs(banco.MontoDetectado.Value);
        return null;
    }

    private static bool SentidoCompatible(MovimientoEstadoCuenta banco, MovimientoAuxiliar auxiliar)
    {
        bool esRetiroBanco = banco.Retiro.GetValueOrDefault() != 0m;
        bool esDepositoBanco = banco.Deposito.GetValueOrDefault() != 0m;
        if (!esRetiroBanco && !esDepositoBanco) return false;
        if (esRetiroBanco) return auxiliar.Abono != 0m || auxiliar.ImporteSinTipo.HasValue;
        return auxiliar.Cargo != 0m || auxiliar.ImporteSinTipo.HasValue;
    }

    private static bool TieneSentido(MovimientoEstadoCuenta banco) =>
        banco.Retiro.GetValueOrDefault() != 0m || banco.Deposito.GetValueOrDefault() != 0m;

    private static string SugerirFactura(MovimientoEstadoCuenta banco, IReadOnlyList<CfdiInfo>? facturas)
    {
        if (facturas is null || facturas.Count == 0) return "";
        decimal? importe = ImporteBanco(banco);
        if (!importe.HasValue) return "";

        var candidatas = facturas.Where(f =>
                f.TipoComprobante is "I" or "E" && Math.Abs(f.Total - importe.Value) <= 0.01m &&
                (!banco.Fecha.HasValue || !f.Fecha.HasValue || Math.Abs((f.Fecha.Value.Date - banco.Fecha.Value.Date).Days) <= 31))
            .OrderBy(f => banco.Fecha.HasValue && f.Fecha.HasValue
                ? Math.Abs((f.Fecha.Value.Date - banco.Fecha.Value.Date).Days)
                : int.MaxValue)
            .Take(3)
            .ToList();

        if (candidatas.Count == 0) return "Sin CFDI candidato";
        string Identificar(CfdiInfo f) => !string.IsNullOrWhiteSpace(f.SerieFolio) ? f.SerieFolio : f.Uuid;
        return candidatas.Count == 1
            ? $"1 posible · {Identificar(candidatas[0])}"
            : $"{candidatas.Count}+ posibles · revisar";
    }

    private static int SimilitudTexto(string a, string b)
    {
        var palabrasA = Palabras(a);
        var palabrasB = Palabras(b);
        if (palabrasA.Count == 0 || palabrasB.Count == 0) return 0;
        return (int)Math.Round(100d * palabrasA.Intersect(palabrasB).Count() / palabrasA.Union(palabrasB).Count());
    }

    private static HashSet<string> Palabras(string texto) => texto.ToUpperInvariant()
        .Split(new[] { ' ', '.', ',', '-', '_', '/', '\\', ':', ';', '#', '|' }, StringSplitOptions.RemoveEmptyEntries)
        .Where(x => x.Length > 2 && !x.All(char.IsDigit))
        .ToHashSet(StringComparer.OrdinalIgnoreCase);
}
