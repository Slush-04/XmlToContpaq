using System.Globalization;
using System.Text.RegularExpressions;
using UglyToad.PdfPig;
using UglyToad.PdfPig.DocumentLayoutAnalysis.TextExtractor;

namespace XmlToContpaqi;

public static class ExtractorEstadoCuentaPdf
{
    private static readonly string[] FormatosFecha =
    {
        "dd/MM/yyyy", "d/M/yyyy", "dd-MM-yyyy", "d-M-yyyy",
        "dd/MM/yy", "d/M/yy", "dd-MM-yy", "d-M-yy",
        "dd MMM yyyy", "d MMM yyyy", "dd-MMM-yyyy", "d-MMM-yyyy"
    };

    private static readonly Regex FechaInicial = new(
        @"^\s*(?<fecha>\d{1,2}[/-]\d{1,2}[/-](?:\d{2}|\d{4})|\d{1,2}\s+[A-Za-zÁÉÍÓÚáéíóú]{3,9}\s+\d{4}|\d{1,2}-[A-Za-zÁÉÍÓÚáéíóú]{3,9}-\d{4})\s*(?<resto>.*)$",
        RegexOptions.Compiled | RegexOptions.CultureInvariant);
    private static readonly Regex Importe = new(
        @"(?<![\w/])\(?-?\$?\s*(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{2})\)?(?!\w)",
        RegexOptions.Compiled | RegexOptions.CultureInvariant);

    public static string ExtraerTexto(string rutaPdf)
    {
        using var documento = PdfDocument.Open(rutaPdf);
        return string.Join(Environment.NewLine,
            documento.GetPages().Select(p => ContentOrderTextExtractor.GetText(p)));
    }

    public static List<MovimientoEstadoCuenta> ExtraerMovimientos(string texto)
    {
        var movimientos = new List<MovimientoEstadoCuenta>();

        foreach (string linea in texto.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
        {
            var fechaMatch = FechaInicial.Match(linea);
            if (!fechaMatch.Success || !TryParseFecha(fechaMatch.Groups["fecha"].Value, out var fecha))
                continue;

            string resto = fechaMatch.Groups["resto"].Value.Trim();
            var importes = Importe.Matches(resto);
            if (importes.Count == 0) continue;

            var valores = new List<(int Inicio, decimal Valor)>();
            foreach (Match match in importes)
            {
                if (decimal.TryParse(NormalizarImporte(match.Value), NumberStyles.Number | NumberStyles.AllowLeadingSign,
                        CultureInfo.InvariantCulture, out var valor))
                    valores.Add((match.Index, valor));
            }
            if (valores.Count == 0) continue;

            string descripcion = resto[..valores[0].Inicio].Trim(' ', '|', '-', ':');
            if (descripcion.Length < 2 || EsEncabezado(descripcion)) continue;

            // La mayoría de estados presenta un solo importe de movimiento y el saldo;
            // los formatos con dos importes antes del saldo se leen como retiro/depósito.
            var movimiento = new MovimientoEstadoCuenta
            {
                Fecha = fecha,
                Descripcion = descripcion,
                Saldo = valores.Count >= 2 ? valores[^1].Valor : null
            };

            var importesMovimiento = valores.Count >= 2 ? valores.Take(valores.Count - 1).ToList() : valores;
            if (importesMovimiento.Count >= 2)
            {
                movimiento.Retiro = Math.Abs(importesMovimiento[^2].Valor);
                movimiento.Deposito = Math.Abs(importesMovimiento[^1].Valor);
                if (movimiento.Retiro == 0) movimiento.Retiro = null;
                if (movimiento.Deposito == 0) movimiento.Deposito = null;
            }
            else if (importesMovimiento.Count == 1)
            {
                decimal monto = importesMovimiento[0].Valor;
                if (monto < 0) movimiento.Retiro = Math.Abs(monto);
                else movimiento.MontoDetectado = monto;
            }

            movimientos.Add(movimiento);
        }

        return movimientos;
    }

    private static bool TryParseFecha(string valor, out DateTime fecha)
    {
        if (DateTime.TryParseExact(valor.Trim(), FormatosFecha, CultureInfo.GetCultureInfo("es-MX"),
                DateTimeStyles.AllowWhiteSpaces, out fecha)) return true;
        return DateTime.TryParse(valor, CultureInfo.GetCultureInfo("es-MX"), DateTimeStyles.AllowWhiteSpaces, out fecha);
    }

    private static string NormalizarImporte(string valor)
    {
        string limpio = valor.Trim().Replace("$", "").Replace(" ", "");
        bool negativo = limpio.StartsWith('(') && limpio.EndsWith(')') || limpio.StartsWith('-');
        limpio = limpio.Trim('(', ')', '-').Replace(",", "");
        return negativo ? "-" + limpio : limpio;
    }

    private static bool EsEncabezado(string texto) =>
        texto.Contains("fecha", StringComparison.OrdinalIgnoreCase) &&
        (texto.Contains("descrip", StringComparison.OrdinalIgnoreCase) || texto.Contains("concepto", StringComparison.OrdinalIgnoreCase));
}
