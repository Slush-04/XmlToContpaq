namespace XmlToContpaqi;

public static class GeneradorPlantillaManual
{
    public static List<AsientoLinea> Generar(PlantillaAsiento plantilla, decimal total, decimal tasa,
        IReadOnlyList<CuentaCatalogo> catalogo, CfdiInfo? xml = null)
    {
        if (plantilla.Lineas.Count == 0) throw new InvalidOperationException("La plantilla no tiene líneas.");
        if (plantilla.Lineas.Any(l => l.ImporteOrigen is not ("Total" or "Subtotal" or "IVA")))
            throw new InvalidOperationException("Edita la plantilla y asigna Total, Subtotal o IVA a cada línea en «Importe a usar».");
        if (total <= 0 || tasa < 0 || tasa > 100) throw new InvalidOperationException("El total debe ser positivo y la tasa debe estar entre 0 y 100%.");
        decimal subtotal = xml == null ? Math.Round(total / (1 + tasa / 100), 2, MidpointRounding.AwayFromZero) : xml.SubTotal;
        decimal iva = xml == null ? total - subtotal : xml.Iva;
        if (xml != null && Math.Round(subtotal + iva, 2) != Math.Round(total, 2))
            throw new InvalidOperationException($"XML {xml.SerieFolio}: subtotal + IVA no coincide con el total. Revisa descuentos, retenciones u otros impuestos antes de generar con esta plantilla.");
        var salida = new List<AsientoLinea>();
        foreach (var l in plantilla.Lineas.OrderBy(l => l.Orden))
        {
            string cuenta = l.Cuenta;
            if (xml != null && l.DetectarProveedorXml)
            {
                var match = CopiadoraXmlService.BuscarCuentaProveedor(xml.NombreEmisor, catalogo);
                if (match == null) throw new InvalidOperationException($"No se encontró una cuenta de proveedor para {xml.NombreEmisor}. Configura una cuenta fija en la plantilla o completa el catálogo.");
                cuenta = match.Cuenta;
            }
            if (!catalogo.Any(c => c.Codigo.Equals(cuenta, StringComparison.OrdinalIgnoreCase)))
                throw new InvalidOperationException($"La cuenta {cuenta} no existe en el catálogo actual.");
            decimal importe = l.ImporteOrigen switch { "Total" => total, "Subtotal" => subtotal, _ => iva };
            salida.Add(new AsientoLinea { Orden = salida.Count, Cuenta = cuenta, Concepto = l.Concepto,
                Referencia = l.Referencia, Cargo = l.TipoMov == 0 ? importe : 0, Abono = l.TipoMov == 1 ? importe : 0 });
        }
        if (salida.Sum(l => l.Cargo) != salida.Sum(l => l.Abono))
            throw new InvalidOperationException("La asignación de Total, Subtotal, IVA y Cargo/Abono no cuadra. Corrígela en Editar plantilla.");
        return salida;
    }
}
