namespace XmlToContpaqi;

public sealed partial class PaginaContabilizador
{
    private void GenerarMovimientosPlantilla()
    {
        var plantilla = PlantillaSeleccionada;
        if (plantilla == null)
        {
            MessageBox.Show(this, "Selecciona una plantilla primero.", "Generar movimientos");
            return;
        }
        if (plantilla.EsPlantillaXml) { GenerarDesdeFacturas(); return; }
        if (plantilla.Lineas.Any(l => l.ImporteOrigen is not ("Total" or "Subtotal" or "IVA")))
        {
            MessageBox.Show(this, "Asigna el importe de cada cuenta en la columna «Importe a usar»: Total, Subtotal o IVA. Al guardar podrás generar movimientos.", "Configurar plantilla");
            EditarPlantilla();
            return;
        }
        using var dialogo = new GenerarPlantillaManualForm(plantilla);
        if (dialogo.ShowDialog(FindForm()) != DialogResult.OK) return;
        _grid.EndEdit();
        if (_dtLineas.Rows.Count == 0)
        {
            _cmbTipo.SelectedIndex = Math.Clamp(plantilla.TipoPol - 1, 0, 2);
            _txtConcepto.Text = plantilla.Descripcion;
        }
        foreach (var linea in dialogo.Lineas)
            NuevaFila(linea.Cuenta, linea.Concepto, linea.Referencia, linea.Cargo.ToString("N2"), linea.Abono.ToString("N2"));
        Renumerar();
        ActualizarTotales();
        _lblAyudaBuscar.Text = $"Se agregaron {dialogo.Lineas.Count} movimientos. Guarda el asiento para conservarlos.";
    }
}
