using System.Data;
using System.Drawing.Printing;

namespace XmlToContpaqi;

public sealed partial class PaginaContabilizador
{
    private void ImprimirAsiento()
    {
        var lineas = LeerLineas();
        if (lineas.Count == 0)
        {
            MessageBox.Show(this, "Captura al menos un movimiento para imprimir el asiento.",
                "Contabilizador", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        string empresa = SesionCliente.Actual?.Nombre ?? "Sin cliente";
        string rfc = SesionCliente.Actual?.Rfc ?? "";
        string fecha = _dtpFecha.Value.ToString("dd/MM/yyyy");
        string tipo = _cmbTipo.Text;
        string folio = _txtFolio.Text.Trim();
        string concepto = _txtConcepto.Text.Trim();
        decimal cargos = lineas.Sum(l => l.Cargo);
        decimal abonos = lineas.Sum(l => l.Abono);

        int indice = 0;
        using var doc = new PrintDocument { DocumentName = $"Asiento {folio}" };
        doc.DefaultPageSettings.Margins = new Margins(55, 55, 55, 55);
        doc.PrintPage += (_, e) =>
        {
            var g = e.Graphics!;
            float x = e.MarginBounds.Left;
            float y = e.MarginBounds.Top;
            float ancho = e.MarginBounds.Width;

            using var fTitulo = new Font("Segoe UI", 14F, FontStyle.Bold);
            using var fBold = new Font("Segoe UI", 9F, FontStyle.Bold);
            using var fNormal = new Font("Segoe UI", 8.5F);
            using var negro = new SolidBrush(Color.Black);
            using var gris = new SolidBrush(Color.Gray);
            using var pen = new Pen(Color.Black, 0.8F);
            using var der = new StringFormat { Alignment = StringAlignment.Far };

            if (indice == 0)
            {
                g.DrawString("XmlToContpaqi · Asiento contable", fTitulo, negro, x, y);
                y += 28;
                g.DrawString($"{empresa}    RFC: {rfc}", fNormal, gris, x, y);
                y += 16;
                g.DrawString($"Fecha: {fecha}    Tipo: {tipo}    Número: {folio}", fNormal, gris, x, y);
                y += 16;
                g.DrawString($"Concepto: {concepto}", fBold, negro, new RectangleF(x, y, ancho, 30));
                y += 34;
                g.DrawLine(pen, x, y, x + ancho, y);
                y += 8;

                g.DrawString("No.", fBold, negro, x, y);
                g.DrawString("Cuenta", fBold, negro, x + 28, y);
                g.DrawString("Nombre", fBold, negro, x + 118, y);
                g.DrawString("Cargo", fBold, negro, new RectangleF(x + 300, y, 70, 16), der);
                g.DrawString("Abono", fBold, negro, new RectangleF(x + 374, y, 70, 16), der);
                g.DrawString("Referencia", fBold, negro, x + 452, y);
                g.DrawString("Concepto", fBold, negro, x + 540, y);
                y += 16;
                g.DrawLine(pen, x, y, x + ancho, y);
                y += 8;
            }

            while (indice < lineas.Count)
            {
                if (y > e.MarginBounds.Bottom - 70)
                {
                    e.HasMorePages = true;
                    return;
                }

                var l = lineas[indice];
                string nombre = NombreCuenta(l.Cuenta);
                g.DrawString((indice + 1).ToString(), fNormal, negro, x, y);
                g.DrawString(l.Cuenta, fNormal, negro, x + 28, y);
                g.DrawString(nombre, fNormal, negro, new RectangleF(x + 118, y, 178, 16));
                g.DrawString(l.Cargo == 0 ? "" : l.Cargo.ToString("N2"), fNormal, negro,
                    new RectangleF(x + 300, y, 70, 16), der);
                g.DrawString(l.Abono == 0 ? "" : l.Abono.ToString("N2"), fNormal, negro,
                    new RectangleF(x + 374, y, 70, 16), der);
                g.DrawString(l.Referencia, fNormal, negro, new RectangleF(x + 452, y, 84, 16));
                g.DrawString(l.Concepto, fNormal, negro,
                    new RectangleF(x + 540, y, Math.Max(80, ancho - 540), 16));
                y += 15;
                indice++;
            }

            y += 6;
            g.DrawLine(pen, x, y, x + ancho, y);
            y += 8;
            g.DrawString("SUMAS IGUALES", fBold, negro, new RectangleF(x + 180, y, 115, 16), der);
            g.DrawString("$ " + cargos.ToString("N2"), fBold, negro, new RectangleF(x + 300, y, 70, 16), der);
            g.DrawString("$ " + abonos.ToString("N2"), fBold, negro, new RectangleF(x + 374, y, 70, 16), der);
            y += 18;
            g.DrawString("DIFERENCIA", fNormal, gris, new RectangleF(x + 180, y, 115, 16), der);
            g.DrawString("$ " + (cargos - abonos).ToString("N2"), fBold, negro,
                new RectangleF(x + 300, y, 70, 16), der);
            e.HasMorePages = false;
        };

        using var preview = new PrintPreviewDialog
        {
            Document = doc,
            Width = 1000,
            Height = 720,
            StartPosition = FormStartPosition.CenterParent,
            Text = $"Vista previa · Asiento {folio}"
        };
        try
        {
            preview.ShowDialog(this);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this,
                "No se pudo abrir la vista previa de impresión.\n\n" + ex.Message,
                "Imprimir asiento", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

}
