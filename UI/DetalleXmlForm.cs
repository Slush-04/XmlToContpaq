using System.Diagnostics;

namespace XmlToContpaqi;

/// <summary>
/// Detalle de un CFDI en ventana aparte (se abre con doble clic sobre el XML en el visor).
/// Muestra el resumen del comprobante, sus conceptos y el contenido completo del archivo.
/// </summary>
public sealed class DetalleXmlForm : Form
{
    private readonly CfdiInfo _info;
    private readonly string? _xml;

    public DetalleXmlForm(CfdiInfo info, string? xml = null)
    {
        _info = info;
        _xml = string.IsNullOrWhiteSpace(xml) ? null : xml;

        Text = $"Detalle del XML · {info.SerieFolio}";
        ClientSize = new Size(980, 720);
        MinimumSize = new Size(760, 560);
        StartPosition = FormStartPosition.CenterParent;
        BackColor = Tema.Superficie;
        Font = Tema.F(9F);

        // -------------------------------------------------------------------
        // Encabezado
        // -------------------------------------------------------------------
        var header = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 86,
            ColumnCount = 2,
            Padding = new Padding(20, 12, 20, 10),
            BackColor = Tema.Papel
        };
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 260F));
        header.RowCount = 1;
        header.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
        Tema.EstilizarTarjeta(header);

        var pnlTitulo = new Panel { Dock = DockStyle.Fill, BackColor = Color.Transparent };
        pnlTitulo.Controls.Add(new Label
        {
            Text = string.IsNullOrWhiteSpace(info.SerieFolio) ? "(sin serie-folio)" : info.SerieFolio,
            AutoSize = true, Location = new Point(0, 0), Font = Tema.FB(15F), ForeColor = Tema.Tinta
        });
        pnlTitulo.Controls.Add(new Label
        {
            Text = $"{info.TipoDescripcion} · {info.FechaTexto} · {info.NombreEmisor}",
            AutoSize = true, Location = new Point(2, 32), Font = Tema.F(9F), ForeColor = Tema.Apagado,
            AutoEllipsis = true, MaximumSize = new Size(640, 0)
        });
        header.Controls.Add(pnlTitulo, 0, 0);

        var pnlTotal = new Panel { Dock = DockStyle.Fill, BackColor = Color.Transparent };
        pnlTotal.Controls.Add(new Label
        {
            Text = info.Total.ToString("N2"), Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleRight, Font = Tema.FB(18F), ForeColor = Tema.Tinta
        });
        pnlTotal.Controls.Add(new Label
        {
            Text = "TOTAL", Dock = DockStyle.Top, Height = 16,
            TextAlign = ContentAlignment.MiddleRight, Font = Tema.FB(8F), ForeColor = Tema.Apagado
        });
        header.Controls.Add(pnlTotal, 1, 0);

        // -------------------------------------------------------------------
        // Pestañas: resumen / conceptos / XML
        // -------------------------------------------------------------------
        var tabs = new TabControl { Dock = DockStyle.Fill, Padding = new Point(16, 6) };

        var tabResumen = new TabPage("Resumen") { BackColor = Tema.Papel, Padding = new Padding(0) };
        var tlp = new TableLayoutPanel
        {
            Dock = DockStyle.Fill, AutoScroll = true, ColumnCount = 2, RowCount = 0,
            Padding = new Padding(18, 14, 18, 14), BackColor = Tema.Papel
        };
        tlp.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 150F));
        tlp.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

        Campo(tlp, "UUID", info.Uuid);
        Campo(tlp, "Emisor", info.NombreEmisor);
        Campo(tlp, "RFC emisor", info.RfcEmisor);
        Campo(tlp, "Receptor", info.ReceptorMostrado);
        Campo(tlp, "RFC receptor", info.RfcReceptor);
        Campo(tlp, "Fecha", info.FechaTexto);
        Campo(tlp, "Tipo", info.TipoDescripcion);
        Campo(tlp, "Moneda", info.Moneda);
        Campo(tlp, "Método de pago", info.MetodoPago);
        Campo(tlp, "Forma de pago", info.FormaPago);
        Campo(tlp, "Subtotal", info.SubTotal.ToString("N2"));
        Campo(tlp, "IVA", info.Iva.ToString("N2"));
        Campo(tlp, "Total", info.Total.ToString("N2"), destacado: true);
        Campo(tlp, "Archivo", string.IsNullOrWhiteSpace(info.RutaXml)
            ? (info.Uuid.Length > 0 ? "Sin archivo en disco (se puede abrir desde el Visor)" : "")
            : info.RutaXml);

        tabResumen.Controls.Add(tlp);

        var tabConceptos = new TabPage("Conceptos") { BackColor = Tema.Papel, Padding = new Padding(8) };
        var grid = new DataGridView
        {
            Dock = DockStyle.Fill, AutoGenerateColumns = false, BackgroundColor = Tema.Papel,
            RowHeadersVisible = false, AllowUserToAddRows = false, AllowUserToDeleteRows = false,
            ReadOnly = true, SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            BorderStyle = BorderStyle.None
        };
        grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Cantidad", HeaderText = "Cant.", Width = 60, DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleRight } });
        grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Clave", HeaderText = "ClaveProdServ", Width = 110 });
        grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Unidad", HeaderText = "Unidad", Width = 70 });
        grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Descripcion", HeaderText = "Descripción", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
        grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "ValorUnitario", HeaderText = "V. Unit.", Width = 95, DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleRight } });
        grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Importe", HeaderText = "Importe", Width = 95, DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleRight } });
        grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Descuento", HeaderText = "Desc.", Width = 80, DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleRight } });
        foreach (var c in info.Conceptos)
            grid.Rows.Add(c.Cantidad.ToString("0.####"), c.ClaveProdServ, c.ClaveUnidad, c.Descripcion,
                c.ValorUnitario.ToString("N2"), c.Importe.ToString("N2"), c.Descuento.ToString("N2"));
        tabConceptos.Controls.Add(grid);

        var tabXml = new TabPage("XML") { BackColor = Tema.Papel, Padding = new Padding(6) };
        var txtXml = new TextBox
        {
            Dock = DockStyle.Fill, Multiline = true, ReadOnly = true, WordWrap = false,
            ScrollBars = ScrollBars.Both, Font = Tema.FM(8.5F),
            BackColor = Tema.Papel, ForeColor = Tema.Texto, BorderStyle = BorderStyle.None,
            Text = _xml ?? LeerContenidoXml(info.RutaXml)
        };
        txtXml.Enter += (_, _) => { if (txtXml.SelectionLength == txtXml.TextLength) txtXml.Select(0, 0); };
        tabXml.Controls.Add(txtXml);

        tabs.TabPages.Add(tabResumen);
        tabs.TabPages.Add(tabConceptos);
        tabs.TabPages.Add(tabXml);

        // -------------------------------------------------------------------
        // Acciones
        // -------------------------------------------------------------------
        var pnlBottom = new Panel { Dock = DockStyle.Bottom, Height = 56, BackColor = Tema.Superficie };
        var flujo = new FlowLayoutPanel
        {
            Dock = DockStyle.Right, AutoSize = true, FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false, Padding = new Padding(0, 12, 16, 0), BackColor = Tema.Superficie
        };

        var btnCerrar = new Button { Text = "Cerrar", Width = 110, Height = 32, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Margin = new Padding(6, 0, 0, 0) };
        Tema.EstilizarBoton(btnCerrar, primario: true);
        btnCerrar.Click += (_, _) => Close();

        var btnCopiar = new Button { Text = "Copiar UUID", Width = 120, Height = 32, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Margin = new Padding(6, 0, 0, 0) };
        Tema.EstilizarBoton(btnCopiar, primario: false);
        btnCopiar.Enabled = !string.IsNullOrWhiteSpace(info.Uuid);
        btnCopiar.Click += (_, _) => { try { Clipboard.SetText(info.Uuid); } catch { } };

        var btnAbrir = new Button { Text = "Abrir archivo", Width = 120, Height = 32, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Margin = new Padding(6, 0, 0, 0) };
        Tema.EstilizarBoton(btnAbrir, primario: false);
        btnAbrir.Click += (_, _) => AbrirArchivo();

        flujo.Controls.Add(btnCerrar);
        flujo.Controls.Add(btnCopiar);
        flujo.Controls.Add(btnAbrir);
        pnlBottom.Controls.Add(flujo);

        Controls.Add(tabs);
        Controls.Add(pnlBottom);
        Controls.Add(header);

        AcceptButton = btnCerrar;
        CancelButton = btnCerrar;
        Tema.Aplicar(this);
    }

    private void AbrirArchivo()
    {
        string ruta = _info.RutaXml;
        if (string.IsNullOrWhiteSpace(ruta) || !File.Exists(ruta))
        {
            if (_xml == null)
            {
                MessageBox.Show(this, "No se encontró el archivo XML en disco.", "Detalle del XML",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            try
            {
                string carpeta = Path.Combine(Path.GetTempPath(), "XmlToContpaqi");
                Directory.CreateDirectory(carpeta);
                string nombre = (string.IsNullOrWhiteSpace(_info.SerieFolio) ? _info.Uuid : _info.SerieFolio)
                    .Replace('/', '-').Replace('\\', '-');
                if (nombre.Length == 0) nombre = "comprobante";
                ruta = Path.Combine(carpeta, nombre + ".xml");
                File.WriteAllText(ruta, _xml, new System.Text.UTF8Encoding(false));
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "No se pudo preparar el XML:\n" + ex.Message, "Detalle del XML",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
        }

        try { Process.Start(new ProcessStartInfo(ruta) { UseShellExecute = true }); }
        catch (Exception ex)
        {
            MessageBox.Show(this, "No se pudo abrir el XML:\n" + ex.Message, "Detalle del XML",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private static string LeerContenidoXml(string ruta)
    {
        try { if (!string.IsNullOrWhiteSpace(ruta) && File.Exists(ruta)) return File.ReadAllText(ruta); }
        catch { }
        return $"No se encontró el archivo XML en disco.\r\n\r\nRuta: {ruta}\r\n\r\nEste comprobante proviene del índice del sistema.";
    }

    private static void Campo(TableLayoutPanel tlp, string etiqueta, string valor, bool destacado = false)
    {
        int fila = tlp.RowCount;
        tlp.RowCount = fila + 1;
        tlp.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        tlp.Controls.Add(new Label
        {
            Text = etiqueta, AutoSize = true, Font = Tema.FB(8.2F), ForeColor = Tema.Apagado,
            Margin = new Padding(0, 7, 12, 7), TextAlign = ContentAlignment.TopLeft
        }, 0, fila);

        tlp.Controls.Add(new Label
        {
            Text = string.IsNullOrWhiteSpace(valor) ? "—" : valor,
            AutoSize = true, MaximumSize = new Size(660, 0),
            Font = destacado ? Tema.FB(11F) : Tema.F(9.2F),
            ForeColor = destacado ? Tema.Tinta : Tema.Texto,
            Margin = new Padding(0, destacado ? 4 : 7, 0, 7)
        }, 1, fila);
    }
}
